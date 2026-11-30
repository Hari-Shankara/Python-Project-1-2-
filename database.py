import calendar
import hashlib
import json
import math
import sqlite3
from contextlib import contextmanager
from datetime import datetime, timedelta
from pathlib import Path


DATABASE_PATH = Path(__file__).resolve().with_name("resumes.db")


class DatabaseError(RuntimeError):
    """Raised when a candidate database operation fails."""


@contextmanager
def _connection():
    connection = None
    try:
        connection = sqlite3.connect(DATABASE_PATH, timeout=10)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        yield connection
        connection.commit()
    except sqlite3.Error as error:
        if connection is not None and connection.in_transaction:
            connection.rollback()
        raise DatabaseError(f"SQLite operation failed: {error}") from error
    finally:
        if connection is not None:
            connection.close()


def _text(value):
    return value if isinstance(value, str) else ""


def _normalized(value):
    return " ".join(_text(value).split()).casefold()


def _decode_candidate_skills(serialized_skills, candidate_id):
    try:
        skills = json.loads(serialized_skills)
    except json.JSONDecodeError as error:
        raise DatabaseError(
            f"Candidate {candidate_id} has invalid skill data."
        ) from error
    if not isinstance(skills, list) or not all(
        isinstance(skill, str) for skill in skills
    ):
        raise DatabaseError(
            f"Candidate {candidate_id} has invalid skill data."
        )
    return skills


def hash_resume_file(resume_file_data):
    try:
        resume_file_data = bytes(resume_file_data)
    except (TypeError, ValueError) as error:
        raise DatabaseError("Original resume data must be binary.") from error
    return hashlib.sha256(resume_file_data).hexdigest()


def find_candidate_by_resume_hash(resume_hash):
    with _connection() as connection:
        row = connection.execute(
            """
            SELECT candidate_id, name
            FROM candidates
            WHERE resume_hash = ?
            LIMIT 1
            """,
            (resume_hash,),
        ).fetchone()

    if row is None:
        return None
    return {"Candidate ID": row["candidate_id"], "Name": row["name"]}


def _find_existing_candidate(connection, resume_hash, legacy_fingerprint):
    if resume_hash is not None:
        existing = connection.execute(
            """
            SELECT candidate_id
            FROM candidates
            WHERE resume_hash = ?
            LIMIT 1
            """,
            (resume_hash,),
        ).fetchone()
        if existing:
            return existing

        return connection.execute(
            """
            SELECT candidate_id
            FROM candidates
            WHERE resume_hash IS NULL AND record_fingerprint = ?
            LIMIT 1
            """,
            (legacy_fingerprint,),
        ).fetchone()

    return connection.execute(
        """
        SELECT candidate_id
        FROM candidates
        WHERE record_fingerprint = ?
        LIMIT 1
        """,
        (legacy_fingerprint,),
    ).fetchone()


def initialize_database():
    with _connection() as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS candidates (
                candidate_id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL,
                phone TEXT NOT NULL,
                technical_skills TEXT NOT NULL,
                education TEXT NOT NULL,
                experience TEXT NOT NULL,
                projects TEXT NOT NULL,
                certifications TEXT NOT NULL,
                original_resume_text TEXT NOT NULL,
                resume_filename TEXT NOT NULL,
                processed_at TEXT NOT NULL,
                resume_file_data BLOB,
                resume_hash TEXT UNIQUE,
                record_fingerprint TEXT NOT NULL UNIQUE
            )
            """
        )
        connection.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_candidates_processed_at
            ON candidates (processed_at)
            """
        )
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS resume_evaluations (
                evaluation_id INTEGER PRIMARY KEY AUTOINCREMENT,
                candidate_id INTEGER NOT NULL,
                job_title TEXT NOT NULL,
                job_description TEXT NOT NULL,
                required_skills TEXT NOT NULL,
                experience_keywords TEXT NOT NULL,
                education_keywords TEXT NOT NULL,
                project_certification_keywords TEXT NOT NULL,
                overall_score REAL NOT NULL,
                category_scores_json TEXT NOT NULL,
                evaluation_details_json TEXT NOT NULL,
                evaluated_at TEXT NOT NULL,
                FOREIGN KEY (candidate_id)
                    REFERENCES candidates (candidate_id)
                    ON DELETE CASCADE
            )
            """
        )
        connection.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_resume_evaluations_candidate_date
            ON resume_evaluations (candidate_id, evaluated_at)
            """
        )


def _serialize_evaluation_list(value, field_name):
    if not isinstance(value, list) or not all(
        isinstance(item, str) for item in value
    ):
        raise DatabaseError(f"{field_name} must be a list of strings.")
    return json.dumps(value, ensure_ascii=False)


def save_resume_evaluations(evaluations):
    if not evaluations:
        raise DatabaseError("At least one candidate evaluation is required.")

    prepared_evaluations = []
    for evaluation in evaluations:
        try:
            candidate_id = int(evaluation["candidate_id"])
            overall_score = float(evaluation["overall_score"])
        except (KeyError, TypeError, ValueError) as error:
            raise DatabaseError("Evaluation candidate ID or score is invalid.") from error

        if candidate_id <= 0:
            raise DatabaseError("Evaluation candidate ID must be positive.")
        if not math.isfinite(overall_score) or not 0 <= overall_score <= 100:
            raise DatabaseError("Evaluation score must be between 0 and 100.")

        job_title = _text(evaluation.get("job_title")).strip()
        job_description = _text(evaluation.get("job_description")).strip()
        if not job_title or not job_description:
            raise DatabaseError("Evaluation job title and description are required.")

        category_scores = evaluation.get("category_scores")
        evaluation_details = evaluation.get("details")
        if not isinstance(category_scores, dict) or not isinstance(
            evaluation_details, dict
        ):
            raise DatabaseError("Evaluation scores and details must be mappings.")

        try:
            category_scores_json = json.dumps(
                category_scores,
                ensure_ascii=False,
                allow_nan=False,
            )
            evaluation_details_json = json.dumps(
                evaluation_details,
                ensure_ascii=False,
                allow_nan=False,
            )
        except (TypeError, ValueError) as error:
            raise DatabaseError("Evaluation results could not be serialized.") from error

        evaluated_at = _text(evaluation.get("evaluated_at")) or datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )
        prepared_evaluations.append(
            (
                candidate_id,
                job_title,
                job_description,
                _serialize_evaluation_list(
                    evaluation.get("required_skills"),
                    "Required skills",
                ),
                _serialize_evaluation_list(
                    evaluation.get("experience_keywords"),
                    "Experience keywords",
                ),
                _serialize_evaluation_list(
                    evaluation.get("education_keywords"),
                    "Education keywords",
                ),
                _serialize_evaluation_list(
                    evaluation.get("project_certification_keywords"),
                    "Project and certification keywords",
                ),
                overall_score,
                category_scores_json,
                evaluation_details_json,
                evaluated_at,
            )
        )

    candidate_ids = [evaluation[0] for evaluation in prepared_evaluations]
    if len(candidate_ids) != len(set(candidate_ids)):
        raise DatabaseError("Each candidate can be evaluated only once per submission.")

    with _connection() as connection:
        for candidate_id in candidate_ids:
            exists = connection.execute(
                "SELECT 1 FROM candidates WHERE candidate_id = ?",
                (candidate_id,),
            ).fetchone()
            if exists is None:
                raise DatabaseError(
                    f"Candidate {candidate_id} no longer exists in resumes.db."
                )

        evaluation_ids = []
        for values in prepared_evaluations:
            cursor = connection.execute(
                """
                INSERT INTO resume_evaluations (
                    candidate_id, job_title, job_description, required_skills,
                    experience_keywords, education_keywords,
                    project_certification_keywords, overall_score,
                    category_scores_json, evaluation_details_json, evaluated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                values,
            )
            evaluation_ids.append(cursor.lastrowid)

    return evaluation_ids


def get_scoring_job_profiles():
    with _connection() as connection:
        rows = connection.execute(
            """
            SELECT job_title, job_description, required_skills,
                   experience_keywords, education_keywords,
                   project_certification_keywords,
                   MIN(evaluation_id) AS job_profile_id,
                   MAX(evaluation_id) AS latest_evaluation_id,
                   MAX(evaluated_at) AS latest_evaluated_at
            FROM resume_evaluations
            GROUP BY job_title, job_description, required_skills,
                     experience_keywords, education_keywords,
                     project_certification_keywords
            ORDER BY latest_evaluation_id DESC
            LIMIT 50
            """
        ).fetchall()

    job_profiles = []
    for row in rows:
        profile = {
            "job_title": row["job_title"],
            "job_description": row["job_description"],
            "job_profile_id": row["job_profile_id"],
            "latest_evaluation_id": row["latest_evaluation_id"],
            "latest_evaluated_at": row["latest_evaluated_at"],
        }
        for field in (
            "required_skills",
            "experience_keywords",
            "education_keywords",
            "project_certification_keywords",
        ):
            try:
                values = json.loads(row[field])
            except json.JSONDecodeError as error:
                raise DatabaseError(
                    f"Saved job profile has invalid {field.replace('_', ' ')} data."
                ) from error
            if not isinstance(values, list) or not all(
                isinstance(value, str) for value in values
            ):
                raise DatabaseError(
                    f"Saved job profile has invalid {field.replace('_', ' ')} data."
                )
            profile[field] = values
        job_profiles.append(profile)

    return job_profiles


def get_recent_resume_evaluations(limit=20):
    if isinstance(limit, bool) or not isinstance(limit, int) or limit < 1:
        raise DatabaseError("Evaluation history limit must be a positive integer.")

    with _connection() as connection:
        rows = connection.execute(
            """
            SELECT evaluation.evaluation_id, evaluation.candidate_id,
                   candidate.name AS candidate_name, evaluation.job_title,
                   evaluation.overall_score, evaluation.evaluated_at
            FROM resume_evaluations AS evaluation
            JOIN candidates AS candidate
              ON candidate.candidate_id = evaluation.candidate_id
            ORDER BY evaluation.evaluation_id DESC
            LIMIT ?
            """,
            (limit,),
        ).fetchall()

    return [dict(row) for row in rows]


def get_resume_evaluations_for_job_profile(job_profile_id):
    if (
        isinstance(job_profile_id, bool)
        or not isinstance(job_profile_id, int)
        or job_profile_id < 1
    ):
        raise DatabaseError("Saved job profile ID must be a positive integer.")

    with _connection() as connection:
        profile_row = connection.execute(
            """
            SELECT job_title, job_description, required_skills,
                   experience_keywords, education_keywords,
                   project_certification_keywords
            FROM resume_evaluations
            WHERE evaluation_id = ?
            """,
            (job_profile_id,),
        ).fetchone()
        if profile_row is None:
            raise DatabaseError("The selected saved job profile no longer exists.")

        profile_values = tuple(
            profile_row[field]
            for field in (
                "job_title",
                "job_description",
                "required_skills",
                "experience_keywords",
                "education_keywords",
                "project_certification_keywords",
            )
        )
        rows = connection.execute(
            """
            SELECT evaluation.evaluation_id, evaluation.candidate_id,
                   candidate.name AS candidate_name,
                   candidate.technical_skills,
                   evaluation.overall_score,
                   evaluation.category_scores_json,
                   evaluation.evaluation_details_json,
                   evaluation.evaluated_at
            FROM resume_evaluations AS evaluation
            JOIN candidates AS candidate
              ON candidate.candidate_id = evaluation.candidate_id
            WHERE evaluation.job_title = ?
              AND evaluation.job_description = ?
              AND evaluation.required_skills = ?
              AND evaluation.experience_keywords = ?
              AND evaluation.education_keywords = ?
              AND evaluation.project_certification_keywords = ?
            ORDER BY evaluation.evaluation_id DESC
            """,
            profile_values,
        ).fetchall()
        all_candidates = connection.execute(
            """
            SELECT candidate_id, name
            FROM candidates
            ORDER BY candidate_id
            """
        ).fetchall()

    def decode_mapping(serialized_value, field_name):
        try:
            value = json.loads(serialized_value)
        except json.JSONDecodeError as error:
            raise DatabaseError(
                f"Saved evaluation has invalid {field_name} data."
            ) from error
        if not isinstance(value, dict):
            raise DatabaseError(
                f"Saved evaluation has invalid {field_name} data."
            )
        return value

    def decode_string_list(value, field_name):
        if value is None:
            return []
        if not isinstance(value, list) or not all(
            isinstance(item, str) for item in value
        ):
            raise DatabaseError(
                f"Saved evaluation has invalid {field_name} data."
            )
        return value

    job_profile = {
        "job_profile_id": job_profile_id,
        "job_title": profile_row["job_title"],
        "job_description": profile_row["job_description"],
    }
    for field in (
        "required_skills",
        "experience_keywords",
        "education_keywords",
        "project_certification_keywords",
    ):
        try:
            values = json.loads(profile_row[field])
        except json.JSONDecodeError as error:
            raise DatabaseError(
                f"Saved job profile has invalid {field.replace('_', ' ')} data."
            ) from error
        if not isinstance(values, list) or not all(
            isinstance(value, str) for value in values
        ):
            raise DatabaseError(
                f"Saved job profile has invalid {field.replace('_', ' ')} data."
            )
        job_profile[field] = values

    ranked_candidates = []
    seen_candidate_ids = set()
    for row in rows:
        candidate_id = row["candidate_id"]
        if candidate_id in seen_candidate_ids:
            continue
        seen_candidate_ids.add(candidate_id)

        try:
            overall_score = float(row["overall_score"])
        except (TypeError, ValueError) as error:
            raise DatabaseError("Saved evaluation has an invalid overall score.") from error
        if not math.isfinite(overall_score) or not 0 <= overall_score <= 100:
            raise DatabaseError("Saved evaluation has an invalid overall score.")

        category_scores = decode_mapping(
            row["category_scores_json"],
            "category scores",
        )
        for category, score in category_scores.items():
            if score is None:
                continue
            if (
                isinstance(score, bool)
                or not isinstance(score, (int, float))
                or not math.isfinite(score)
                or not 0 <= score <= 100
            ):
                raise DatabaseError(
                    f"Saved evaluation has an invalid score for {category}."
                )

        details = decode_mapping(
            row["evaluation_details_json"],
            "evaluation details",
        )
        category_details = details.get("category_details")
        if category_details is None:
            category_details = {}
        if not isinstance(category_details, dict):
            raise DatabaseError(
                "Saved evaluation has invalid category details data."
            )
        for category, evidence in list(category_details.items()):
            if evidence is None:
                evidence = {}
            if not isinstance(evidence, dict):
                raise DatabaseError(
                    f"Saved evaluation has invalid evidence for {category}."
                )
            evidence["matching"] = decode_string_list(
                evidence.get("matching"),
                f"{category} matching criteria",
            )
            evidence["missing"] = decode_string_list(
                evidence.get("missing"),
                f"{category} missing criteria",
            )
            reason = evidence.get("reason")
            if reason is not None and not isinstance(reason, str):
                raise DatabaseError(
                    f"Saved evaluation has invalid reason for {category}."
                )
            category_details[category] = evidence
        details["category_details"] = category_details
        matching_skills = decode_string_list(
            details.get("matching_skills"),
            "matching skills",
        )
        missing_skills = decode_string_list(
            details.get("missing_skills"),
            "missing skills",
        )
        try:
            serialized_skills = json.loads(row["technical_skills"])
        except json.JSONDecodeError as error:
            raise DatabaseError(
                f"Candidate {candidate_id} has invalid skill data."
            ) from error
        skills = decode_string_list(serialized_skills, "candidate skills")
        for field in ("strengths", "suggestions"):
            details[field] = decode_string_list(details.get(field), field)

        ranked_candidates.append(
            {
                "evaluation_id": row["evaluation_id"],
                "candidate_id": candidate_id,
                "candidate_name": row["candidate_name"] or "",
                "skills": skills,
                "overall_score": overall_score,
                "category_scores": category_scores,
                "details": details,
                "matching_skills": matching_skills,
                "missing_skills": missing_skills,
                "evaluated_at": row["evaluated_at"] or "",
            }
        )

    ranked_candidates.sort(
        key=lambda evaluation: (
            -evaluation["overall_score"],
            evaluation["candidate_id"],
        )
    )
    unscored_candidates = [
        {
            "candidate_id": candidate["candidate_id"],
            "candidate_name": candidate["name"] or "",
        }
        for candidate in all_candidates
        if candidate["candidate_id"] not in seen_candidate_ids
    ]
    return {
        "job_profile": job_profile,
        "ranked_candidates": ranked_candidates,
        "unscored_candidates": unscored_candidates,
    }


def save_candidate(candidate):
    skills = candidate.get("Skills") or []
    if isinstance(skills, str):
        skills = [skills]
    skills = [skill for skill in skills if isinstance(skill, str)]

    resume_file_data = candidate.get("Resume file data")
    if resume_file_data is not None:
        try:
            resume_file_data = bytes(resume_file_data)
        except (TypeError, ValueError) as error:
            raise DatabaseError("Original resume data must be binary.") from error

    name = _text(candidate.get("Name"))
    email = _text(candidate.get("Email"))
    phone = _text(candidate.get("Phone"))
    education = _text(candidate.get("Education"))
    experience = _text(candidate.get("Experience"))
    projects = _text(candidate.get("Projects"))
    certifications = _text(candidate.get("Certifications"))
    resume_text = _text(candidate.get("Resume text"))
    resume_filename = _text(candidate.get("Resume file"))
    processed_at = _text(candidate.get("Processed at")) or datetime.now().strftime(
        "%Y-%m-%d %H:%M"
    )
    serialized_skills = json.dumps(skills, ensure_ascii=False)

    fingerprint_fields = {
        "name": _normalized(name),
        "email": _normalized(email),
        "phone": _normalized(phone),
        "technical_skills": sorted({_normalized(skill) for skill in skills}),
        "education": _normalized(education),
        "experience": _normalized(experience),
        "projects": _normalized(projects),
        "certifications": _normalized(certifications),
        "resume_filename": _normalized(resume_filename),
    }
    legacy_fingerprint_content = json.dumps(
        fingerprint_fields,
        ensure_ascii=False,
        sort_keys=True,
    ).encode("utf-8")
    resume_hash = (
        hash_resume_file(resume_file_data)
        if resume_file_data is not None
        else None
    )
    legacy_record_fingerprint = hashlib.sha256(
        legacy_fingerprint_content
    ).hexdigest()
    if resume_hash is not None:
        fingerprint_fields["resume_hash"] = resume_hash
    fingerprint_content = json.dumps(
        fingerprint_fields,
        ensure_ascii=False,
        sort_keys=True,
    ).encode("utf-8")
    record_fingerprint = hashlib.sha256(fingerprint_content).hexdigest()

    values = (
        name,
        email,
        phone,
        serialized_skills,
        education,
        experience,
        projects,
        certifications,
        resume_text,
        resume_filename,
        processed_at,
        resume_file_data,
        resume_hash,
        record_fingerprint,
    )

    with _connection() as connection:
        existing = _find_existing_candidate(
            connection,
            resume_hash,
            legacy_record_fingerprint,
        )
        if existing:
            connection.execute(
                """
                UPDATE candidates
                SET original_resume_text = CASE
                        WHEN original_resume_text = '' THEN ?
                        ELSE original_resume_text
                    END,
                    resume_filename = CASE
                        WHEN resume_filename = '' THEN ?
                        ELSE resume_filename
                    END,
                    resume_file_data = CASE
                        WHEN resume_file_data IS NULL THEN ?
                        ELSE resume_file_data
                    END,
                    resume_hash = COALESCE(resume_hash, ?),
                    record_fingerprint = CASE
                        WHEN resume_hash IS NULL AND ? IS NOT NULL THEN ?
                        ELSE record_fingerprint
                    END
                WHERE candidate_id = ?
                """,
                (
                    resume_text,
                    resume_filename,
                    resume_file_data,
                    resume_hash,
                    resume_hash,
                    record_fingerprint,
                    existing["candidate_id"],
                ),
            )
            return existing["candidate_id"], False

        cursor = connection.execute(
            """
            INSERT INTO candidates (
                name, email, phone, technical_skills, education, experience,
                projects, certifications, original_resume_text, resume_filename,
                processed_at, resume_file_data, resume_hash, record_fingerprint
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT DO NOTHING
            """,
            values,
        )
        if cursor.rowcount == 0:
            existing = _find_existing_candidate(
                connection,
                resume_hash,
                legacy_record_fingerprint,
            )
            if existing:
                return existing["candidate_id"], False
            raise DatabaseError("Candidate could not be saved due to a duplicate key.")

        return cursor.lastrowid, True


def get_candidates():
    with _connection() as connection:
        rows = connection.execute(
            """
            SELECT candidate_id, name, email, phone, technical_skills,
                   education, experience, projects, certifications,
                   original_resume_text, resume_filename, processed_at,
                   resume_file_data
            FROM candidates
            ORDER BY candidate_id
            """
        ).fetchall()

    candidates = []
    for row in rows:
        skills = _decode_candidate_skills(
            row["technical_skills"],
            row["candidate_id"],
        )
        candidates.append(
            {
                "Candidate ID": row["candidate_id"],
                "Name": row["name"],
                "Email": row["email"],
                "Phone": row["phone"],
                "Skills": skills,
                "Education": row["education"],
                "Experience": row["experience"],
                "Projects": row["projects"],
                "Certifications": row["certifications"],
                "Resume text": row["original_resume_text"],
                "Resume file": row["resume_filename"],
                "Processed at": row["processed_at"],
                "Resume file data": row["resume_file_data"],
            }
        )

    return candidates


def get_dashboard_overview(activity_days=7, candidate_search=""):
    if isinstance(activity_days, bool) or activity_days not in (7, 30):
        raise DatabaseError("Dashboard activity range must be 7 or 30 days.")

    today = datetime.now().date()
    activity_start = today - timedelta(days=activity_days - 1)
    current_month_start = today.replace(day=1)
    previous_month_end = current_month_start - timedelta(days=1)
    previous_month_start = previous_month_end.replace(day=1)
    previous_month_to_date_end = previous_month_start.replace(
        day=min(
            today.day,
            calendar.monthrange(
                previous_month_start.year,
                previous_month_start.month,
            )[1],
        )
    )
    current_end = today.isoformat()
    current_start = current_month_start.isoformat()
    previous_start = previous_month_start.isoformat()
    previous_end = previous_month_to_date_end.isoformat()
    activity_start_text = activity_start.isoformat()

    normalized_search = _text(candidate_search).strip().casefold()
    escaped_search = (
        normalized_search.replace("!", "!!")
        .replace("%", "!%")
        .replace("_", "!_")
    )
    search_pattern = f"%{escaped_search}%"
    recent_limit = 20 if normalized_search else 8

    with _connection() as connection:
        total_resumes = connection.execute(
            "SELECT COUNT(*) FROM candidates"
        ).fetchone()[0]
        candidates_analyzed = connection.execute(
            "SELECT COUNT(DISTINCT candidate_id) FROM resume_evaluations"
        ).fetchone()[0]
        average_score = connection.execute(
            """
            WITH ranked_evaluations AS (
                SELECT overall_score,
                       ROW_NUMBER() OVER (
                           PARTITION BY candidate_id
                           ORDER BY evaluation_id DESC
                       ) AS evaluation_rank
                FROM resume_evaluations
            )
            SELECT AVG(overall_score)
            FROM ranked_evaluations
            WHERE evaluation_rank = 1
            """
        ).fetchone()[0]
        resume_month_counts = connection.execute(
            """
            SELECT
                SUM(CASE WHEN substr(processed_at, 1, 10) BETWEEN ? AND ?
                         THEN 1 ELSE 0 END) AS current_count,
                SUM(CASE WHEN substr(processed_at, 1, 10) BETWEEN ? AND ?
                         THEN 1 ELSE 0 END) AS previous_count
            FROM candidates
            WHERE substr(processed_at, 1, 10) BETWEEN ? AND ?
            """,
            (
                current_start,
                current_end,
                previous_start,
                previous_end,
                previous_start,
                current_end,
            ),
        ).fetchone()
        evaluation_month_counts = connection.execute(
            """
            SELECT
                COUNT(DISTINCT CASE
                    WHEN substr(evaluated_at, 1, 10) BETWEEN ? AND ?
                    THEN candidate_id END) AS current_candidates,
                COUNT(DISTINCT CASE
                    WHEN substr(evaluated_at, 1, 10) BETWEEN ? AND ?
                    THEN candidate_id END) AS previous_candidates,
                AVG(CASE
                    WHEN substr(evaluated_at, 1, 10) BETWEEN ? AND ?
                    THEN overall_score END) AS current_average,
                AVG(CASE
                    WHEN substr(evaluated_at, 1, 10) BETWEEN ? AND ?
                    THEN overall_score END) AS previous_average
            FROM resume_evaluations
            WHERE substr(evaluated_at, 1, 10) BETWEEN ? AND ?
            """,
            (
                current_start,
                current_end,
                previous_start,
                previous_end,
                current_start,
                current_end,
                previous_start,
                previous_end,
                previous_start,
                current_end,
            ),
        ).fetchone()
        job_match_counts = connection.execute(
            """
            WITH job_profiles AS (
                SELECT candidate_id, job_title, job_description, required_skills,
                       experience_keywords, education_keywords,
                       project_certification_keywords,
                       MAX(evaluated_at) AS latest_evaluated_at
                FROM resume_evaluations
                GROUP BY candidate_id, job_title, job_description,
                         required_skills, experience_keywords,
                         education_keywords, project_certification_keywords
            )
            SELECT
                COUNT(*) AS total_matches,
                SUM(CASE
                    WHEN substr(latest_evaluated_at, 1, 10) BETWEEN ? AND ?
                    THEN 1 ELSE 0 END) AS current_matches,
                SUM(CASE
                    WHEN substr(latest_evaluated_at, 1, 10) BETWEEN ? AND ?
                    THEN 1 ELSE 0 END) AS previous_matches
            FROM job_profiles
            """,
            (
                current_start,
                current_end,
                previous_start,
                previous_end,
            ),
        ).fetchone()
        processed_activity = connection.execute(
            """
            SELECT substr(processed_at, 1, 10) AS activity_date, COUNT(*) AS total
            FROM candidates
            WHERE substr(processed_at, 1, 10) BETWEEN ? AND ?
            GROUP BY substr(processed_at, 1, 10)
            """,
            (activity_start_text, current_end),
        ).fetchall()
        matched_activity = connection.execute(
            """
            SELECT substr(evaluated_at, 1, 10) AS activity_date,
                   COUNT(DISTINCT candidate_id) AS total
            FROM resume_evaluations
            WHERE substr(evaluated_at, 1, 10) BETWEEN ? AND ?
            GROUP BY substr(evaluated_at, 1, 10)
            """,
            (activity_start_text, current_end),
        ).fetchall()
        candidate_rows = connection.execute(
            """
            WITH latest_evaluations AS (
                SELECT candidate_id, job_title, overall_score,
                       ROW_NUMBER() OVER (
                           PARTITION BY candidate_id
                           ORDER BY evaluation_id DESC
                       ) AS evaluation_rank
                FROM resume_evaluations
            )
            SELECT candidate.candidate_id, candidate.name, candidate.email,
                   candidate.technical_skills, candidate.processed_at,
                   latest.job_title, latest.overall_score
            FROM candidates AS candidate
            LEFT JOIN latest_evaluations AS latest
              ON latest.candidate_id = candidate.candidate_id
             AND latest.evaluation_rank = 1
            WHERE (? = ''
                   OR lower(candidate.name) LIKE ? ESCAPE '!'
                   OR lower(candidate.email) LIKE ? ESCAPE '!')
            ORDER BY candidate.candidate_id DESC
            LIMIT ?
            """,
            (
                normalized_search,
                search_pattern,
                search_pattern,
                recent_limit,
            ),
        ).fetchall()

    processed_by_date = {
        row["activity_date"]: row["total"] for row in processed_activity
    }
    matched_by_date = {
        row["activity_date"]: row["total"] for row in matched_activity
    }
    activity = [
        {
            "date": (activity_start + timedelta(days=day_offset)).isoformat(),
            "parsed_resumes": processed_by_date.get(
                (activity_start + timedelta(days=day_offset)).isoformat(),
                0,
            ),
            "matched_candidates": matched_by_date.get(
                (activity_start + timedelta(days=day_offset)).isoformat(),
                0,
            ),
        }
        for day_offset in range(activity_days)
    ]

    recent_candidates = []
    for row in candidate_rows:
        recent_candidates.append(
            {
                "candidate_id": row["candidate_id"],
                "name": row["name"] or "",
                "email": row["email"] or "",
                "skills": _decode_candidate_skills(
                    row["technical_skills"],
                    row["candidate_id"],
                ),
                "processed_at": row["processed_at"] or "",
                "job_title": row["job_title"] or "",
                "overall_score": row["overall_score"],
            }
        )

    return {
        "totals": {
            "resumes_processed": total_resumes,
            "candidates_analyzed": candidates_analyzed,
            "average_score": (
                round(average_score, 1)
                if average_score is not None
                else None
            ),
            "job_matches": job_match_counts["total_matches"] or 0,
        },
        "month_to_date": {
            "current": {
                "resumes_processed": resume_month_counts["current_count"] or 0,
                "candidates_analyzed": (
                    evaluation_month_counts["current_candidates"] or 0
                ),
                "average_score": (
                    round(evaluation_month_counts["current_average"], 1)
                    if evaluation_month_counts["current_average"] is not None
                    else None
                ),
                "job_matches": job_match_counts["current_matches"] or 0,
            },
            "previous": {
                "resumes_processed": resume_month_counts["previous_count"] or 0,
                "candidates_analyzed": (
                    evaluation_month_counts["previous_candidates"] or 0
                ),
                "average_score": (
                    round(evaluation_month_counts["previous_average"], 1)
                    if evaluation_month_counts["previous_average"] is not None
                    else None
                ),
                "job_matches": job_match_counts["previous_matches"] or 0,
            },
        },
        "activity": activity,
        "candidates": recent_candidates,
    }
