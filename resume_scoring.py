import re


SCORING_WEIGHTS = {
    "technical_skills": 50,
    "relevant_experience": 25,
    "education_relevance": 15,
    "projects_certifications": 10,
}
SCORING_LABELS = {
    "technical_skills": "Technical skills match",
    "relevant_experience": "Relevant experience",
    "education_relevance": "Education relevance",
    "projects_certifications": "Projects and certifications",
}

_ROLE_TITLE_STOPWORDS = {
    "associate",
    "experienced",
    "experience",
    "expert",
    "junior",
    "lead",
    "level",
    "mid",
    "of",
    "principal",
    "senior",
    "staff",
}
_EDUCATION_TERMS = (
    "computer science",
    "data science",
    "information technology",
    "information systems",
    "software engineering",
    "computer engineering",
    "business administration",
    "electrical engineering",
    "mathematics",
    "statistics",
    "engineering",
    "finance",
    "economics",
    "physics",
    "bachelor's",
    "bachelor",
    "b.s.",
    "b.sc.",
    "master's",
    "master",
    "m.s.",
    "m.sc.",
    "ph.d.",
    "doctorate",
    "associate's",
    "associate",
    "diploma",
)
_EDUCATION_TRIGGER = re.compile(
    r"\b(?:education|degree|bachelor|b\.?s\.?c?\.?|master|m\.?s\.?c?\.?|"
    r"ph\.?d\.?|doctorate|"
    r"associate|diploma|major|field of study|qualification)\b",
    re.IGNORECASE,
)
_EDUCATION_CANONICALIZATION = (
    (r"(?<!\w)(?:b\.?s\.?c?\.?|bachelor(?:['’]s)?)(?!\w)", "bachelor"),
    (r"(?<!\w)(?:m\.?s\.?c?\.?|master(?:['’]s)?)(?!\w)", "master"),
    (r"(?<!\w)(?:associate(?:['’]s)?)(?!\w)", "associate"),
    (r"(?<!\w)(?:ph\.?d\.?|doctorate)(?!\w)", "doctorate"),
)
_DISALLOWED_SCORING_TERMS = (
    "age",
    "aged",
    "young",
    "old",
    "date of birth",
    "birth date",
    "born",
    "sex",
    "gender",
    "male",
    "female",
    "man",
    "woman",
    "nonbinary",
    "non-binary",
    "race",
    "racial",
    "ethnicity",
    "ethnic",
    "religion",
    "religious",
    "marital",
    "pregnancy",
    "pregnant",
    "disability",
    "disabled",
    "handicap",
    "veteran",
    "national origin",
    "citizenship",
    "nationality",
)
_DISALLOWED_EDUCATION_PROXIES = (
    "university",
    "college",
    "school",
    "alma mater",
    "institution",
    "gpa",
    "class rank",
    "graduation year",
    "graduated",
)


def find_disallowed_scoring_terms(keyword_groups, education_keywords=None):
    disallowed_terms = []
    seen = set()
    for keyword_group in keyword_groups:
        for keyword in keyword_group:
            if not isinstance(keyword, str):
                continue
            normalized = keyword.casefold()
            if _contains_disallowed_term(normalized, _DISALLOWED_SCORING_TERMS):
                if normalized not in seen:
                    disallowed_terms.append(keyword)
                    seen.add(normalized)

    for keyword in education_keywords or []:
        if not isinstance(keyword, str):
            continue
        normalized = keyword.casefold()
        if _contains_disallowed_term(
            normalized,
            _DISALLOWED_EDUCATION_PROXIES,
        ):
            if normalized not in seen:
                disallowed_terms.append(keyword)
                seen.add(normalized)
    return disallowed_terms


def _contains_disallowed_term(value, blocked_terms):
    for blocked_term in blocked_terms:
        pattern = re.escape(blocked_term).replace(r"\ ", r"\s+")
        if re.search(r"(?<!\w)" + pattern + r"(?!\w)", value):
            return True
    return False


def parse_keywords(value):
    if not isinstance(value, str):
        return []

    keywords = []
    seen = set()
    for keyword in re.split(r"[,;\n]+", value):
        keyword = re.sub(r"\s+", " ", keyword).strip()
        normalized = keyword.casefold()
        if keyword and normalized not in seen:
            keywords.append(keyword)
            seen.add(normalized)
    return keywords


def derive_role_keywords(job_title):
    if not isinstance(job_title, str):
        return []

    keywords = []
    for keyword in re.findall(r"[A-Za-z0-9+#.]+", job_title):
        if (
            keyword.casefold() not in _ROLE_TITLE_STOPWORDS
            and not find_disallowed_scoring_terms([[keyword]])
        ):
            keywords.append(keyword)
    return parse_keywords("\n".join(keywords))


def extract_education_keywords(job_description):
    if not isinstance(job_description, str):
        return []

    education_text = " ".join(
        clause
        for clause in re.split(r"[\n;]+", job_description)
        if _EDUCATION_TRIGGER.search(clause)
    )
    if not education_text:
        return []

    education_terms = []
    seen = set()
    for term in _EDUCATION_TERMS:
        pattern = re.escape(term).replace(r"\ ", r"\s+")
        if re.search(
            r"(?<!\w)" + pattern + r"(?!\w)",
            education_text,
            re.IGNORECASE,
        ):
            normalized_term = canonicalize_education_keywords([term])[0]
            if normalized_term.casefold() not in seen:
                education_terms.append(normalized_term)
                seen.add(normalized_term.casefold())
    return parse_keywords("\n".join(education_terms))


def canonicalize_education_keywords(keywords):
    normalized_keywords = []
    for keyword in keywords:
        normalized_keyword = keyword
        for pattern, canonical_term in _EDUCATION_CANONICALIZATION:
            normalized_keyword = re.sub(
                pattern,
                canonical_term,
                normalized_keyword,
                flags=re.IGNORECASE,
            )
        normalized_keyword = re.sub(
            r"\b(bachelor|master|associate|doctorate)"
            r"(?:\s+degree)?\s+in\b",
            r"\1",
            normalized_keyword,
            flags=re.IGNORECASE,
        )
        normalized_keyword = re.sub(
            r"\b(bachelor|master|associate|doctorate)\s+degree\b",
            r"\1",
            normalized_keyword,
            flags=re.IGNORECASE,
        )
        normalized_keyword = re.sub(r"\s+", " ", normalized_keyword).strip()
        if normalized_keyword:
            normalized_keywords.append(normalized_keyword)
    return parse_keywords("\n".join(normalized_keywords))


def normalize_education_evidence(evidence):
    if not isinstance(evidence, str):
        return ""

    normalized_evidence = evidence
    for pattern, canonical_term in _EDUCATION_CANONICALIZATION:
        normalized_evidence = re.sub(
            pattern,
            canonical_term,
            normalized_evidence,
            flags=re.IGNORECASE,
        )
    return re.sub(r"\s+", " ", normalized_evidence).strip()


def score_text_criteria(evidence, keywords):
    keywords = parse_keywords("\n".join(keywords)) if keywords else []
    if not keywords:
        return {
            "score": None,
            "matching": [],
            "missing": [],
            "reason": "No job-related keywords were specified.",
        }

    if not isinstance(evidence, str) or not evidence.strip():
        return {
            "score": None,
            "matching": [],
            "missing": keywords,
            "reason": "No matching resume section was extracted.",
        }

    normalized_evidence = re.sub(r"\s+", " ", evidence).casefold()
    matching = []
    missing = []
    for keyword in keywords:
        normalized_keyword = re.sub(r"\s+", " ", keyword).casefold()
        pattern = re.escape(normalized_keyword).replace(r"\ ", r"\s+")
        if re.search(r"(?<!\w)" + pattern + r"(?!\w)", normalized_evidence):
            matching.append(keyword)
        else:
            missing.append(keyword)

    return {
        "score": round(len(matching) / len(keywords) * 100, 1),
        "matching": matching,
        "missing": missing,
        "reason": "",
    }


def calculate_overall_score(category_scores):
    available_categories = []
    for category, weight in SCORING_WEIGHTS.items():
        score = category_scores.get(category)
        if score is None:
            continue
        if isinstance(score, bool) or not isinstance(score, (int, float)):
            raise ValueError(f"{category} score must be numeric or None.")
        if not 0 <= score <= 100:
            raise ValueError(f"{category} score must be between 0 and 100.")
        available_categories.append((weight, float(score)))

    assessable_weight = sum(weight for weight, _ in available_categories)
    if not assessable_weight:
        return None, 0

    overall_score = sum(weight * score for weight, score in available_categories)
    return round(overall_score / assessable_weight, 1), assessable_weight


def evaluate_candidate(
    candidate,
    required_skills,
    matching_skills,
    missing_skills,
    experience_keywords,
    education_keywords,
    project_certification_keywords,
):
    if not required_skills:
        raise ValueError("At least one required skill is needed to score a resume.")

    experience = score_text_criteria(
        candidate.get("Experience"),
        experience_keywords,
    )
    education = score_text_criteria(
        normalize_education_evidence(candidate.get("Education")),
        canonicalize_education_keywords(education_keywords),
    )
    project_certification_evidence = "\n".join(
        value
        for value in (
            candidate.get("Projects"),
            candidate.get("Certifications"),
        )
        if isinstance(value, str) and value.strip()
    )
    projects_certifications = score_text_criteria(
        project_certification_evidence,
        project_certification_keywords,
    )
    technical_skills_score = round(
        len(matching_skills) / len(required_skills) * 100,
        1,
    )
    technical_skills = {
        "score": technical_skills_score,
        "matching": list(matching_skills),
        "missing": list(missing_skills),
        "reason": (
            "No extracted technical skills were found in this resume."
            if not candidate.get("Skills")
            else ""
        ),
    }
    category_scores = {
        "technical_skills": technical_skills_score,
        "relevant_experience": experience["score"],
        "education_relevance": education["score"],
        "projects_certifications": projects_certifications["score"],
    }
    overall_score, assessable_weight = calculate_overall_score(category_scores)

    strengths = []
    if matching_skills:
        strengths.append(
            "Matches required skills: " + ", ".join(matching_skills)
        )
    if experience["matching"]:
        strengths.append(
            "Experience evidence includes: " + ", ".join(experience["matching"])
        )
    if education["matching"]:
        strengths.append(
            "Education evidence includes: " + ", ".join(education["matching"])
        )
    if projects_certifications["matching"]:
        strengths.append(
            "Projects or certifications include: "
            + ", ".join(projects_certifications["matching"])
        )
    if not strengths:
        strengths.append("No matching evidence was found in the scored categories.")

    suggestions = []
    if missing_skills:
        suggestions.append(
            "If accurate, add evidence for required skills: "
            + ", ".join(missing_skills)
        )
    if experience["score"] is None:
        suggestions.append(
            "Add or clarify relevant experience information if available."
        )
    elif experience["missing"]:
        suggestions.append(
            "If applicable, clarify experience related to: "
            + ", ".join(experience["missing"])
        )
    if education["score"] is None and education_keywords:
        suggestions.append(
            "Clarify job-related education or equivalent training if applicable."
        )
    elif education["missing"]:
        suggestions.append(
            "If applicable, clarify education related to: "
            + ", ".join(education["missing"])
        )
    if projects_certifications["score"] is None:
        suggestions.append(
            "Add relevant project or certification details if available."
        )
    elif projects_certifications["missing"]:
        suggestions.append(
            "If available, add project or certification evidence for: "
            + ", ".join(projects_certifications["missing"])
        )
    if not suggestions:
        suggestions.append(
            "Review the evidence with the candidate; the score is not a hiring decision."
        )

    return {
        "overall_score": overall_score,
        "assessable_weight": assessable_weight,
        "category_scores": category_scores,
        "category_details": {
            "technical_skills": technical_skills,
            "relevant_experience": experience,
            "education_relevance": education,
            "projects_certifications": projects_certifications,
        },
        "matching_skills": list(matching_skills),
        "missing_skills": list(missing_skills),
        "experience": experience,
        "education": education,
        "projects_certifications": projects_certifications,
        "strengths": strengths,
        "suggestions": suggestions,
    }
