import json
import tempfile
import unittest
from pathlib import Path

import database


class EvaluationDatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.original_database_path = database.DATABASE_PATH
        database.DATABASE_PATH = Path(self.temporary_directory.name) / "resumes.db"
        database.initialize_database()

        self.candidate_ids = []
        for name, email in (
            ("Candidate One", "one@example.test"),
            ("Candidate Two", "two@example.test"),
        ):
            candidate_id, inserted = database.save_candidate(
                {
                    "Name": name,
                    "Email": email,
                    "Phone": "",
                    "Skills": ["Python"],
                    "Education": "",
                    "Experience": "Data analysis",
                    "Projects": "Python reporting",
                    "Certifications": "",
                    "Resume text": "",
                    "Resume file": f"{name.lower().replace(' ', '-')}.docx",
                }
            )
            self.assertTrue(inserted)
            self.candidate_ids.append(candidate_id)

    def tearDown(self):
        database.DATABASE_PATH = self.original_database_path
        self.temporary_directory.cleanup()

    def test_saves_multiple_candidate_results_and_reuses_job_context(self):
        evaluations = [
            self._evaluation(candidate_id, score)
            for candidate_id, score in zip(self.candidate_ids, (82.5, 65.0))
        ]

        evaluation_ids = database.save_resume_evaluations(evaluations)
        self.assertEqual(len(evaluation_ids), 2)

        recent = database.get_recent_resume_evaluations()
        self.assertEqual(len(recent), 2)
        self.assertEqual(
            {evaluation["candidate_id"] for evaluation in recent},
            set(self.candidate_ids),
        )
        self.assertEqual(
            {evaluation["overall_score"] for evaluation in recent},
            {82.5, 65.0},
        )

        profiles = database.get_scoring_job_profiles()
        self.assertEqual(len(profiles), 1)
        self.assertEqual(profiles[0]["job_title"], "Data analyst")
        self.assertEqual(profiles[0]["required_skills"], ["Python", "SQL"])

        with database._connection() as connection:
            row = connection.execute(
                """
                SELECT candidate_id, job_title, overall_score,
                       category_scores_json, evaluation_details_json,
                       evaluated_at
                FROM resume_evaluations
                WHERE evaluation_id = ?
                """,
                (evaluation_ids[0],),
            ).fetchone()
        self.assertEqual(row["candidate_id"], self.candidate_ids[0])
        self.assertEqual(row["job_title"], "Data analyst")
        self.assertEqual(row["overall_score"], 82.5)
        self.assertEqual(json.loads(row["category_scores_json"])["technical_skills"], 50)
        self.assertEqual(json.loads(row["evaluation_details_json"])["strengths"], ["Python"])
        self.assertTrue(row["evaluated_at"])

    def test_invalid_candidate_prevents_partial_batch_save(self):
        evaluations = [
            self._evaluation(self.candidate_ids[0], 82.5),
            self._evaluation(999999, 65.0),
        ]

        with self.assertRaises(database.DatabaseError):
            database.save_resume_evaluations(evaluations)

        with database._connection() as connection:
            count = connection.execute(
                "SELECT count(*) FROM resume_evaluations"
            ).fetchone()[0]
        self.assertEqual(count, 0)

    @staticmethod
    def _evaluation(candidate_id, score):
        return {
            "candidate_id": candidate_id,
            "job_title": "Data analyst",
            "job_description": "Analyze data with Python and SQL.",
            "required_skills": ["Python", "SQL"],
            "experience_keywords": ["data analysis"],
            "education_keywords": [],
            "project_certification_keywords": ["Python"],
            "overall_score": score,
            "category_scores": {
                "technical_skills": 50,
                "relevant_experience": 100,
                "education_relevance": None,
                "projects_certifications": 100,
            },
            "details": {"strengths": ["Python"]},
            "evaluated_at": "2026-11-21 18:00:00",
        }


if __name__ == "__main__":
    unittest.main()
