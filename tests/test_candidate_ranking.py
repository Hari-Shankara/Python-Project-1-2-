import tempfile
import unittest
from pathlib import Path

import database
from streamlit.testing.v1 import AppTest


class CandidateRankingDatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.original_database_path = database.DATABASE_PATH
        database.DATABASE_PATH = Path(self.temporary_directory.name) / "resumes.db"
        database.initialize_database()

        self.candidate_ids = []
        for name, email, skills in (
            ("Candidate Ada", "ada@example.test", ["Python", "SQL"]),
            ("Candidate Ben", "ben@example.test", ["Python"]),
            ("", "incomplete@example.test", []),
            ("Not Evaluated", "none@example.test", []),
        ):
            candidate_id, inserted = database.save_candidate(
                {
                    "Name": name,
                    "Email": email,
                    "Phone": "",
                    "Skills": skills,
                    "Education": "",
                    "Experience": "",
                    "Projects": "",
                    "Certifications": "",
                    "Resume text": "",
                    "Resume file": f"candidate-{len(self.candidate_ids)}.docx",
                }
            )
            self.assertTrue(inserted)
            self.candidate_ids.append(candidate_id)

    def tearDown(self):
        database.DATABASE_PATH = self.original_database_path
        self.temporary_directory.cleanup()

    def test_ranking_uses_latest_saved_score_per_candidate_and_job(self):
        ada_id, ben_id, incomplete_id, _ = self.candidate_ids
        database.save_resume_evaluations(
            [
                self._evaluation(ada_id, 60, evaluated_at="2026-11-20 09:00:00"),
                self._evaluation(ben_id, 85),
                self._evaluation(incomplete_id, 45),
            ]
        )
        database.save_resume_evaluations(
            [self._evaluation(ada_id, 85, evaluated_at="2026-11-21 09:00:00")]
        )
        database.save_resume_evaluations(
            [
                self._evaluation(
                    ben_id,
                    99,
                    job_title="Data engineer",
                    evaluated_at="2026-11-21 10:00:00",
                )
            ]
        )

        analyst_profile = next(
            profile
            for profile in database.get_scoring_job_profiles()
            if profile["job_title"] == "Data analyst"
        )
        ranking = database.get_resume_evaluations_for_job_profile(
            analyst_profile["job_profile_id"]
        )

        ranked_candidates = ranking["ranked_candidates"]
        self.assertEqual(
            [candidate["overall_score"] for candidate in ranked_candidates],
            [85, 85, 45],
        )
        self.assertEqual(
            {candidate["candidate_id"] for candidate in ranked_candidates},
            {ada_id, ben_id, incomplete_id},
        )
        self.assertEqual(
            ranking["unscored_candidates"],
            [{"candidate_id": self.candidate_ids[3], "candidate_name": "Not Evaluated"}],
        )

        ada = next(
            candidate
            for candidate in ranked_candidates
            if candidate["candidate_id"] == ada_id
        )
        self.assertEqual(ada["details"]["strengths"], ["latest saved evidence"])
        self.assertEqual(ada["matching_skills"], ["Python"])
        self.assertIsNone(ada["category_scores"]["education_relevance"])
        self.assertEqual(
            next(
                candidate
                for candidate in ranked_candidates
                if candidate["candidate_id"] == incomplete_id
            )["candidate_name"],
            "",
        )

    def test_invalid_job_profile_id_is_reported(self):
        with self.assertRaises(database.DatabaseError):
            database.get_resume_evaluations_for_job_profile(999)

    def test_ranking_page_filters_compares_and_offers_csv_export(self):
        ada_id, ben_id, incomplete_id, _ = self.candidate_ids
        evaluations = [
            self._evaluation(ada_id, 91),
            self._evaluation(ben_id, 72),
            self._evaluation(incomplete_id, 45),
        ]
        evaluations[0]["details"]["matching_skills"] = ["Python", "SQL"]
        evaluations[0]["details"]["missing_skills"] = []
        database.save_resume_evaluations(evaluations)

        app = AppTest.from_file(
            str(Path(__file__).resolve().parents[1] / "app.py"),
            default_timeout=45,
        ).run()
        app.button(key="nav_candidate_ranking").click().run()

        self.assertFalse(app.exception, app.exception)
        self.assertEqual(
            list(app.dataframe[0].value["Overall score"]),
            [91.0, 72.0, 45.0],
        )
        self.assertEqual(
            app.download_button[0].label,
            "Export filtered ranking as CSV",
        )
        self.assertTrue(app.download_button[0].proto.url.endswith(".csv"))

        profile_id = database.get_scoring_job_profiles()[0]["job_profile_id"]
        app.slider(
            key=f"candidate_ranking_minimum_{profile_id}"
        ).set_value(80).run()
        self.assertFalse(app.exception, app.exception)
        self.assertEqual(len(app.dataframe[0].value), 1)

        app.slider(
            key=f"candidate_ranking_minimum_{profile_id}"
        ).set_value(0).run()
        app.multiselect(
            key=f"candidate_ranking_skills_{profile_id}"
        ).set_value(["SQL"]).run()
        self.assertFalse(app.exception, app.exception)
        self.assertEqual(
            list(app.dataframe[0].value["Candidate"]),
            ["Candidate Ada"],
        )

        app.multiselect(
            key=f"candidate_ranking_skills_{profile_id}"
        ).set_value([]).run()
        app.multiselect(
            key=f"candidate_ranking_compare_{profile_id}"
        ).set_value([ada_id, ben_id]).run()
        self.assertFalse(app.exception, app.exception)
        self.assertEqual(len(app.dataframe), 2)

    @staticmethod
    def _evaluation(
        candidate_id,
        score,
        job_title="Data analyst",
        evaluated_at="2026-11-21 08:00:00",
    ):
        return {
            "candidate_id": candidate_id,
            "job_title": job_title,
            "job_description": f"Evaluate candidates for {job_title}.",
            "required_skills": ["Python", "SQL"],
            "experience_keywords": ["analysis"],
            "education_keywords": [],
            "project_certification_keywords": ["Python"],
            "overall_score": score,
            "category_scores": {
                "technical_skills": score,
                "relevant_experience": 80,
                "education_relevance": None,
                "projects_certifications": 70,
            },
            "details": {
                "category_details": {
                    "technical_skills": {
                        "matching": ["Python"],
                        "missing": ["SQL"],
                        "reason": "",
                    }
                },
                "matching_skills": ["Python"],
                "missing_skills": ["SQL"],
                "strengths": ["latest saved evidence"],
                "suggestions": [],
                "assessable_weight": 85,
            },
            "evaluated_at": evaluated_at,
        }


if __name__ == "__main__":
    unittest.main()
