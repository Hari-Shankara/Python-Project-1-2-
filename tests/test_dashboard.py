import tempfile
import unittest
from datetime import datetime, timedelta
from io import BytesIO
from pathlib import Path

import database
import docx
import pymupdf as fitz
from streamlit.testing.v1 import AppTest


class DashboardDatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.original_database_path = database.DATABASE_PATH
        database.DATABASE_PATH = Path(self.temporary_directory.name) / "resumes.db"
        database.initialize_database()

        today = datetime.now().date()
        previous_month_end = today.replace(day=1) - timedelta(days=1)
        previous_month_day = min(today.day, previous_month_end.day)
        self.today = today
        self.previous_month_date = previous_month_end.replace(
            day=previous_month_day
        )
        self.candidate_ids = []
        for name, processed_date in (
            ("Candidate Alpha", today),
            ("Candidate Beta", self.previous_month_date),
            ("Candidate Gamma", today),
        ):
            candidate_id, inserted = database.save_candidate(
                {
                    "Name": name,
                    "Email": f"{name.split()[-1].lower()}@example.test",
                    "Phone": "",
                    "Skills": ["Python"],
                    "Education": "",
                    "Experience": "",
                    "Projects": "",
                    "Certifications": "",
                    "Resume text": "",
                    "Resume file": f"{name.lower().replace(' ', '-')}.txt",
                    "Processed at": processed_date.strftime("%Y-%m-%d 09:00"),
                }
            )
            self.assertTrue(inserted)
            self.candidate_ids.append(candidate_id)

    def tearDown(self):
        database.DATABASE_PATH = self.original_database_path
        self.temporary_directory.cleanup()

    def test_dashboard_metrics_and_activity_use_persisted_records(self):
        alpha_id, beta_id, gamma_id = self.candidate_ids
        database.save_resume_evaluations(
            [
                self._evaluation(alpha_id, 80, "Data analyst", self.today),
                self._evaluation(beta_id, 60, "Data analyst", self.previous_month_date),
                self._evaluation(gamma_id, 70, "ML engineer", self.today),
            ]
        )
        database.save_resume_evaluations(
            [self._evaluation(alpha_id, 90, "Data analyst", self.today)]
        )

        overview = database.get_dashboard_overview()
        self.assertEqual(
            overview["totals"],
            {
                "resumes_processed": 3,
                "candidates_analyzed": 3,
                "average_score": 73.3,
                "job_matches": 3,
            },
        )
        self.assertEqual(
            overview["month_to_date"]["current"],
            {
                "resumes_processed": 2,
                "candidates_analyzed": 2,
                "average_score": 80.0,
                "job_matches": 2,
            },
        )
        self.assertEqual(
            overview["month_to_date"]["previous"],
            {
                "resumes_processed": 1,
                "candidates_analyzed": 1,
                "average_score": 60.0,
                "job_matches": 1,
            },
        )
        today_activity = next(
            row for row in overview["activity"]
            if row["date"] == self.today.isoformat()
        )
        self.assertEqual(today_activity["parsed_resumes"], 2)
        self.assertEqual(today_activity["matched_candidates"], 2)
        self.assertEqual(len(overview["activity"]), 7)
        self.assertEqual(
            overview["candidates"][0]["name"],
            "Candidate Gamma",
        )
        self.assertEqual(overview["candidates"][0]["overall_score"], 70)

    def test_candidate_search_is_parameterized_and_returns_actual_matches(self):
        overview = database.get_dashboard_overview(candidate_search="beta")

        self.assertEqual(
            [candidate["name"] for candidate in overview["candidates"]],
            ["Candidate Beta"],
        )

    def test_empty_database_has_no_fabricated_scores_or_matches(self):
        empty_directory = tempfile.TemporaryDirectory()
        self.addCleanup(empty_directory.cleanup)
        database.DATABASE_PATH = Path(empty_directory.name) / "empty.db"
        database.initialize_database()

        overview = database.get_dashboard_overview()

        self.assertEqual(overview["totals"]["resumes_processed"], 0)
        self.assertEqual(overview["totals"]["candidates_analyzed"], 0)
        self.assertIsNone(overview["totals"]["average_score"])
        self.assertEqual(overview["totals"]["job_matches"], 0)

    @staticmethod
    def _evaluation(candidate_id, score, job_title, evaluation_date):
        return {
            "candidate_id": candidate_id,
            "job_title": job_title,
            "job_description": f"Evaluate candidates for {job_title}.",
            "required_skills": ["Python"],
            "experience_keywords": ["engineering"],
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
                "category_details": {},
                "matching_skills": ["Python"],
                "missing_skills": [],
                "strengths": [],
                "suggestions": [],
            },
            "evaluated_at": evaluation_date.strftime("%Y-%m-%d 10:00:00"),
        }


class DashboardUploadTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.original_database_path = database.DATABASE_PATH
        database.DATABASE_PATH = Path(self.temporary_directory.name) / "resumes.db"
        database.initialize_database()

    def tearDown(self):
        database.DATABASE_PATH = self.original_database_path
        self.temporary_directory.cleanup()

    def test_dashboard_parses_txt_and_blocks_a_duplicate_upload(self):
        app_path = Path(__file__).resolve().parents[1] / "app.py"
        app = AppTest.from_file(str(app_path), default_timeout=45).run()
        self.assertFalse(app.exception, app.exception)

        resume_text = (
            "Morgan Lee\n"
            "morgan@example.test\n"
            "SKILLS\nPython\nSQL\n"
            "EDUCATION\nBachelor of Science\n"
            "WORK EXPERIENCE\nSoftware developer\n"
        ).encode("utf-8")
        app.file_uploader(key="dashboard_resume_file").upload(
            "morgan-lee.txt",
            resume_text,
        ).run()
        app.button(key="dashboard_parse_resume").click().run()

        self.assertFalse(app.exception, app.exception)
        candidates = database.get_candidates()
        self.assertEqual(len(candidates), 1)
        self.assertEqual(candidates[0]["Name"], "Morgan Lee")
        self.assertEqual(candidates[0]["Email"], "morgan@example.test")
        self.assertEqual(candidates[0]["Skills"], ["Python", "SQL"])
        self.assertEqual(app.metric[0].value, "1")
        self.assertEqual(app.metric[1].value, "0")

        app.file_uploader(key="dashboard_resume_file").upload(
            "morgan-lee.txt",
            resume_text,
        ).run()
        self.assertFalse(app.exception, app.exception)
        self.assertTrue(app.warning)
        app.button(key="dashboard_cancel_duplicate").click().run()
        self.assertFalse(app.exception, app.exception)
        self.assertEqual(len(database.get_candidates()), 1)

        app.button(key="nav_resume_parser").click().run()
        self.assertFalse(app.exception, app.exception)

        pdf_document = fitz.open()
        pdf_page = pdf_document.new_page()
        pdf_page.insert_text(
            (72, 72),
            "Jordan Park\njordan@example.test\nSKILLS\nJava\nWORK EXPERIENCE\nDeveloper",
        )
        pdf_data = pdf_document.tobytes()
        pdf_document.close()
        app.file_uploader(key="resume_file").upload(
            "jordan-park.pdf",
            pdf_data,
        ).run()
        app.button(key="parse_resume").click().run()
        self.assertFalse(app.exception, app.exception)
        self.assertEqual(len(database.get_candidates()), 2)

        word_document = docx.Document()
        word_document.add_paragraph(
            "Taylor Chen\ntaylor@example.test\nSKILLS\nReact\n"
            "WORK EXPERIENCE\nFrontend developer"
        )
        word_buffer = BytesIO()
        word_document.save(word_buffer)
        app.file_uploader(key="resume_file").upload(
            "taylor-chen.docx",
            word_buffer.getvalue(),
        ).run()
        app.button(key="parse_resume").click().run()
        self.assertFalse(app.exception, app.exception)
        self.assertEqual(len(database.get_candidates()), 3)


if __name__ == "__main__":
    unittest.main()
