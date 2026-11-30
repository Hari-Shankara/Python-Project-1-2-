import unittest

from resume_scoring import (
    calculate_overall_score,
    derive_role_keywords,
    evaluate_candidate,
    extract_education_keywords,
    find_disallowed_scoring_terms,
    score_text_criteria,
)


class ResumeScoringTests(unittest.TestCase):
    def test_keyword_coverage_uses_phrase_boundaries(self):
        result = score_text_criteria(
            "Built Python services and used SQL Server for reporting.",
            ["Python", "SQL", "Java"],
        )

        self.assertEqual(result["score"], 66.7)
        self.assertEqual(result["matching"], ["Python", "SQL"])
        self.assertEqual(result["missing"], ["Java"])

    def test_overall_score_uses_only_assessable_category_weights(self):
        score, assessable_weight = calculate_overall_score(
            {
                "technical_skills": 100,
                "relevant_experience": 50,
                "education_relevance": None,
                "projects_certifications": 0,
            }
        )

        self.assertEqual(score, 73.5)
        self.assertEqual(assessable_weight, 85)

    def test_missing_evidence_is_not_scored_as_a_negative_match(self):
        result = score_text_criteria("", ["project delivery"])

        self.assertIsNone(result["score"])
        self.assertEqual(result["missing"], ["project delivery"])
        self.assertIn("No matching resume section", result["reason"])

    def test_multiple_candidates_receive_transparent_weighted_scores(self):
        required_skills = ["Python", "SQL"]
        candidate_one = {
            "Skills": ["Python", "SQL"],
            "Experience": "Data analysis",
            "Education": "Bachelor's degree in Computer Science",
            "Projects": "Python dashboard",
            "Certifications": "",
        }
        candidate_two = {
            "Skills": ["Python"],
            "Experience": "Data analysis and leadership",
            "Education": "",
            "Projects": "",
            "Certifications": "",
        }

        first = evaluate_candidate(
            candidate_one,
            required_skills,
            ["Python", "SQL"],
            [],
            ["data analysis", "leadership"],
            ["bachelor's", "computer science"],
            required_skills,
        )
        second = evaluate_candidate(
            candidate_two,
            required_skills,
            ["Python"],
            ["SQL"],
            ["data analysis", "leadership"],
            ["bachelor's", "computer science"],
            required_skills,
        )

        self.assertEqual(first["overall_score"], 82.5)
        self.assertEqual(first["assessable_weight"], 100)
        self.assertEqual(second["overall_score"], 66.7)
        self.assertEqual(second["assessable_weight"], 75)
        self.assertIsNone(second["category_scores"]["education_relevance"])
        self.assertEqual(second["missing_skills"], ["SQL"])

    def test_education_terms_are_inferred_only_from_education_clauses(self):
        self.assertEqual(
            extract_education_keywords(
                "A bachelor's degree in Computer Science is required."
            ),
            ["computer science", "bachelor"],
        )
        self.assertEqual(
            extract_education_keywords("Build software for computer science teams."),
            [],
        )

    def test_degree_abbreviations_match_equivalent_resume_text(self):
        result = evaluate_candidate(
            {
                "Skills": ["Python"],
                "Experience": "",
                "Education": "B.S. Computer Science",
                "Projects": "",
                "Certifications": "",
            },
            ["Python"],
            ["Python"],
            [],
            [],
            ["Bachelor's degree", "Computer Science"],
            ["Python"],
        )

        self.assertEqual(result["education"]["score"], 100)

    def test_scoring_terms_exclude_protected_and_proxy_attributes(self):
        self.assertEqual(
            find_disallowed_scoring_terms(
                [["female", "Python"], ["data analysis"]],
                education_keywords=["graduation year"],
            ),
            ["female", "graduation year"],
        )
        self.assertEqual(
            derive_role_keywords("Young Data Analyst"),
            ["Data", "Analyst"],
        )
        self.assertEqual(
            find_disallowed_scoring_terms([["school administration"]]),
            [],
        )
        self.assertEqual(
            find_disallowed_scoring_terms([], education_keywords=["university"]),
            ["university"],
        )


if __name__ == "__main__":
    unittest.main()
