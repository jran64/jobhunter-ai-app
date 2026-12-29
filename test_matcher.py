from __future__ import annotations

import unittest
from chunker import build_index_cards
from matcher import match_requirements_to_resume


class TestGroundedMatcher(unittest.TestCase):
    def test_matched_and_missing_requirements(self) -> None:
        resume_doc = {
            "name": "Pechi R.",
            "summary": "Operations & analytics specialist.",
            "skills": ["SQL", "Power BI", "Audit"],
            "experience": [
                {
                    "id": "exp_1",
                    "title": "Senior Operations Analyst",
                    "company": "Acme Corp",
                    "dates": "2023-2026",
                    "summary": "Led KPI reporting and audit workflows.",
                    "bullets": [
                        {
                            "id": "exp_1_b1",
                            "text": "Built SQL queries and Power BI dashboards for KPI tracking.",
                        },
                        {
                            "id": "exp_1_b2",
                            "text": "Executed internal quality assurance and root cause audits.",
                        },
                    ],
                }
            ],
        }
        jd_doc = {
            "title": "Operations & BI Manager",
            "company": "Globex",
            "required": [
                {"id": "req_1", "text": "3+ years SQL and Power BI dashboard experience."},
                {"id": "req_2", "text": "Kubernetes cluster administration and Terraform."},
            ],
            "preferred": [
                {"id": "pref_1", "text": "Experience with quality assurance and root cause audits."},
            ],
        }

        cards = build_index_cards(resume_doc=resume_doc, jd_doc=jd_doc)
        report = match_requirements_to_resume(cards)

        by_id = {r["req_id"]: r for r in report["requirements"]}
        self.assertEqual(by_id["req_1"]["status"], "matched")
        self.assertTrue(any(ev["card_id"] == "exp_1_b1" for ev in by_id["req_1"]["evidence"]))

        self.assertEqual(by_id["req_2"]["status"], "missing")
        self.assertTrue(any(m["req_id"] == "req_2" for m in report["missing_required"]))

        self.assertEqual(by_id["pref_1"]["status"], "matched")
        self.assertGreater(report["overall_grounded_score"], 0.0)


if __name__ == "__main__":
    unittest.main()
