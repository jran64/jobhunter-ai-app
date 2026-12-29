from __future__ import annotations

import json
import unittest
from pathlib import Path

from chunker import build_index_cards
from matcher import match_requirements_to_resume


class TestGoldenFixtures(unittest.TestCase):
    def test_golden_resume_jd_fixtures(self) -> None:
        fixture_path = Path(__file__).with_name("golden_fixtures.json")
        data = json.loads(fixture_path.read_text(encoding="utf-8"))

        for fx in data["fixtures"]:
            with self.subTest(fixture=fx["id"]):
                cards = build_index_cards(
                    resume_doc=fx["resume_doc"],
                    jd_doc=fx["jd_doc"],
                )
                report = match_requirements_to_resume(cards)
                by_id = {r["req_id"]: r for r in report["requirements"]}

                for req_id, expected_status in fx["expected"].items():
                    self.assertIn(req_id, by_id, f"Missing {req_id} in report")
                    self.assertEqual(
                        by_id[req_id]["status"],
                        expected_status,
                        f"{fx['id']}::{req_id} got {by_id[req_id]['status']}, expected {expected_status}",
                    )
                    if expected_status == "matched":
                        self.assertTrue(
                            len(by_id[req_id]["evidence"]) > 0,
                            f"{fx['id']}::{req_id} should include evidence card IDs",
                        )


if __name__ == "__main__":
    unittest.main()
