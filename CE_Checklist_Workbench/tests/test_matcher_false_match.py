"""Regression tests for risk_matcher false-match / false-coverage bugs (diagnosed 2026-12-24)."""

from __future__ import annotations

import unittest

from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo
from CE_Checklist_Workbench.core.risk_matcher import (
    _detect_part_categories,
    _evaluate_test_coverage,
    _match_part_to_item,
    _test_concepts,
)


class TestTestConceptKeywords(unittest.TestCase):
    def test_short_ascii_keywords_do_not_match_inside_words(self) -> None:
        # 'mit' (MIT folding test) must not fire on limit / permit / submit
        for text in ("Limit sample check", "Permit to run", "Submit report", "Classification review"):
            with self.subTest(text=text):
                self.assertEqual(_test_concepts(text), set())

    def test_short_ascii_keywords_still_match_as_words(self) -> None:
        self.assertIn("bending", _test_concepts("MIT 耐折測試"))
        self.assertIn("bending", _test_concepts("MIT test"))
        self.assertIn("salt_spray", _test_concepts("CASS 48hr"))
        self.assertIn("mek_rub", _test_concepts("MEK rub 50 cycles"))

    def test_wrong_concept_does_not_hide_a_real_gap(self) -> None:
        # A plan containing only "Limit sample" must NOT be counted as covering a bending requirement
        covered, missing = _evaluate_test_coverage("1. 彎折測試 (MIT 10000 cycles)", ["Limit sample"])
        self.assertEqual(covered, [])
        self.assertEqual(len(missing), 1)

    def test_generic_word_planned_test_does_not_swallow_every_requirement(self) -> None:
        covered, missing = _evaluate_test_coverage("1. 鹽霧測試 (NSS 48hr)\n2. 氫脆測試", ["測試"])
        self.assertEqual(covered, [])
        self.assertEqual(len(missing), 2)


class TestPlatingDetectionNeedsWordBoundaries(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        repo = ChecklistRepo()
        repo.load()
        cls.items = {i["sn"]: i for i in repo.items}

    def _match(self, sn: str, **kw):
        part = dict(
            part_name="Contact Pin", part_type="Metal", material_spec="Brass C3604",
            finish_process="", color="", sheet="S", row=1,
        )
        part.update(kw)
        cats = _detect_part_categories(part)
        return _match_part_to_item(part, cats, self.items[sn])[0]

    def test_word_finish_is_not_nickel_plating(self) -> None:
        # 'Natural finish' contains 'ni' but is not plated -> pin plating checks (1-8) must not fire
        for fin in ("Natural finish", "Brushed finish"):
            with self.subTest(finish=fin):
                self.assertFalse(self._match("1-8", finish_process=fin))

    def test_real_plating_still_matches(self) -> None:
        for fin in ("鍍金", "Ni plating", "電鍍鎳", "Au 0.8um", "gold plated"):
            with self.subTest(finish=fin):
                self.assertTrue(self._match("1-8", finish_process=fin))

    def test_spring_plated_score_not_inflated_by_finish_word(self) -> None:
        part = dict(part_name="Spring", part_type="Metal", material_spec="SUS304",
                    finish_process="Natural finish", color="", sheet="S", row=1)
        cats = _detect_part_categories(part)
        ok, score, _dims, _r = _match_part_to_item(part, cats, self.items["1-17"])
        self.assertTrue(ok)
        self.assertEqual(score, 1, "non-plated spring must only get the weak (score 1) match")


if __name__ == "__main__":
    unittest.main()
