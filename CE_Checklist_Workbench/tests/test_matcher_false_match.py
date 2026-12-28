"""Regression tests for risk_matcher false-match / false-coverage bugs (diagnosed 2026-12-24)."""

from __future__ import annotations

import unittest

from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo
from CE_Checklist_Workbench.core.risk_matcher import (
    _detect_part_categories,
    _evaluate_test_coverage,
    _join_test_plan,
    _match_part_to_item,
    _test_concepts,
    analyze_project,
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

    def test_silver_paint_is_not_silver_plating_on_magnet(self) -> None:
        self.assertFalse(self._match("1-12", part_name="Magnet", material_spec="NdFeB", finish_process="Silver paint"))
        self.assertTrue(self._match("1-12", part_name="Magnet", material_spec="NdFeB", finish_process="Ni-Cu-Ag plating"))
        self.assertTrue(self._match("1-12", part_name="Magnet", material_spec="NdFeB", finish_process="鍍銀"))


class TestConnectorAndCableFalseMatches(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        repo = ChecklistRepo()
        repo.load()
        cls.items = {i["sn"]: i for i in repo.items}

    def _run(self, sn: str, **kw):
        part = dict(part_name="", part_type="", material_spec="", finish_process="", color="", sheet="S", row=1)
        part.update(kw)
        cats = _detect_part_categories(part)
        return _match_part_to_item(part, cats, self.items[sn])

    def test_fe_substring_in_material_does_not_trigger_5_9(self) -> None:
        for mat in ("TPE safe", "PC flame-free", "PBT buffer"):
            with self.subTest(material=mat):
                ok, _score, _dims, _r = self._run("5-9", part_name="USB Connector", part_type="Connector", material_spec=mat)
                self.assertFalse(ok)
        ok, _s, _d, _r = self._run("5-9", part_name="USB Connector", part_type="Connector", material_spec="Fe/Steel")
        self.assertTrue(ok)
        ok, _s, _d, _r = self._run("5-9", part_name="USB Connector", part_type="Connector", material_spec="鐵殼")
        self.assertTrue(ok)

    def test_silver_color_or_name_does_not_score_3_silver_plating_on_5_7(self) -> None:
        ok, score, _dims, _r = self._run(
            "5-7", part_name="Silver USB Connector", part_type="Connector", material_spec="Brass", color="Silver",
        )
        self.assertTrue(ok)
        self.assertEqual(score, 1, "silver color/name must not trigger silver-plating ECM score 3")
        ok2, score2, _dims2, _r2 = self._run(
            "5-7", part_name="USB Connector", part_type="Connector", material_spec="Brass", finish_process="Ag 1um plating",
        )
        self.assertTrue(ok2)
        self.assertEqual(score2, 3)

    def test_dongle_sponge_and_usb_fpc_do_not_match_connector_rules(self) -> None:
        ok_57, *_ = self._run("5-7", part_name="Dongle Sponge", part_type="Other", material_spec="T2.0mm EVA+3M55261")
        ok_59, *_ = self._run("5-9", part_name="Dongle Sponge", part_type="Other", material_spec="T2.0mm EVA+3M55261")
        ok_fpc, *_ = self._run("5-7", part_name="FPC,HAWKEYE,AMED,USB", part_type="Other", material_spec="")
        self.assertFalse(ok_57)
        self.assertFalse(ok_59)
        self.assertFalse(ok_fpc)
        ok_dongle, *_ = self._run("5-9", part_name="USB Dongle", part_type="Connector", material_spec="AL6063")
        self.assertTrue(ok_dongle)


class TestCalibrationRules(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        repo = ChecklistRepo()
        repo.load()
        cls.items = repo.items
        cls.by_sn = {i["sn"]: i for i in repo.items}

    def test_cosmetic_part_alone_does_not_escalate_medium_to_high(self) -> None:
        bom = {
            "file_name": "synth_cos.xlsx",
            "parts": [
                {
                    "sheet": "BOM", "row": 2, "part_number": "P1", "normalized_pns": ["P1"],
                    "drawing_no": "D1", "part_name": "Top Cover", "part_type": "Plastic",
                    "material_spec": "ABS", "finish_process": "", "color": "Black",
                    "cosmetic_part": "Y", "new_part": "N",
                }
            ],
        }
        res = analyze_project(self.items, bom_data=bom)
        r_2_1 = next(r for r in res["risks"] if r["sn"] == "2-1")
        self.assertEqual(r_2_1["default_severity"], "Medium")
        self.assertEqual(r_2_1["risk_level"], "Medium")
        # new_part=Y must still escalate
        bom["parts"][0]["new_part"] = "Y"
        res_new = analyze_project(self.items, bom_data=bom)
        r_2_1_new = next(r for r in res_new["risks"] if r["sn"] == "2-1")
        self.assertEqual(r_2_1_new["risk_level"], "High")

    def test_unlisted_part_not_masked_by_project_list_when_per_part_matrix_exists(self) -> None:
        bom = [dict(part_name="Zeta Bracket", normalized_pns=["ZZZ"], drawing_no="")]
        tp = dict(
            kind="test_plan",
            parts=[dict(normalized_pns=["AAA"], part_name="Other", drawing_no="", planned_tests=["鹽霧測試"])],
            project_planned_tests=["鹽霧測試", "氫脆測試"],
            has_per_part_marks=True,
        )
        mode, _note, matched, unlisted, _proj, mapping = _join_test_plan(bom, tp)
        self.assertEqual(mode, "per_part")
        self.assertEqual((matched, unlisted), (0, 1))
        self.assertEqual(mapping[0], ("未列於 Test Plan", []))

        # Project-level-only plan (no per-part marks) must still use project_fallback
        tp_proj_only = dict(tp, has_per_part_marks=False)
        mode2, _n2, m2, u2, _p2, map2 = _join_test_plan(bom, tp_proj_only)
        self.assertEqual(mode2, "project_fallback")
        self.assertEqual((m2, u2), (1, 0))
        self.assertEqual(map2[0][0], "project_fallback")

    def test_anodized_gold_color_is_not_real_gold_plating_1_28(self) -> None:
        for color, fin in (("Gold", "Anodize"), ("Rose Gold", "Anodize"), ("Black", "Gold paint")):
            part = dict(part_name="Deco Ring", part_type="Metal", material_spec="AL6063",
                        finish_process=fin, color=color, sheet="S", row=1)
            ok, *_ = _match_part_to_item(part, _detect_part_categories(part), self.by_sn["1-28"])
            with self.subTest(color=color, finish=fin):
                self.assertFalse(ok)
        for fin in ("Anodize + Gold plating", "鍍真金"):
            part = dict(part_name="Deco Ring", part_type="Metal", material_spec="AL6063",
                        finish_process=fin, color="Gold", sheet="S", row=1)
            ok, *_ = _match_part_to_item(part, _detect_part_categories(part), self.by_sn["1-28"])
            with self.subTest(finish=fin):
                self.assertTrue(ok)

    def test_build_ssot_refuses_overwrite_without_force(self) -> None:
        import tempfile
        from pathlib import Path
        from CE_Checklist_Workbench.scripts.build_ssot_checklist import build_ssot

        with tempfile.TemporaryDirectory() as td:
            target = Path(td) / "existing.xlsx"
            target.write_bytes(b"keep-me")
            with self.assertRaises(FileExistsError):
                build_ssot(out_xlsx=target, out_json=Path(td) / "out.json", force=False)
            self.assertEqual(target.read_bytes(), b"keep-me")


if __name__ == "__main__":
    unittest.main()
