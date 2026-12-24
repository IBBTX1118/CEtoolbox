"""Stage 2 Gate 2 black-box acceptance & end-to-end tests (SPEC.md §§2, 4.1, 5, 6, 7)."""

from __future__ import annotations

import csv
import datetime as dt
import hashlib
import http.client
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import unittest
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any
from unittest import mock

import openpyxl

WORKBENCH_DIR = Path(__file__).resolve().parents[1]
REPO_ROOT = WORKBENCH_DIR.parent
WORKBOOKS_DIR = REPO_ROOT / "Partvera" / "workbooks"
CHECKLIST_DIR = WORKBENCH_DIR / "Checklist"
ORIGINAL_XLSM = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S.xlsm"
REPAIRED_XLSX = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S_Repaired.xlsx"
CHECKLIST_JSON = WORKBENCH_DIR / "data" / "checklist.json"
ASSETS_DIR = WORKBENCH_DIR / "assets"
APP_PY = WORKBENCH_DIR / "app.py"
PYTHON_EXE = REPO_ROOT / "Partvera" / "clean_env" / "Scripts" / "python.exe"

if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

# Immutable baseline manifest from SPEC.md §2.1 & §2.2
ORIGINAL_XLSM_MANIFEST = (
    386500,
    "2026-03-19 13:52:59.0443704",
    "6531AC22BFB95CFDDE9D44BE9AECF67CC18A1C5184D07AD08459CF67E5B4551B",
)

WORKBOOKS_MANIFEST = {
    "999 part level Rel. test plan 20261209.xlsx": (
        656508,
        "2026-12-09 13:39:49.8791200",
        "658DFFAE6A759399C9D9985FB86EDFE49D70E2B8F231643D34EBF02F1269B478",
    ),
    "BAZA2_ME BOM_FOR_MECH_MP_20261123.xlsx": (
        2871021,
        "2026-12-02 16:22:00.5536915",
        "6379BCF1342B89E0E667C0F1F890456F58C82516F5F1F0CABE7A5A20A911FA36",
    ),
    "BHC566(DVT2)_ME BOM_（黑色_白色_蓝色_玫红）A13_20261014.xlsx": (
        6954661,
        "2026-11-05 15:15:47.4426004",
        "4682F6A3A5943A62FFF71F3E78C8BBF025474C1E03F7F9AC7D76D9BC93268E46",
    ),
    "Bose Hawkeye ME BOM_20261118_V02.3.xlsx": (
        25001228,
        "2026-12-08 15:41:57.9465286",
        "B3685BD888CDE086DE000BCF186C7C3DE7C2E4E4E1AD297A0244A55FA76166C8",
    ),
    "EMC727 part level Rel. test plan 20260706.xlsx": (
        1532586,
        "2026-11-04 15:38:32.0646617",
        "8F99799F075F1A50D50E76AF9827A5A0C783B7AECDA801714A9D6ACE6D067400",
    ),
    "EMC727 關鍵零件清單 20260618.xlsx": (
        1164544,
        "2026-11-04 15:37:58.4005197",
        "759F821F3D05488F9B4F4334BCA9D848FE6A83C5FD3D5AA46CEBB24B1E1815B6",
    ),
    "EMC727_Sabrina_Base_on_Bose_ID_ME_BOM_20260812_VER.xlsx": (
        3440504,
        "2026-11-04 15:31:26.7974574",
        "4DAD8BFB76EBB83FA804C2FE2118C6A5F2BA3C1FEC9B6BF65E136A1F900E79CB",
    ),
    "HDT683_T3_ME_BOM_V1_SWITCH_2_20260915.xlsx": (
        3340689,
        "2026-09-22 10:50:43.4762424",
        "DEABA256723662E17C764C86056545EB8DECFFE534FDEFF0396F2DEF47DFCE95",
    ),
}

ITEM_REQUIRED_KEYS = {
    "sn",
    "category_id",
    "category_name",
    "sheet_name",
    "no",
    "part_scenario",
    "material_detail",
    "process_finish",
    "check_point",
    "failure_risk",
    "suggested_tests",
    "industrial_standards",
    "design_criteria",
    "reference_models",
    "lesson_learn",
    "review_status",
    "is_pending_ce",
    "pending_reasons",
    "images",
    "default_checked",
}


def _file_last_write_str(path: Path) -> str:
    st = os.stat(path)
    sec = st.st_mtime_ns // 1_000_000_000
    frac_100ns = (st.st_mtime_ns % 1_000_000_000) // 100
    return f"{dt.datetime.fromtimestamp(sec).strftime('%Y-%m-%d %H:%M:%S')}.{frac_100ns:07d}"


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _http_request(
    base_url: str,
    method: str,
    path: str,
    json_body: dict[str, Any] | None = None,
    timeout: float = 30.0,
) -> tuple[int, dict[str, str], bytes]:
    url = f"{base_url}{path}"
    data = None
    headers: dict[str, str] = {}
    if json_body is not None:
        data = json.dumps(json_body, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, dict(resp.headers.items()), resp.read()
    except urllib.error.HTTPError as err:
        return err.code, dict(err.headers.items()), err.read()


class Test1ChecklistRepoAndSearch(unittest.TestCase):
    """Gate 2 §1 & §2: ChecklistRepo load/lock-fallback & search_items black-box checks."""

    @classmethod
    def setUpClass(cls) -> None:
        from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo

        cls.ChecklistRepo = ChecklistRepo
        cls._tmp_dir = tempfile.TemporaryDirectory(prefix="ce_stage2_repo_")
        cls._tmp_json = Path(cls._tmp_dir.name) / "checklist.json"
        cls.repo = ChecklistRepo(
            xlsx_path=REPAIRED_XLSX,
            json_path=cls._tmp_json,
            assets_dir=ASSETS_DIR,
        )
        cls.load_meta = cls.repo.load(force_reload=True)

    @classmethod
    def tearDownClass(cls) -> None:
        if hasattr(cls, "_tmp_dir"):
            cls._tmp_dir.cleanup()

    def test_load_directly_from_repaired_xlsx(self) -> None:
        self.assertEqual(self.repo.source, "xlsx")
        self.assertEqual(self.load_meta["source"], "xlsx")
        self.assertEqual(len(self.repo.items), 107)
        self.assertEqual(self.repo.pending_ce_count, 27)
        self.assertEqual(sum(1 for it in self.repo.items if it["is_pending_ce"]), 27)
        self.assertEqual(self.repo.warning.strip(), "")

        for item in self.repo.items:
            self.assertTrue(ITEM_REQUIRED_KEYS.issubset(item.keys()), f"Missing keys in {item.get('sn')}")

        item_1_2 = self.repo.get_item("1-2")
        item_1_11 = self.repo.get_item("1-11")
        self.assertIsNotNone(item_1_2)
        self.assertIsNotNone(item_1_11)
        self.assertIn("assets/img_1_2_pogo_deflection.png", item_1_2["images"])
        self.assertIn("assets/img_1_11_ni_release.png", item_1_11["images"])

        checked_y = {it["sn"] for it in self.repo.items if it["default_checked"]}
        self.assertEqual(checked_y, {"1-1", "1-5", "1-9"})

    def test_lock_fallback_to_json_with_warning(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_json = Path(tmpdir) / "checklist.json"
            shutil.copy2(self._tmp_json, tmp_json)

            # Case A: PermissionError (simulating Excel file lock on _Repaired.xlsx)
            locked_repo = self.ChecklistRepo(
                xlsx_path=REPAIRED_XLSX,
                json_path=tmp_json,
                assets_dir=ASSETS_DIR,
            )
            with mock.patch("openpyxl.load_workbook", side_effect=PermissionError("Locked by Excel")):
                meta = locked_repo.load(force_reload=True)
            self.assertEqual(locked_repo.source, "json_fallback")
            self.assertEqual(meta["source"], "json_fallback")
            self.assertTrue(locked_repo.warning.strip(), "Expected non-empty warning on lock fallback")
            self.assertTrue(meta["warning"].strip())
            self.assertEqual(len(locked_repo.items), 107)
            self.assertEqual(locked_repo.pending_ce_count, 27)

            # Case B: Missing/inaccessible _Repaired.xlsx path
            missing_xlsx = Path(tmpdir) / "locked_missing.xlsx"
            missing_repo = self.ChecklistRepo(
                xlsx_path=missing_xlsx,
                json_path=tmp_json,
                assets_dir=ASSETS_DIR,
            )
            missing_repo.load(force_reload=True)
            self.assertEqual(missing_repo.source, "json_fallback")
            self.assertTrue(missing_repo.warning.strip())
            self.assertEqual(len(missing_repo.items), 107)

    def test_search_items_table_driven_queries(self) -> None:
        cases = [
            # (label, kwargs, expected_sns_subset, require_nonempty_lesson_for_expected)
            ("material_brass", {"q": "黃銅"}, {"1-3", "1-4", "1-6", "1-7", "5-8"}, True),
            ("material_pvc", {"q": "PVC"}, {"2-18", "3-3", "5-6"}, True),
            ("material_tpu", {"q": "TPU"}, {"2-5", "2-28", "5-2", "5-4"}, True),
            ("process_iml", {"q": "IML"}, {"2-12", "2-13", "2-14", "2-15", "2-16"}, True),
            ("process_anodize", {"q": "陽極"}, {"1-25", "1-26", "1-27", "1-28", "5-7"}, True),
            ("process_plating", {"q": "電鍍"}, {"1-1", "1-2", "1-11", "5-9"}, True),
            ("part_pogo_pin", {"q": "Pogo Pin"}, {"1-1", "1-2", "1-5", "1-20"}, True),
            ("part_oring", {"q": "O-ring"}, {"2-29", "2-30", "2-31", "2-32"}, False),
            ("part_cable", {"q": "Cable"}, {"5-1", "5-2", "5-3", "5-4"}, True),
            ("std_en1811", {"q": "EN 1811"}, {"1-11"}, True),
            ("std_eia364", {"q": "EIA-364-13"}, {"1-1", "1-2", "1-20", "5-8"}, True),
            ("std_ipc2223", {"q": "IPC-2223"}, {"6-10", "6-11"}, True),
            ("ref_bhc133", {"q": "BHC133"}, {"1-1", "1-3", "1-6", "1-13", "2-8"}, True),
            ("ref_hdt624", {"q": "HDT624"}, {"2-1", "2-28"}, True),
            ("ref_msp201", {"q": "MSP201"}, {"1-2"}, True),
            ("lesson_fretting", {"q": "微動磨損"}, {"1-4", "1-5", "1-8"}, True),
            ("lesson_phenol", {"q": "酚黃變"}, {"3-5"}, True),
            ("lesson_joule", {"q": "焦耳熱效應"}, {"2-29", "2-30"}, True),
            ("multi_keyword_and", {"q": "Pogo Pin 黃銅"}, {"1-3", "1-4"}, True),
            ("case_insensitive_nfkc", {"q": "ｅｎ 1811"}, {"1-11"}, True),
            ("filter_material", {"material": "黃銅"}, {"1-3", "1-4", "1-6", "1-7"}, True),
            ("filter_process", {"process": "IML"}, {"2-12", "2-13", "2-14", "2-15", "2-16"}, True),
            ("filter_part_scenario", {"part_scenario": "Pogo Pin"}, {"1-1", "1-2", "1-5"}, True),
            ("filter_standard", {"standard": "en 1811"}, {"1-11"}, True),
            ("filter_ref_model", {"ref_model": "msp201"}, {"1-2"}, True),
        ]
        for label, kwargs, expected_sns, require_lesson in cases:
            with self.subTest(case=label):
                results = self.repo.search_items(**kwargs)
                got_sns = {it["sn"] for it in results}
                self.assertTrue(
                    expected_sns.issubset(got_sns),
                    f"{label}: expected {expected_sns} in {sorted(got_sns)}",
                )
                if require_lesson:
                    by_sn = {it["sn"]: it for it in results}
                    for sn in expected_sns:
                        self.assertTrue(
                            str(by_sn[sn].get("lesson_learn", "")).strip(),
                            f"{label}: expected non-empty lesson_learn for {sn}",
                        )

        # Multi-keyword AND must exclude Pogo Pin items without 黃銅 (e.g. 1-1)
        and_sns = {it["sn"] for it in self.repo.search_items(q="Pogo Pin 黃銅")}
        self.assertNotIn("1-1", and_sns)

    def test_pending_only_filter_returns_27(self) -> None:
        pending = self.repo.search_items(pending_only=True)
        self.assertEqual(len(pending), 27)
        self.assertTrue(all(it["is_pending_ce"] for it in pending))
        facets = self.repo.get_facets()
        self.assertIn("金屬", facets["categories"])
        self.assertIn("塑膠橡膠", facets["categories"])


class Test2EndToEndWorkbooksAndMatching(unittest.TestCase):
    """Gate 2 §3: Real read-only workbook parsing, matching, join & error handling."""

    @classmethod
    def setUpClass(cls) -> None:
        from CE_Checklist_Workbench.core.bom_parser import UnsupportedWorkbookError, parse_workbook
        from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo, DEFAULT_SSOT_XLSX
        from CE_Checklist_Workbench.core.risk_matcher import analyze_project

        cls.UnsupportedWorkbookError = UnsupportedWorkbookError
        cls.parse_workbook = staticmethod(parse_workbook)
        cls.analyze_project = staticmethod(analyze_project)

        cls._tmp_dir = tempfile.TemporaryDirectory()
        repo = ChecklistRepo(DEFAULT_SSOT_XLSX, Path(cls._tmp_dir.name) / "checklist.json", ASSETS_DIR)
        repo.load()
        cls.items = repo.items

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmp_dir.cleanup()

    def test_bhc566_iml_ncvm_lds_risks(self) -> None:
        bom_path = WORKBOOKS_DIR / "BHC566(DVT2)_ME BOM_（黑色_白色_蓝色_玫红）A13_20261014.xlsx"
        parsed = self.parse_workbook(bom_path)
        self.assertEqual(parsed["kind"], "bom")
        self.assertGreater(len(parsed["parts"]), 0)

        text_blob = " ".join(
            f"{p.get('part_name', '')} {p.get('material_spec', '')} {p.get('finish_process', '')}"
            for p in parsed["parts"]
        ).upper()
        for kw in ("IML", "NCVM", "LDS"):
            self.assertIn(kw, text_blob, f"Expected {kw} detected in BHC566 parsed parts")

        result = self.analyze_project(self.items, bom_path=bom_path)
        summary = result["project_summary"]
        risks = result["risks"]
        self.assertEqual(summary["coverage_mode"], "no_test_plan")
        self.assertGreater(summary["high_risk_count"], 0)
        self.assertGreater(len(risks), 0)

        high_sns = {r["sn"] for r in risks if r["risk_level"] == "High"}
        matched_sns = {r["sn"] for r in risks}
        self.assertGreater(len(high_sns), 0)
        # Should hit IML (2-12..2-16; Medium in SSOT without Test Plan) and NCVM/LDS coating risks
        self.assertTrue(
            matched_sns & {"2-12", "2-13", "2-14", "2-15", "2-16"},
            f"Expected IML SNs in BHC566 matched risks, got {sorted(matched_sns)}",
        )
        matched_blob = " ".join(
            f"{r.get('process_finish', '')} {r.get('check_point', '')} "
            + " ".join(
                f"{mp.get('finish_process', '')} {mp.get('material_spec', '')} {mp.get('part_name', '')}"
                for mp in r.get("matched_parts", [])
            )
            for r in risks
        ).upper()
        self.assertIn("IML", matched_blob)
        self.assertIn("NCVM", matched_blob)
        self.assertIn("LDS", matched_blob)

    def test_bose_hawkeye_25mb_performance_vertical_merges_and_risks(self) -> None:
        bom_path = WORKBOOKS_DIR / "Bose Hawkeye ME BOM_20261118_V02.3.xlsx"
        t0 = time.perf_counter()
        parsed = self.parse_workbook(bom_path)
        result = self.analyze_project(self.items, bom_data=parsed)
        elapsed = time.perf_counter() - t0

        self.assertLess(elapsed, 15.0, f"Bose Hawkeye parse+analyze took {elapsed:.2f}s (> 15s)")
        self.assertEqual(parsed["kind"], "bom")
        self.assertGreater(len(parsed["parts"]), 50)
        self.assertGreater(len(parsed["sheets_parsed"]), 1)

        # Verify vertical merge propagation: parts must retain populated part_name & material_spec/finish
        with_mat = [p for p in parsed["parts"] if p.get("material_spec")]
        self.assertGreater(len(with_mat), 20)

        risks = result["risks"]
        categories = {r["category_name"] for r in risks}
        self.assertGreater(result["project_summary"]["high_risk_count"], 0)
        self.assertTrue({"塑膠橡膠", "金屬"}.issubset(categories), f"Got categories: {categories}")

    def test_baza2_pa30gf_and_mesh_sheet(self) -> None:
        bom_path = WORKBOOKS_DIR / "BAZA2_ME BOM_FOR_MECH_MP_20261123.xlsx"
        parsed = self.parse_workbook(bom_path)
        self.assertEqual(parsed["kind"], "bom")
        self.assertIn("MESH", parsed["sheets_parsed"])

        mesh_parts = [p for p in parsed["parts"] if p["sheet"] == "MESH"]
        self.assertGreater(len(mesh_parts), 0)
        mesh_mats = " ".join(p.get("material_spec", "") for p in mesh_parts)
        self.assertIn("9448", mesh_mats, "Expected MESH 背膠材質 (e.g. 3M 9448) in material_spec")

        all_mats = " ".join(p.get("material_spec", "") for p in parsed["parts"]).upper()
        self.assertIn("PA6+30%GF", all_mats)

        result = self.analyze_project(self.items, bom_data=parsed)
        self.assertGreater(result["project_summary"]["high_risk_count"], 0)
        matched_cats = {r["category_name"] for r in result["risks"]}
        self.assertIn("塑膠橡膠", matched_cats)

    def test_hdt683_retains_same_as_pc_rows(self) -> None:
        bom_path = WORKBOOKS_DIR / "HDT683_T3_ME_BOM_V1_SWITCH_2_20260915.xlsx"
        parsed = self.parse_workbook(bom_path)
        same_as_rows = [
            p for p in parsed["parts"]
            if "same as" in str(p.get("part_number", "")).lower()
        ]
        self.assertGreater(len(same_as_rows), 0, "Expected 'Same as PC' rows to be retained")
        self.assertTrue(
            any(p.get("material_spec") or p.get("finish_process") for p in same_as_rows),
            "Retained 'Same as PC' rows should carry Material Spec. / Finish",
        )

        result = self.analyze_project(self.items, bom_data=parsed)
        matched_pns = " ".join(
            str(mp.get("part_number", ""))
            for r in result["risks"]
            for mp in r.get("matched_parts", [])
        ).lower()
        self.assertIn("same as", matched_pns)

    def test_emc727_dual_file_join_and_per_part_coverage(self) -> None:
        bom_path = WORKBOOKS_DIR / "EMC727_Sabrina_Base_on_Bose_ID_ME_BOM_20260812_VER.xlsx"
        tp_path = WORKBOOKS_DIR / "EMC727 part level Rel. test plan 20260706.xlsx"

        tp_parsed = self.parse_workbook(tp_path)
        self.assertEqual(tp_parsed["kind"], "test_plan")
        self.assertTrue(tp_parsed["has_per_part_marks"])
        # Trailing management columns must be excluded from test_columns
        test_cols_joined = " ".join(tp_parsed["test_columns"])
        self.assertNotIn("測試時間", test_cols_joined)
        self.assertNotIn("備註", test_cols_joined)
        self.assertGreater(len(tp_parsed["test_columns"]), 5)

        bom_parsed = self.parse_workbook(bom_path)
        # Verify multi-line PN 40RC72700101\n40RC72700106(修模後) normalizes to include 40RC72700106
        all_norm_pns = {pn for p in bom_parsed["parts"] for pn in p.get("normalized_pns", [])}
        self.assertIn("40RC72700106", all_norm_pns)

        result = self.analyze_project(self.items, bom_data=bom_parsed, test_plan_data=tp_parsed)
        summary = result["project_summary"]
        self.assertEqual(summary["coverage_mode"], "per_part")
        self.assertGreater(summary["join_matched_parts"], 0)
        self.assertGreater(summary["test_gap_count"], 0)

        # Verify 40RC72700106 matched against Test Plan (not unlisted)
        joined_40rc = [
            mp
            for r in result["risks"]
            for mp in r.get("matched_parts", [])
            if "40RC72700106" in str(mp.get("part_number", ""))
        ]
        self.assertGreater(len(joined_40rc), 0)
        self.assertTrue(
            any("未列於" not in str(mp.get("test_plan_status", "")) for mp in joined_40rc),
            f"Expected 40RC72700106 to join with Test Plan, statuses: {[m.get('test_plan_status') for m in joined_40rc]}",
        )

        # Both covered_tests and missing_tests should be populated across risks
        all_covered = [t for r in result["risks"] for t in r.get("covered_tests", [])]
        all_missing = [t for r in result["risks"] for t in r.get("missing_tests", [])]
        self.assertGreater(len(all_covered), 0)
        self.assertGreater(len(all_missing), 0)

    def test_999_test_plan_325_rows_fast_and_project_fallback(self) -> None:
        tp_path = WORKBOOKS_DIR / "999 part level Rel. test plan 20261209.xlsx"
        t0 = time.perf_counter()
        tp_parsed = self.parse_workbook(tp_path)
        result = self.analyze_project(self.items, test_plan_data=tp_parsed)
        elapsed = time.perf_counter() - t0

        self.assertLess(elapsed, 10.0, f"999 Test Plan parse+analyze took {elapsed:.2f}s (> 10s)")
        self.assertEqual(tp_parsed["kind"], "test_plan")
        self.assertFalse(tp_parsed["has_per_part_marks"])
        self.assertGreater(len(tp_parsed["project_planned_tests"]), 0)

        summary = result["project_summary"]
        self.assertEqual(summary["coverage_mode"], "project_fallback")
        self.assertIn("矩陣無單顆勾選，依測試項目列表比對", summary.get("coverage_note", ""))
        self.assertGreater(len(result["risks"]), 0)

    def test_unsupported_workbook_raises_cleanly(self) -> None:
        bad_path = WORKBOOKS_DIR / "EMC727 關鍵零件清單 20260618.xlsx"
        with self.assertRaises(self.UnsupportedWorkbookError) as ctx:
            self.parse_workbook(bad_path)
        self.assertTrue(str(ctx.exception).strip())

    def test_regression_bug1_999_oring_shoulderscrew_not_metal_screw(self) -> None:
        """BUG-1: O-RING,SHOULDERSCREW (4.48) (SILICON) must match O-ring (2-29..2-32), never Metal Screw (1-21..1-24)."""
        tp_path = WORKBOOKS_DIR / "999 part level Rel. test plan 20261209.xlsx"
        result = self.analyze_project(self.items, test_plan_path=tp_path)
        by_sn = {r["sn"]: r for r in result["risks"]}

        for screw_sn in ("1-21", "1-22", "1-23", "1-24"):
            if screw_sn not in by_sn:
                continue
            for mp in by_sn[screw_sn].get("matched_parts", []):
                self.assertNotIn("SHOULDERSCREW", str(mp.get("part_name", "")).upper())
                self.assertNotEqual(str(mp.get("part_number", "")).strip(), "42TX66110201")

        oring_matched = [
            mp
            for oring_sn in ("2-29", "2-30", "2-31", "2-32")
            if oring_sn in by_sn
            for mp in by_sn[oring_sn].get("matched_parts", [])
            if "SHOULDERSCREW" in str(mp.get("part_name", "")).upper()
            or str(mp.get("part_number", "")).strip() == "42TX66110201"
        ]
        self.assertGreater(
            len(oring_matched),
            0,
            "Expected O-RING,SHOULDERSCREW (4.48) to match (2) 塑膠橡膠 O-ring risks (2-29..2-32)",
        )

    def test_regression_bug2_hawkeye_plastic_head_cushion_not_leather(self) -> None:
        """BUG-2: Plastic Parts FRAME, HEAD CUSHION (40TX66101801) must not match (3) 皮革編織品 (3-1..3-5)."""
        bom_path = WORKBOOKS_DIR / "Bose Hawkeye ME BOM_20261118_V02.3.xlsx"
        result = self.analyze_project(self.items, bom_path=bom_path)
        by_sn = {r["sn"]: r for r in result["risks"]}

        for leather_sn in ("3-1", "3-2", "3-3", "3-4", "3-5"):
            if leather_sn not in by_sn:
                continue
            for mp in by_sn[leather_sn].get("matched_parts", []):
                self.assertNotIn(
                    "40TX66101801",
                    str(mp.get("part_number", "")),
                    f"Plastic part 40TX66101801 wrongly matched {leather_sn}",
                )
                self.assertNotIn(
                    "FRAME, HEAD CUSHION",
                    str(mp.get("part_name", "")).upper(),
                    f"Plastic part FRAME, HEAD CUSHION wrongly matched {leather_sn}",
                )

    def test_regression_bug3_emc727_uv_ink_matches_2_6_and_2_9_with_gaps(self) -> None:
        """BUG-3: Top Deco Cover R/L (UV 油墨) must match 2-6 & 2-9 with expected missing_tests."""
        bom_path = WORKBOOKS_DIR / "EMC727_Sabrina_Base_on_Bose_ID_ME_BOM_20260812_VER.xlsx"
        tp_path = WORKBOOKS_DIR / "EMC727 part level Rel. test plan 20260706.xlsx"
        result = self.analyze_project(self.items, bom_path=bom_path, test_plan_path=tp_path)
        by_sn = {r["sn"]: r for r in result["risks"]}

        target_pns = {f"40RC72700{i}{j:02d}" for i in (5, 6) for j in range(1, 6)}
        for sn in ("2-6", "2-9"):
            self.assertIn(sn, by_sn, f"Expected UV 油墨 part to match checklist {sn}")
            matched_pns = {
                pn
                for mp in by_sn[sn].get("matched_parts", [])
                for pn in (mp.get("normalized_pns") or [mp.get("part_number", "")])
            }
            self.assertTrue(
                matched_pns & target_pns,
                f"Expected Top Deco Cover (40RC72700501..40RC72700605) in {sn} matched_parts, got {sorted(matched_pns)}",
            )

        gaps_2_6 = " ".join(by_sn["2-6"].get("missing_tests", []))
        self.assertIn("水煮百格", gaps_2_6, f"Expected 水煮百格 in 2-6 missing_tests, got {by_sn['2-6'].get('missing_tests')}")

        gaps_2_9 = " ".join(by_sn["2-9"].get("missing_tests", []))
        self.assertIn("MEK", gaps_2_9, f"Expected MEK in 2-9 missing_tests, got {by_sn['2-9'].get('missing_tests')}")
        self.assertIn("鉛筆硬度", gaps_2_9, f"Expected 鉛筆硬度 in 2-9 missing_tests, got {by_sn['2-9'].get('missing_tests')}")


class Test3ReportExportAndWriteGuard(unittest.TestCase):
    """Gate 2 §4: Standalone HTML/XLSX/CSV export & strict R4 Partvera\\workbooks write guard."""

    @classmethod
    def setUpClass(cls) -> None:
        from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo, DEFAULT_SSOT_XLSX
        from CE_Checklist_Workbench.core.report_exporter import (
            export_csv,
            export_html,
            export_xlsx,
            validate_export_path,
        )
        from CE_Checklist_Workbench.core.risk_matcher import analyze_project

        cls.validate_export_path = staticmethod(validate_export_path)
        cls.export_html = staticmethod(export_html)
        cls.export_xlsx = staticmethod(export_xlsx)
        cls.export_csv = staticmethod(export_csv)

        cls._tmp_dir = tempfile.TemporaryDirectory()
        repo = ChecklistRepo(DEFAULT_SSOT_XLSX, Path(cls._tmp_dir.name) / "checklist.json", ASSETS_DIR)
        repo.load()
        # Bose Hawkeye hits both metal (1-2/1-11 or metal/plastic) & high risks; also ensure 1-2/1-11 embedded test
        cls.analysis = analyze_project(
            repo.items,
            bom_path=WORKBOOKS_DIR / "Bose Hawkeye ME BOM_20261118_V02.3.xlsx",
        )
        # Ensure we also have a fixture containing 1-2 or 1-11 to verify base64 PNG embedding
        cls.item_1_2 = repo.get_item("1-2")

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmp_dir.cleanup()

    def test_write_guard_rejects_partvera_workbooks(self) -> None:
        forbidden_targets = [
            WORKBOOKS_DIR / "forbidden_report.html",
            WORKBOOKS_DIR / "nested" / "forbidden.xlsx",
            WORKBOOKS_DIR / "999 part level Rel. test plan 20261209.xlsx",
        ]
        for target in forbidden_targets:
            with self.subTest(target=str(target)):
                with self.assertRaises((PermissionError, ValueError)):
                    self.validate_export_path(target)
                with self.assertRaises((PermissionError, ValueError)):
                    self.export_html(self.analysis, project_name="Test", out_path=target, assets_dir=ASSETS_DIR)
                with self.assertRaises((PermissionError, ValueError)):
                    self.export_xlsx(self.analysis, project_name="Test", out_path=target)
                with self.assertRaises((PermissionError, ValueError)):
                    self.export_csv(self.analysis, project_name="Test", out_path=target)

    def test_export_html_xlsx_csv_to_temp_dir(self) -> None:
        # Build a copy of analysis guaranteed to include SN 1-2 so base64 PNG embedding is tested
        analysis_with_img = {
            "project_summary": dict(self.analysis["project_summary"]),
            "risks": list(self.analysis["risks"]),
        }
        # Find real matched risk with embedded image (e.g. 1-11 in Hawkeye), or inject 1-2 if absent
        img_risk = next((r for r in analysis_with_img["risks"] if r["sn"] in ("1-2", "1-11") and r.get("images")), None)
        if img_risk is None:
            img_risk = {
                "sn": "1-2",
                "category_name": self.item_1_2["category_name"],
                "risk_level": "High",
                "part_scenario": self.item_1_2["part_scenario"],
                "material_detail": self.item_1_2["material_detail"],
                "process_finish": self.item_1_2["process_finish"],
                "check_point": self.item_1_2["check_point"],
                "failure_risk": self.item_1_2["failure_risk"],
                "lesson_learn": self.item_1_2["lesson_learn"],
                "suggested_tests": self.item_1_2["suggested_tests"],
                "industrial_standards": self.item_1_2["industrial_standards"],
                "design_criteria": self.item_1_2["design_criteria"],
                "reference_models": self.item_1_2["reference_models"],
                "review_status": self.item_1_2["review_status"],
                "is_pending_ce": False,
                "images": list(self.item_1_2["images"]),
                "matched_parts": [],
                "covered_tests": [],
                "missing_tests": ["偏擺量測"],
                "coverage_mode": "no_test_plan",
                "ce_action_note": "",
            }
            analysis_with_img["risks"].insert(0, img_risk)

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            html_out = tmp / "rd_report.html"
            xlsx_out = tmp / "rd_report.xlsx"
            csv_out = tmp / "rd_report.csv"

            self.export_html(analysis_with_img, project_name="Hawkeye_QA", out_path=html_out, assets_dir=ASSETS_DIR)
            self.export_xlsx(analysis_with_img, project_name="Hawkeye_QA", out_path=xlsx_out)
            self.export_csv(analysis_with_img, project_name="Hawkeye_QA", out_path=csv_out)

            html_text = html_out.read_text(encoding="utf-8")
            self.assertGreater(len(html_text), 1000)
            # Zero external <script src="http..."> or <link href="http...">
            self.assertIsNone(
                re.search(r"<(?:script|link)\b[^>]*\b(?:src|href)\s*=\s*['\"]https?://", html_text, re.I),
                "Standalone HTML must have zero external http/https script or link tags",
            )
            # Contains high-risk item & lesson_learn & embedded base64 PNG
            first_high = next(r for r in analysis_with_img["risks"] if r["risk_level"] == "High")
            self.assertIn(first_high["sn"], html_text)
            self.assertIn("data:image/png;base64,", html_text)
            self.assertIn(img_risk["sn"], html_text)
            self.assertIn(img_risk["check_point"], html_text)
            # Verify lesson_learn content is rendered in HTML
            first_lesson_line = next(
                (ln.strip() for ln in str(first_high.get("lesson_learn", "")).splitlines() if ln.strip()),
                "",
            )
            if first_lesson_line:
                self.assertIn(first_lesson_line[:20], html_text)

            # Valid 3-sheet XLSX
            wb = openpyxl.load_workbook(xlsx_out, read_only=True, data_only=True)
            try:
                self.assertEqual(wb.sheetnames, ["專案摘要", "高風險檢核清單", "受影響料件明細"])
                self.assertGreater(wb["高風險檢核清單"].max_row, 2)
            finally:
                wb.close()

            # Valid UTF-8-SIG CSV
            raw_csv = csv_out.read_bytes()
            self.assertTrue(raw_csv.startswith(b"\xef\xbb\xbf"), "CSV must be UTF-8-SIG encoded")
            with csv_out.open("r", encoding="utf-8-sig", newline="") as fh:
                rows = list(csv.reader(fh))
            self.assertGreater(len(rows), 2)


class Test4CliAndHttpApiSmoke(unittest.TestCase):
    """Gate 2 §5: app.py CLI batch mode & headless HTTP API smoke tests."""

    def test_cli_analyze_and_write_guard(self) -> None:
        bhc566 = WORKBOOKS_DIR / "BHC566(DVT2)_ME BOM_（黑色_白色_蓝色_玫红）A13_20261014.xlsx"
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            out_html = tmp / "bhc566.html"
            out_xlsx = tmp / "bhc566.xlsx"
            out_json = tmp / "bhc566.json"

            proc = subprocess.run(
                [
                    str(PYTHON_EXE),
                    str(APP_PY),
                    "--analyze",
                    str(bhc566),
                    "--out-html",
                    str(out_html),
                    "--out-xlsx",
                    str(out_xlsx),
                    "--out-json",
                    str(out_json),
                ],
                cwd=str(WORKBENCH_DIR),
                capture_output=True,
                text=True,
                encoding="utf-8",
                timeout=60,
            )
            self.assertEqual(proc.returncode, 0, f"CLI failed:\nSTDOUT:{proc.stdout}\nSTDERR:{proc.stderr}")
            self.assertTrue(out_html.is_file() and out_html.stat().st_size > 1000)
            self.assertTrue(out_xlsx.is_file() and out_xlsx.stat().st_size > 1000)
            self.assertTrue(out_json.is_file() and out_json.stat().st_size > 100)
            parsed_json = json.loads(out_json.read_text(encoding="utf-8"))
            self.assertIn("project_summary", parsed_json)
            self.assertIn("risks", parsed_json)

        # CLI must reject --out-html pointing into Partvera/workbooks/
        forbidden_html = WORKBOOKS_DIR / "cli_should_fail.html"
        bad_proc = subprocess.run(
            [
                str(PYTHON_EXE),
                str(APP_PY),
                "--analyze",
                str(bhc566),
                "--out-html",
                str(forbidden_html),
            ],
            cwd=str(WORKBENCH_DIR),
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=60,
        )
        self.assertNotEqual(bad_proc.returncode, 0)
        self.assertFalse(forbidden_html.exists())

    def test_headless_http_api_smoke(self) -> None:
        port = _find_free_port()
        base_url = f"http://127.0.0.1:{port}"
        proc = subprocess.Popen(
            [str(PYTHON_EXE), str(APP_PY), "--headless", "--port", str(port)],
            cwd=str(WORKBENCH_DIR),
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
        )
        try:
            # Wait for /api/health readiness
            deadline = time.monotonic() + 20.0
            ready = False
            while time.monotonic() < deadline:
                if proc.poll() is not None:
                    out, err = proc.communicate(timeout=5)
                    self.fail(f"Server exited prematurely ({proc.returncode}):\n{out}\n{err}")
                try:
                    status, _hdrs, body = _http_request(base_url, "GET", "/api/health", timeout=2.0)
                    if status == 200:
                        health = json.loads(body.decode("utf-8"))
                        ready = True
                        break
                except (OSError, http.client.HTTPException, urllib.error.URLError):
                    time.sleep(0.25)
            self.assertTrue(ready, "Headless HTTP server failed to become ready within 20s")

            # 1. GET /api/health
            self.assertEqual(health["status"], "ok")
            self.assertEqual(health["checklist_count"], 119)
            self.assertEqual(health["pending_ce_count"], 0)
            self.assertEqual(health["source"], "xlsx")

            # 2. GET /api/checklist?q=微動磨損
            q = urllib.parse.quote("微動磨損")
            status, _hdrs, body = _http_request(base_url, "GET", f"/api/checklist?q={q}")
            self.assertEqual(status, 200)
            cl_resp = json.loads(body.decode("utf-8"))
            sns = {it["sn"] for it in cl_resp["items"]}
            self.assertTrue({"1-4", "1-5", "1-8"}.issubset(sns))
            self.assertIn("facets", cl_resp)

            # 3. GET /assets/img_1_2_pogo_deflection.png
            status, _hdrs, png_bytes = _http_request(base_url, "GET", "/assets/img_1_2_pogo_deflection.png")
            self.assertEqual(status, 200)
            self.assertTrue(png_bytes.startswith(b"\x89PNG\r\n\x1a\n"))

            # 4. POST /api/analyze (valid BOM + unsupported workbook 400)
            bhc566 = WORKBOOKS_DIR / "BHC566(DVT2)_ME BOM_（黑色_白色_蓝色_玫红）A13_20261014.xlsx"
            status, _hdrs, body = _http_request(
                base_url,
                "POST",
                "/api/analyze",
                json_body={"bom_path": str(bhc566), "project_name": "BHC566_Smoke"},
                timeout=60.0,
            )
            self.assertEqual(status, 200, f"Analyze failed: {body.decode('utf-8', 'replace')}")
            analyze_resp = json.loads(body.decode("utf-8"))
            self.assertIn("analysis_id", analyze_resp)
            self.assertGreater(analyze_resp["project_summary"]["high_risk_count"], 0)
            analysis_id = analyze_resp["analysis_id"]

            bad_wb = WORKBOOKS_DIR / "EMC727 關鍵零件清單 20260618.xlsx"
            status, _hdrs, body = _http_request(
                base_url,
                "POST",
                "/api/analyze",
                json_body={"bom_path": str(bad_wb)},
            )
            self.assertEqual(status, 400)
            self.assertIn("error", json.loads(body.decode("utf-8")))

            # 5. POST /api/export (attachment download + explicit out_path + R4 rejection)
            status, hdrs, html_bytes = _http_request(
                base_url,
                "POST",
                "/api/export",
                json_body={"analysis_id": analysis_id, "format": "html", "project_name": "BHC566_Smoke"},
            )
            self.assertEqual(status, 200)
            disp = next((v for k, v in hdrs.items() if k.lower() == "content-disposition"), "")
            self.assertIn("attachment", disp.lower())
            self.assertIn(b"<!doctype html", html_bytes[:200].lower())

            with tempfile.TemporaryDirectory() as tmpdir:
                explicit_xlsx = Path(tmpdir) / "api_export.xlsx"
                status, _hdrs, body = _http_request(
                    base_url,
                    "POST",
                    "/api/export",
                    json_body={
                        "analysis_id": analysis_id,
                        "format": "xlsx",
                        "project_name": "BHC566_Smoke",
                        "out_path": str(explicit_xlsx),
                    },
                )
                self.assertEqual(status, 200)
                exp_resp = json.loads(body.decode("utf-8"))
                self.assertEqual(exp_resp["status"], "ok")
                self.assertTrue(explicit_xlsx.is_file() and explicit_xlsx.stat().st_size > 1000)

            forbidden_out = WORKBOOKS_DIR / "api_forbidden.html"
            status, _hdrs, body = _http_request(
                base_url,
                "POST",
                "/api/export",
                json_body={
                    "analysis_id": analysis_id,
                    "format": "html",
                    "out_path": str(forbidden_out),
                },
            )
            self.assertIn(status, (400, 403))
            self.assertFalse(forbidden_out.exists())
        finally:
            proc.terminate()
            try:
                proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=5)
            if proc.stdout:
                proc.stdout.close()
            if proc.stderr:
                proc.stderr.close()


class TestZFinalReadOnlyIntegrity(unittest.TestCase):
    """Gate 2 §6: Final R4 verification that Partvera\\workbooks & original .xlsm are untouched."""

    def test_original_xlsm_untouched(self) -> None:
        exp_size, exp_mtime, exp_sha = ORIGINAL_XLSM_MANIFEST
        self.assertTrue(ORIGINAL_XLSM.is_file())
        self.assertEqual(ORIGINAL_XLSM.stat().st_size, exp_size)
        self.assertEqual(_file_last_write_str(ORIGINAL_XLSM), exp_mtime)
        self.assertEqual(_file_sha256(ORIGINAL_XLSM), exp_sha)

    def test_all_8_partvera_workbooks_exact_manifest(self) -> None:
        self.assertTrue(WORKBOOKS_DIR.is_dir())
        actual_files = {p.name: p for p in WORKBOOKS_DIR.iterdir()}
        self.assertEqual(
            set(actual_files.keys()),
            set(WORKBOOKS_MANIFEST.keys()),
            "Unexpected or missing files (e.g. temp/export/~$ files) in Partvera/workbooks",
        )
        for fname, (exp_size, exp_mtime, exp_sha) in WORKBOOKS_MANIFEST.items():
            fpath = actual_files[fname]
            with self.subTest(workbook=fname):
                self.assertEqual(fpath.stat().st_size, exp_size)
                self.assertEqual(_file_last_write_str(fpath), exp_mtime)
                self.assertEqual(_file_sha256(fpath), exp_sha)


if __name__ == "__main__":
    unittest.main()
