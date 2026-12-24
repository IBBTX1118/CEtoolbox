"""Regression tests for deep-audit fixes across app, risk_matcher, and report_exporter (2026-12-24)."""

from __future__ import annotations

import argparse
import csv
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl

from CE_Checklist_Workbench import app as wb_app
from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo
from CE_Checklist_Workbench.core.report_exporter import export_csv, export_xlsx
from CE_Checklist_Workbench.core.risk_matcher import _dedupe_parts, analyze_project


class TestDeepAuditFixes(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.repo = ChecklistRepo()
        cls.repo.load()

    def test_dedupe_parts_merges_stronger_metadata(self) -> None:
        p1 = dict(
            sheet="Black", row=2, part_number="PN1", normalized_pns=["PN1"], drawing_no="D1",
            part_name="Cover", part_type="Plastic", material_spec="ABS", finish_process="", color="Black",
            cosmetic_part="N", new_part="N", has_image=False, planned_tests=[],
        )
        p2 = dict(
            sheet="White", row=7, part_number="PN1", normalized_pns=["PN1"], drawing_no="D1",
            part_name="Cover", part_type="Plastic", material_spec="ABS", finish_process="", color="Black",
            cosmetic_part="Y", new_part="Y", has_image=True, planned_tests=["鹽霧測試"],
        )
        deduped = _dedupe_parts([p1, p2])
        self.assertEqual(len(deduped), 1)
        kept = deduped[0]
        self.assertEqual(kept["cosmetic_part"], "Y")
        self.assertEqual(kept["new_part"], "Y")
        self.assertTrue(kept["has_image"])
        self.assertEqual(kept["sheet"], "White")
        self.assertEqual(kept["row"], 7)
        self.assertEqual(kept["planned_tests"], ["鹽霧測試"])
        # Original input dict must not be mutated
        self.assertEqual(p1["new_part"], "N")
        self.assertFalse(p1["has_image"])

    def test_prepare_export_results_drops_risk_when_all_parts_excluded(self) -> None:
        bom = {
            "file_name": "t.xlsx",
            "parts": [
                dict(
                    sheet="S", row=2, part_number="PN1", normalized_pns=["PN1"], drawing_no="D1",
                    part_name="Cover", part_type="Plastic", material_spec="ABS", finish_process="",
                    color="Black", cosmetic_part="N", new_part="N", has_image=False, planned_tests=[],
                )
            ],
        }
        res = analyze_project(self.repo.items, bom_data=bom)
        r21 = next(r for r in res["risks"] if r["sn"] == "2-1")
        pk = r21["matched_parts"][0]["part_key"]
        prep = wb_app._prepare_export_results(res, selected_sns=["2-1"], excluded_parts_map={"2-1": [pk]})
        self.assertEqual(prep["risks"], [])
        self.assertEqual(prep["project_summary"]["matched_checklist_count"], 0)
        self.assertEqual(prep["project_summary"]["high_risk_count"], 0)
        self.assertEqual(prep["project_summary"]["unique_parts_evaluated"], 0)

    def test_export_xlsx_and_csv_neutralize_formula_injection(self) -> None:
        evil_bom = {
            "file_name": '=CMD|"/C calc"!A0.xlsx',
            "parts": [
                dict(
                    sheet="S", row=2, part_number="=1+1", normalized_pns=["11"], drawing_no="@SUM(1,2)",
                    part_name="Cover", part_type="Plastic", material_spec="ABS", finish_process="-20°C",
                    color="Black", cosmetic_part="N", new_part="N", has_image=False, planned_tests=[],
                )
            ],
        }
        res = analyze_project(self.repo.items, bom_data=evil_bom)
        res["risks"][0]["ce_action_note"] = "+HYPERLINK(\"http://example.invalid\")"

        x_bytes = export_xlsx(res, project_name="=2+2", out_path=None)
        xwb = openpyxl.load_workbook(io.BytesIO(x_bytes))
        for sn in xwb.sheetnames:
            ws = xwb[sn]
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, str):
                        self.assertFalse(
                            v.startswith(("=", "+", "@")),
                            f"Unescaped formula cell in XLSX sheet {sn}: {v!r}",
                        )
        # Normal negative temperature text must NOT be mangled
        parts_ws = xwb["受影響料件明細"]
        fin_vals = [str(parts_ws.cell(r, 12).value or "") for r in range(2, parts_ws.max_row + 1)]
        self.assertIn("-20°C", fin_vals)

        c_text = export_csv(res, project_name="=2+2", out_path=None).decode("utf-8-sig")
        for row in csv.reader(io.StringIO(c_text)):
            for cell in row:
                self.assertFalse(cell.startswith(("=", "+", "@")), f"Unescaped formula cell in CSV: {cell!r}")

    def test_test_plan_only_does_not_label_bom_file(self) -> None:
        tp_only = {
            "kind": "test_plan", "file_name": "tp.xlsx", "sheets_parsed": ["TP"],
            "parts": [
                dict(
                    sheet="TP", row=5, part_number="TP1", normalized_pns=["TP1"], drawing_no="",
                    part_name="Top Cover", part_type="Plastic", material_spec="ABS", finish_process="",
                    color="White", cosmetic_part="N", new_part="N", has_image=False, planned_tests=["高溫儲存"],
                )
            ],
            "project_planned_tests": [], "has_per_part_marks": True,
        }
        res = analyze_project(self.repo.items, test_plan_data=tp_only)
        self.assertEqual(res["project_summary"]["bom_file"], "")
        self.assertEqual(res["project_summary"]["test_plan_file"], "tp.xlsx")
        self.assertEqual(res["project_summary"]["bom_sheets"], [])
        self.assertEqual(res["project_summary"]["test_plan_sheets"], ["TP"])

    def test_multi_instance_tmp_dir_not_wiped_by_new_state(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            other_dir = root / f"pid_{os.getpid() + 99999}_abc"
            other_dir.mkdir(parents=True)
            marker = other_dir / "live.xlsx"
            marker.write_bytes(b"alive")
            # Force _pid_alive to return True for the sibling PID
            with (
                mock.patch.object(wb_app, "TMP_UPLOADS_DIR", root),
                mock.patch.object(wb_app, "_is_pid_alive", return_value=True),
            ):
                state = wb_app.WorkbenchState()
                try:
                    self.assertTrue(marker.is_file(), "Live sibling process temp upload was wiped!")
                finally:
                    state.cleanup_temp_uploads()
                self.assertTrue(marker.is_file(), "Cleanup must only remove this process's temp uploads!")

    def test_thumb_cache_evicted_with_analysis_cache(self) -> None:
        state = wb_app.WorkbenchState(max_cache=1)
        try:
            aid1 = state.cache_analysis({"project_summary": {}, "risks": []})
            state._thumb_cache[(aid1, "S", 2)] = (b"img1", "image/png")
            aid2 = state.cache_analysis({"project_summary": {}, "risks": []})
            self.assertNotIn((aid1, "S", 2), state._thumb_cache)
            self.assertIn(aid2, state._analysis_cache)
        finally:
            state.cleanup_temp_uploads()

    def test_cli_parses_primary_workbook_only_once(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fake_bom = Path(td) / "bom.xlsx"
            fake_bom.write_bytes(b"stub")
            out_json = Path(td) / "out.json"
            parsed = {
                "kind": "bom", "file_name": "bom.xlsx", "sheets_parsed": ["BOM"],
                "parts": [], "project_planned_tests": [], "has_per_part_marks": False,
                "excluded_cancelled_rows": [],
            }
            parse_calls = []

            def fake_parse(path):
                parse_calls.append(str(path))
                return parsed

            args = argparse.Namespace(
                analyze=str(fake_bom), test_plan=None, project_name="P",
                out_html=None, out_xlsx=None, out_csv=None, out_json=str(out_json),
            )
            fake_state = mock.MagicMock()
            fake_state.repo = self.repo
            fake_state.parse_workbook = fake_parse
            fake_state.analyze_project = analyze_project
            fake_state.validate_export_path = lambda p: Path(p).resolve()
            fake_state.UnsupportedWorkbookError = RuntimeError

            with mock.patch.object(wb_app, "WorkbenchState", return_value=fake_state):
                rc = wb_app._run_batch_cli(args)
            self.assertEqual(rc, 0)
            self.assertEqual(len(parse_calls), 1, f"Expected single parse, got {len(parse_calls)}")


if __name__ == "__main__":
    unittest.main()
