"""Verification tests for SSOT Excel DB, OpenXML thumbnails, RD highlighting, and v2 API."""

from __future__ import annotations

import io
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

import openpyxl
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[2]
WORKBENCH_DIR = REPO_ROOT / "CE_Checklist_Workbench"
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from CE_Checklist_Workbench.app import WorkbenchState, _prepare_export_results, start_http_server
from CE_Checklist_Workbench.core.bom_parser import extract_row_thumbnail, index_sheet_images, parse_workbook
from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo, DEFAULT_SSOT_XLSX
from CE_Checklist_Workbench.core.report_exporter import build_summary_text, export_html, export_xlsx
from CE_Checklist_Workbench.core.risk_matcher import analyze_project

WORKBOOKS_DIR = REPO_ROOT / "Partvera" / "workbooks"
EMC727_BOM = WORKBOOKS_DIR / "EMC727_Sabrina_Base_on_Bose_ID_ME_BOM_20260812_VER.xlsx"
EMC727_TP = WORKBOOKS_DIR / "EMC727 part level Rel. test plan 20260706.xlsx"
CHECKLIST_DIR = WORKBENCH_DIR / "Checklist"
ORIGINAL_XLSM = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S.xlsm"
LEGACY_REPAIRED_XLSX = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S_Repaired.xlsx"


class TestSSOTWorkbook(unittest.TestCase):
    def test_ssot_structure_table_counts_and_images(self) -> None:
        self.assertTrue(DEFAULT_SSOT_XLSX.is_file(), "Official T .xlsx must exist")
        self.assertEqual(DEFAULT_SSOT_XLSX.name, "CE Design Review Checklist -Material Application_T.xlsx")
        self.assertTrue(ORIGINAL_XLSM.is_file(), "Archived original .xlsm must remain intact")
        self.assertTrue(LEGACY_REPAIRED_XLSX.is_file(), "Archived legacy repaired .xlsx must remain intact")
        self.assertTrue(
            (CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S.xlsx").is_file(),
            "Archived Rev S .xlsx must remain intact",
        )

        wb = openpyxl.load_workbook(DEFAULT_SSOT_XLSX, data_only=False)
        try:
            self.assertEqual(wb.sheetnames, ["Checklist_DB", "參考圖示", "使用說明", "履歷"])

            ws = wb["Checklist_DB"]
            self.assertIn("tbl_ChecklistDB", ws.tables)
            self.assertEqual(ws.freeze_panes, "A2")

            # Verify conditional formatting never covers header row 1
            for cf in ws.conditional_formatting:
                self.assertNotIn("1:", str(cf.sqref))
                for token in str(cf.sqref).split():
                    self.assertFalse(token.startswith("O1"), f"CF covers header: {token}")
                    self.assertFalse(token.startswith("M1"), f"CF covers header: {token}")

            # 119 unique SNs (107 Rev S + 12 approved Rev T P0 entries incl. 輔材/膠黏劑 9-1)
            sns = [ws.cell(r, 1).value for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
            self.assertEqual(len(sns), 119)
            self.assertEqual(len(set(sns)), 119)
            for must_have in (
                "5-7", "5-8", "5-9", "7-1", "7-2", "7-3", "8-1", "8-12",
                "1-29", "1-30", "1-31", "1-32", "2-33", "2-34", "3-8", "5-10", "5-11", "6-14", "6-15", "9-1",
            ):
                self.assertIn(must_have, sns)

            # No raw LaTeX $...$ in Lesson Learn column K (11); all 119 items finalized as 已確認
            latex_re = re.compile(r"\$[^$\n]+\$")
            pending_cnt = 0
            non_empty_lessons = 0
            for r in range(2, 121):
                lesson = str(ws.cell(r, 11).value or "")
                if lesson.strip():
                    non_empty_lessons += 1
                    self.assertIsNone(latex_re.search(lesson), f"Raw LaTeX left in row {r}: {lesson[:80]}")
                status = str(ws.cell(r, 15).value or "")
                self.assertTrue(status.startswith("已確認"), f"Row {r} not finalized: {status}")
                if any(tok in status for tok in ("待CE確認", "待CE/EE確認", "待覆核")):
                    pending_cnt += 1
            self.assertEqual(non_empty_lessons, 119)
            self.assertEqual(pending_cnt, 0)

            ws_hist = wb["履歷"]
            hist_versions = [
                str(ws_hist.cell(r, 1).value or "").strip()
                for r in range(2, ws_hist.max_row + 1)
                if ws_hist.cell(r, 1).value
            ]
            self.assertEqual(hist_versions[-1], "T")

            ws_img = wb["參考圖示"]
            self.assertEqual(len(ws_img._images), 2)
        finally:
            wb.close()

    def test_repo_loads_ssot_and_filters_by_owner_and_severity(self) -> None:
        repo = ChecklistRepo()
        status = repo.load(force_reload=True)
        self.assertEqual(status["source"], "xlsx")
        self.assertEqual(status["workbook_format"], "ssot_xlsx")
        self.assertEqual(status["workbook_version"], "T")
        self.assertEqual(status["count"], 119)
        self.assertEqual(status["pending_ce_count"], 0)
        # Verify 2-30 no longer duplicates 2-29, and 8-7 no longer carries PTC criteria
        it_229 = repo.get_item("2-29")
        it_230 = repo.get_item("2-30")
        self.assertNotEqual(it_229["lesson_learn"], it_230["lesson_learn"])
        it_87 = repo.get_item("8-7")
        self.assertNotIn("需量測 PTC的初始R值", it_87["design_criteria"])
        it_55 = repo.get_item("5-5")
        self.assertFalse(it_55["is_pending_ce"])

        cmf_items = repo.search_items(owner="CMF")
        self.assertGreater(len(cmf_items), 5)
        self.assertTrue(all("CMF" in it["default_owners"] for it in cmf_items))

        high_items = repo.search_items(severity="High")
        self.assertGreater(len(high_items), 10)
        self.assertTrue(all(it["default_severity"] == "High" for it in high_items))


class TestOpenXmlThumbnailsAndRDExport(unittest.TestCase):
    def test_emc727_image_index_and_lazy_thumbnail(self) -> None:
        idx = index_sheet_images(EMC727_BOM)
        self.assertTrue(idx, "EMC727 BOM should contain embedded part images")
        sample_sheet = next(iter(idx))
        sample_row = next(iter(idx[sample_sheet]))
        thumb = extract_row_thumbnail(EMC727_BOM, sample_sheet, sample_row, max_side=240, image_index=idx)
        self.assertIsNotNone(thumb)
        raw, mime = thumb
        self.assertIn(mime, ("image/png", "image/jpeg"))
        with Image.open(io.BytesIO(raw)) as im:
            self.assertLessEqual(max(im.size), 240)

    def test_highlight_exclude_owner_override_and_summary_text(self) -> None:
        repo = ChecklistRepo()
        repo.load()
        res = analyze_project(repo.items, bom_path=str(EMC727_BOM), test_plan_path=str(EMC727_TP))
        risks = res["risks"]
        self.assertGreaterEqual(len(risks), 2)

        first = risks[0]
        second = risks[1]
        self.assertGreaterEqual(len(first["matched_parts"]), 1)
        excl_key = first["matched_parts"][0]["part_key"]
        kept_cnt = len(first["matched_parts"]) - 1

        prepared = _prepare_export_results(
            res,
            selected_sns=[first["sn"], second["sn"]],
            owner_roles_map={first["sn"]: ["CMF", "SQE"], second["sn"]: ["EE"]},
            severity_overrides={second["sn"]: "Info"},
            excluded_parts_map={first["sn"]: [excl_key]},
            ce_action_notes={first["sn"]: "請 CMF 確認 UV 能量"},
            project_name="EMC727_V2_Test",
        )
        self.assertEqual(len(prepared["risks"]), 2)
        p1 = next(r for r in prepared["risks"] if r["sn"] == first["sn"])
        p2 = next(r for r in prepared["risks"] if r["sn"] == second["sn"])
        self.assertEqual(len(p1["matched_parts"]), kept_cnt)
        self.assertEqual(p1["owner_roles"], ["CMF", "SQE"])
        self.assertEqual(p2["risk_level"], "Info")

        summary_txt = build_summary_text(prepared, project_name="EMC727_V2_Test")
        self.assertIn("EMC727_V2_Test", summary_txt)
        self.assertIn("■ CMF 團隊", summary_txt)
        self.assertIn("■ EE 團隊", summary_txt)
        self.assertIn("請 CMF 確認 UV 能量", summary_txt)

        html_bytes = export_html(prepared, project_name="EMC727_V2_Test")
        html_str = html_bytes.decode("utf-8")
        self.assertIn('data-role="CMF"', html_str)
        self.assertIn('data-role="EE"', html_str)
        self.assertIn("data-owners=", html_str)

        xlsx_bytes = export_xlsx(prepared, project_name="EMC727_V2_Test")
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        try:
            ws = wb["高風險檢核清單"]
            headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            self.assertIn("責任RD", headers)
        finally:
            wb.close()


class TestV2HttpApiEndpoints(unittest.TestCase):
    def test_owner_filter_part_image_and_summary_text_api(self) -> None:
        state = WorkbenchState()
        server, port, _ = start_http_server(host="127.0.0.1", port=0, state=state)
        base = f"http://127.0.0.1:{port}"
        try:
            # 1. Owner filter on /api/checklist
            with urlopen(f"{base}/api/checklist?owner=CMF") as r:
                data = json.loads(r.read().decode("utf-8"))
                self.assertGreater(data["total"], 5)

            # 2. Analyze EMC727 by local path
            req = Request(
                f"{base}/api/analyze",
                data=json.dumps({"bom_path": str(EMC727_BOM), "test_plan_path": str(EMC727_TP), "project_name": "API_V2"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urlopen(req) as r:
                analysis = json.loads(r.read().decode("utf-8"))
            aid = analysis["analysis_id"]
            self.assertTrue(aid)

            # 3. Verify /api/part-image returns an actual thumbnail if any matched part has_image
            img_part = None
            for rk in analysis["risks"]:
                for mp in rk["matched_parts"]:
                    if mp.get("has_image"):
                        img_part = mp
                        break
                if img_part:
                    break
            if img_part:
                qs = urlencode({"analysis_id": aid, "sheet": img_part["sheet"], "row": img_part["row"]})
                with urlopen(f"{base}/api/part-image?{qs}") as r:
                    self.assertEqual(r.status, 200)
                    self.assertIn("image/", r.headers.get("Content-Type", ""))
                    self.assertGreater(len(r.read()), 100)

            # 4. Verify /api/summary-text
            sreq = Request(
                f"{base}/api/summary-text",
                data=json.dumps({
                    "analysis_id": aid,
                    "selected_sns": [analysis["risks"][0]["sn"]],
                    "owner_roles_map": {analysis["risks"][0]["sn"]: ["ME", "CMF"]},
                }).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urlopen(sreq) as r:
                sdata = json.loads(r.read().decode("utf-8"))
                self.assertIn("■ ME 團隊", sdata["text"])
                self.assertIn("■ CMF 團隊", sdata["text"])
        finally:
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    unittest.main()
