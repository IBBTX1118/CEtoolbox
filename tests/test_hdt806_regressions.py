"""Permanent regression tests for all bugs uncovered during the HDT806 Swarm QA audit."""

from __future__ import annotations

import io
import json
from pathlib import Path
import sys
import unittest
from urllib.parse import urlencode
from urllib.request import Request, urlopen

import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[2]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from CE_Checklist_Workbench.app import WorkbenchState, _prepare_export_results, start_http_server
from CE_Checklist_Workbench.core.bom_parser import parse_workbook
from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo
from CE_Checklist_Workbench.core.report_exporter import build_summary_text, export_html, export_xlsx
from CE_Checklist_Workbench.core.risk_matcher import _dedupe_parts, analyze_project

HDT806_BOM = REPO_ROOT / "CE_Checklist_Workbench" / "workbook" / "HDT806_ME_BOM_V17_20261222-1.xlsx"


@unittest.skipUnless(HDT806_BOM.is_file(), "HDT806 BOM fixture not present")
class TestHDT806Regressions(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.repo = ChecklistRepo()
        cls.repo.load()
        cls.bom = parse_workbook(HDT806_BOM)
        cls.res = analyze_project(cls.repo.items, bom_data=cls.bom)
        cls.by_sn = {r["sn"]: r for r in cls.res["risks"]}

    def test_cancelled_rows_excluded_and_row206_has_image(self) -> None:
        self.assertEqual(len(self.bom["excluded_cancelled_rows"]), 6)
        excl_rows = {x["row"] for x in self.bom["excluded_cancelled_rows"]}
        self.assertEqual(excl_rows, {72, 79, 138, 141, 142, 172})
        # Active rows mentioning M035取消 with Allocate=1 must stay
        active_rows = {p["row"] for p in self.bom["parts"]}
        for r in (145, 148, 149):
            self.assertIn(r, active_rows)
        # Row 206 image anchor overflow fix
        row206 = next(p for p in self.bom["parts"] if p["row"] == 206)
        self.assertTrue(row206["has_image"])
        self.assertEqual(self.bom["image_count_rows"], len(self.bom["parts"]))

    def test_false_positives_eliminated(self) -> None:
        # 2-28 (滾輪) must NOT match Controller
        if "2-28" in self.by_sn:
            for mp in self.by_sn["2-28"]["matched_parts"]:
                self.assertNotIn("controller", mp["part_name"].lower())
        # 6-7..6-10 (PCB) must NOT match PCB Mask silicone/UPE tape
        for pcb_sn in ("6-7", "6-8", "6-9", "6-10"):
            if pcb_sn in self.by_sn:
                for mp in self.by_sn[pcb_sn]["matched_parts"]:
                    self.assertNotIn("mask", mp["part_name"].lower())
        # 3-3 (背膠) must NOT trigger adhesive reason from 0.3mmPET
        if "3-3" in self.by_sn:
            for mp in self.by_sn["3-3"]["matched_parts"]:
                if "0.3mmpet" in mp["material_spec"].lower() and "背膠" not in mp["material_spec"] and "3m " not in mp["material_spec"].lower():
                    reasons = " ".join(mp["match_reasons"])
                    self.assertNotIn("含背膠貼合", reasons)
        # 2-10 (PU啞光漆) must NOT fire on 'Stain matte+移印logo'
        if "2-10" in self.by_sn:
            for mp in self.by_sn["2-10"]["matched_parts"]:
                self.assertNotIn("stain matte+移印logo", mp["finish_process"].lower())

    def test_false_negatives_and_dedupe_fixed(self) -> None:
        # Printing / UVDH / 手感油 now hit 2-6
        self.assertIn("2-6", self.by_sn)
        names_26 = " ".join(mp["part_name"] for mp in self.by_sn["2-6"]["matched_parts"]).lower()
        self.assertIn("teams button", names_26)
        # Ear pad / Side pad composite leather routed to 皮革編織品
        self.assertIn("3-6", self.by_sn)
        rows_36 = {mp["row"] for mp in self.by_sn["3-6"]["matched_parts"]}
        self.assertTrue(rows_36.intersection({311, 314, 336, 337}))
        # Unplated SUS304 Pin must not trigger electroplating 1-9/1-10
        for pl_sn in ("1-9", "1-10"):
            if pl_sn in self.by_sn:
                rows_pl = {mp["row"] for mp in self.by_sn[pl_sn]["matched_parts"]}
                self.assertNotIn(201, rows_pl)
        # Dedupe handles normalized_pns=None without crashing
        ded = _dedupe_parts([
            {"normalized_pns": None, "drawing_no": "D1", "part_name": "Part A", "part_type": "Plastic", "material_spec": "ABS", "finish_process": "NA", "color": "Black", "source_variant": ""},
            {"normalized_pns": None, "drawing_no": "D1", "part_name": "Part A", "part_type": "Plastic", "material_spec": "ABS", "finish_process": "NA", "color": "Black", "source_variant": ""},
        ])
        self.assertEqual(len(ded), 1)

    def test_rev_t_metal_and_p0_matching(self) -> None:
        # HDT806 previously unmatched SUS301/SUS/low-carbon steel parts must now hit Rev T 1-29..1-32
        for sn in ("1-29", "1-30", "1-31", "1-32", "3-8"):
            self.assertIn(sn, self.by_sn, f"Expected Rev T entry {sn} to match HDT806")
        rows_130 = {mp["row"] for mp in self.by_sn["1-30"]["matched_parts"]}
        self.assertTrue(rows_130.intersection({188, 189, 202, 203}), "SUS301 HEADBAND Outer / SLIDER CLIP should hit 1-30")
        rows_132 = {mp["row"] for mp in self.by_sn["1-32"]["matched_parts"]}
        self.assertTrue(rows_132.intersection({205, 206}), "Low-carbon steel Ni-plated ARMCLIP should hit 1-32")
        for mp in self.by_sn["1-32"]["matched_parts"]:
            self.assertNotIn("screw", mp["part_name"].lower(), "Zinc-plated screws must not match Ni-plated low-carbon steel 1-32")

        # Verify 9-1 (輔材/膠黏劑: silicone siloxane outgassing) matches silicone adhesive/sealant cleanly
        synth = analyze_project(
            self.repo.items,
            bom_data={
                "parts": [
                    {
                        "sheet": "BOM",
                        "row": 2,
                        "part_number": "AUX-001",
                        "normalized_pns": ["AUX001"],
                        "drawing_no": "D-9",
                        "part_name": "Silicone Sealant Gasket",
                        "part_type": "Auxiliary",
                        "material_spec": "Silicone PSA + 3M",
                        "finish_process": "Die-cut",
                        "color": "Clear",
                        "cosmetic_part": "N",
                    }
                ],
                "file_name": "synth.xlsx",
            },
        )
        synth_sns = {r["sn"] for r in synth["risks"]}
        self.assertIn("9-1", synth_sns)

    def test_ssot_default_severity_respected_without_test_plan(self) -> None:
        by_ssot = {it["sn"]: it["default_severity"] for it in self.repo.items}
        for r in self.res["risks"]:
            self.assertEqual(
                r["risk_level"],
                by_ssot[r["sn"]],
                f"{r['sn']} diverged from SSOT default_severity in no_test_plan mode",
            )

    def test_trailing_space_part_image_api_and_export_fixes(self) -> None:
        state = WorkbenchState()
        server, port, _ = start_http_server(host="127.0.0.1", port=0, state=state)
        base = f"http://127.0.0.1:{port}"
        try:
            req = Request(
                f"{base}/api/analyze",
                data=json.dumps({"bom_path": str(HDT806_BOM), "project_name": "HDT806_QA"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urlopen(req) as r:
                analysis = json.loads(r.read().decode("utf-8"))
            aid = analysis["analysis_id"]
            # Trailing-space sheet 'ME BOM ' must return HTTP 200 image
            qs = urlencode({"analysis_id": aid, "sheet": "ME BOM ", "row": 206})
            with urlopen(f"{base}/api/part-image?{qs}") as r:
                self.assertEqual(r.status, 200)
                self.assertIn("image/", r.headers.get("Content-Type", ""))

            # Test Info override, deduped thumbnails, no inline onclick, and XLSX truncation marker
            first_sn = analysis["risks"][0]["sn"]
            prepared = _prepare_export_results(
                analysis,
                selected_sns=[r["sn"] for r in analysis["risks"][:5]],
                severity_overrides={first_sn: "Info"},
                owner_roles_map={first_sn: ["ME');alert(1)//"]},
                project_name="HDT806_QA",
            )
            txt = build_summary_text(prepared, "HDT806_QA")
            self.assertIn("Info: 1", txt)

            thumbs = state.collect_html_thumbnails(aid, prepared)
            html_str = export_html(prepared, "HDT806_QA", part_thumbnails=thumbs).decode("utf-8")
            self.assertIn("const THUMB_MAP =", html_str)
            self.assertNotIn("onclick=\"setRole(", html_str)
            self.assertIn('data-level="Info"', html_str)

            xlsx_bytes = export_xlsx(prepared, "HDT806_QA")
            wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
            try:
                ws_sum = wb["專案摘要"]
                hdrs = [ws_sum.cell(r, 4).value for r in range(1, ws_sum.max_row + 1)]
                self.assertIn("Info 數量", hdrs)
                ws_risk = wb["高風險檢核清單"]
                # Verify any >20-part row displays truncation indicator
                for rr in range(2, ws_risk.max_row + 1):
                    cnt = ws_risk.cell(rr, 16).value or 0
                    txt_q = str(ws_risk.cell(rr, 17).value or "")
                    if cnt > 20:
                        self.assertIn("詳見「受影響料件明細」", txt_q)
            finally:
                wb.close()
        finally:
            state.cleanup_temp_uploads()
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    unittest.main()
