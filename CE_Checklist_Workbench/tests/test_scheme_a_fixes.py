"""Targeted regression tests for Scheme A fixes (R1, R2, R3, R4, R5, R9, R10, R12)."""

from __future__ import annotations

import argparse
import io
import json
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from unittest import mock
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException

from CE_Checklist_Workbench import app as wb_app
from CE_Checklist_Workbench.core.bom_parser import parse_workbook
from CE_Checklist_Workbench.core.checklist_repo import (
    DEFAULT_ASSETS_DIR,
    DEFAULT_JSON_PATH,
    DEFAULT_SSOT_XLSX,
    ChecklistRepo,
)
from CE_Checklist_Workbench.core.report_exporter import (
    _build_part_centric_list,
    _safe_spreadsheet_cell,
    export_xlsx,
    validate_export_path,
)
from CE_Checklist_Workbench.core.risk_matcher import _join_test_plan, analyze_project

WORKBENCH_DIR = Path(__file__).resolve().parents[1]
HDT806_BOM = WORKBENCH_DIR / "workbook" / "HDT806_ME_BOM_V17_20261222-1.xlsx"


class TestSchemeAFixes(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.repo = ChecklistRepo()
        cls.repo.load()

    # R1: 2-34 skin-contact silicone regex covers headband inner / headband pad / headband
    def test_r1_234_matches_headband_silicone(self) -> None:
        bom = {
            "file_name": "synth.xlsx",
            "parts": [
                {
                    "sheet": "BOM",
                    "row": 2,
                    "part_number": "HB-IN-1",
                    "normalized_pns": ["HBIN1"],
                    "drawing_no": "D1",
                    "part_name": "Headband  inner(Stereo)",
                    "part_type": "Rubber",
                    "material_spec": "SILICON Rubber 50A",
                    "finish_process": "",
                    "color": "Black",
                    "cosmetic_part": "",
                    "new_part": "N",
                    "has_image": False,
                    "planned_tests": [],
                },
                {
                    "sheet": "BOM",
                    "row": 3,
                    "part_number": "HB-PAD-1",
                    "normalized_pns": ["HBPAD1"],
                    "drawing_no": "D2",
                    "part_name": "Headband Pad",
                    "part_type": "Rubber",
                    "material_spec": "LSR 40A",
                    "finish_process": "",
                    "color": "Black",
                    "cosmetic_part": "",
                    "new_part": "N",
                    "has_image": False,
                    "planned_tests": [],
                },
                {
                    "sheet": "BOM",
                    "row": 4,
                    "part_number": "HB-OUT-1",
                    "normalized_pns": ["HBOUT1"],
                    "drawing_no": "D3",
                    "part_name": "HEADBAND Outer(Stereo)",
                    "part_type": "Metal",
                    "material_spec": "SUS301 EH T0.9",
                    "finish_process": "",
                    "color": "",
                    "cosmetic_part": "",
                    "new_part": "N",
                    "has_image": False,
                    "planned_tests": [],
                },
            ],
        }
        res = analyze_project(self.repo.items, bom_data=bom)
        r234 = next((r for r in res["risks"] if r["sn"] == "2-34"), None)
        self.assertIsNotNone(r234, "Expected 2-34 to match silicone headband parts")
        hit_rows = {mp["row"] for mp in r234["matched_parts"]}
        self.assertEqual(hit_rows, {2, 3})

    @unittest.skipUnless(HDT806_BOM.is_file(), "HDT806 BOM fixture not present")
    def test_r1_234_hits_hdt806_silicone_headband_inner(self) -> None:
        bom = parse_workbook(HDT806_BOM)
        res = analyze_project(self.repo.items, bom_data=bom)
        r234 = next((r for r in res["risks"] if r["sn"] == "2-34"), None)
        self.assertIsNotNone(r234)
        self.assertEqual(len(r234["matched_parts"]), 32)
        for mp in r234["matched_parts"]:
            self.assertIn("headband", mp["part_name"].lower())
            self.assertIn("silicon", mp["material_spec"].lower())

    # R2: severity_overrides syncs mp["part_risk_level"]
    def test_r2_severity_override_syncs_part_risk_level_everywhere(self) -> None:
        results = {
            "project_summary": {"project_name": "P"},
            "risks": [
                {
                    "sn": "2-1",
                    "category_name": "塑膠橡膠",
                    "risk_level": "High",
                    "check_point": "CP",
                    "matched_parts": [
                        {
                            "part_key": "BOM::2",
                            "sheet": "BOM",
                            "row": 2,
                            "part_number": "PN1",
                            "drawing_no": "D1",
                            "part_name": "Cover",
                            "part_type": "Plastic",
                            "material_spec": "ABS",
                            "finish_process": "",
                            "color": "Black",
                            "cosmetic_part": "N",
                            "new_part": "Y",
                            "part_risk_level": "High",
                            "match_reasons": ["test"],
                            "test_plan_status": "matched",
                            "planned_tests": [],
                            "missing_tests": ["落摔"],
                        }
                    ],
                }
            ],
        }
        prep = wb_app._prepare_export_results(
            results,
            selected_sns=["2-1"],
            severity_overrides={"2-1": "Info"},
        )
        r = prep["risks"][0]
        self.assertEqual(r["risk_level"], "Info")
        self.assertEqual(r["matched_parts"][0]["part_risk_level"], "Info")

        # Verify XLSX Sheet 2 and Sheet 3 both show Info
        x_bytes = export_xlsx(prep, project_name="P", out_path=None)
        wb = openpyxl.load_workbook(io.BytesIO(x_bytes))
        ws_risk = wb["高風險檢核清單"]
        ws_parts = wb["受影響料件明細"]
        self.assertEqual(ws_risk.cell(2, 2).value, "Info")
        self.assertEqual(ws_parts.cell(2, 2).value, "Info")

        # Verify HTML part-centric view shows Info
        pv = _build_part_centric_list(prep["risks"])
        self.assertEqual(pv[0]["highest_risk"], "Info")
        self.assertEqual(pv[0]["items"][0]["risk_level"], "Info")

    # R3: Protect active SSOT Excel and data/checklist.json
    def test_r3_blocks_ssot_xlsx_and_checklist_json(self) -> None:
        for protected in (DEFAULT_SSOT_XLSX, DEFAULT_JSON_PATH):
            with self.subTest(target=protected.name):
                with self.assertRaises(PermissionError):
                    validate_export_path(protected)
                with self.assertRaises(wb_app.ExportPathForbiddenError):
                    wb_app._guard_export_path(protected, validate_export_path)
                # Even without a validate callback, _guard_export_path must block
                with self.assertRaises(wb_app.ExportPathForbiddenError):
                    wb_app._guard_export_path(protected, None)

    # R4: Frontend excludes 0-active-part risks from KPI, summary rail, gapCnt, audit-gap-only, and hl count
    def test_r4_js_excludes_zero_active_part_risks(self) -> None:
        js_path = WORKBENCH_DIR / "web" / "app.js"
        node_bin = shutil.which("node")
        self.assertIsNotNone(node_bin, "node is required for JS syntax/logic verification")
        src = js_path.read_text(encoding="utf-8")
        # Extract key helper & render logic check via Node VM
        probe = r"""
const fs = require("fs");
const src = fs.readFileSync(process.argv[1], "utf8");

function makeEl() {
  return {
    textContent: "",
    innerHTML: "",
    value: "",
    checked: false,
    hidden: false,
    scrollTop: 0,
    classList: { toggle() {}, add() {}, remove() {} },
    addEventListener() {},
    querySelectorAll() { return []; },
    querySelector() { return null; },
    setAttribute() {},
  };
}
const els = new Map();
const getEl = (id) => {
  if (!els.has(id)) els.set(id, makeEl());
  return els.get(id);
};
global.document = {
  getElementById: getEl,
  querySelectorAll: () => [],
  querySelector: () => null,
  documentElement: { getAttribute: () => "light", setAttribute() {} },
  addEventListener() {},
};
global.localStorage = { getItem: () => null, setItem() {} };
global.fetch = async () => ({ ok: true, json: async () => ({ items: [], facets: {} }) });

// Inject a hook right before init executes so we can inspect state and call functions directly
const patched = src.replace(
  'document.addEventListener("DOMContentLoaded", init);',
  'global.__wb = { state, syncKpiStrip, renderSummaryRail, filteredAuditRisks, renderRiskView };'
);
eval(patched);

const { state, syncKpiStrip, renderSummaryRail, filteredAuditRisks, renderRiskView } = global.__wb;
state.analysis = {
  analysis_id: "a1",
  risks: [
    {
      sn: "2-1",
      category_name: "塑膠橡膠",
      risk_level: "High",
      check_point: "CP1",
      part_scenario: "S1",
      is_pending_ce: true,
      missing_tests: ["T1"],
      matched_parts: [{ part_key: "BOM::2", sheet: "BOM", row: 2, missing_tests: ["T1"] }],
      owner_roles: ["ME"],
    },
    {
      sn: "2-2",
      category_name: "塑膠橡膠",
      risk_level: "Medium",
      check_point: "CP2",
      part_scenario: "S2",
      is_pending_ce: false,
      missing_tests: ["T2", "T3"],
      matched_parts: [
        { part_key: "BOM::3", sheet: "BOM", row: 3, missing_tests: ["T2"] },
        { part_key: "BOM::4", sheet: "BOM", row: 4, missing_tests: [] },
      ],
      owner_roles: ["CMF"],
    },
  ],
};
state.highlightedSns = new Set(["2-1", "2-2"]);
state.excludedMap = {
  "2-1": new Set(["BOM::2"]), // 0 active parts left
  "2-2": new Set(["BOM::3"]), // 1 active part left with NO missing tests
};

syncKpiStrip();
renderSummaryRail();
getEl("audit-gap-only").checked = true;
const gapFiltered = filteredAuditRisks().map((r) => r.sn);
getEl("audit-gap-only").checked = false;
getEl("audit-hl-only").checked = true;
const hlFiltered = filteredAuditRisks().map((r) => r.sn);
getEl("audit-hl-only").checked = false;
renderRiskView();

console.log(JSON.stringify({
  kpi_risks: getEl("kpi-risks").textContent,
  kpi_high: getEl("kpi-high").textContent,
  kpi_gap: getEl("kpi-gap").textContent,
  kpi_pending: getEl("kpi-pending").textContent,
  sum_count: getEl("sum-count").textContent,
  badge_hl: getEl("badge-bom-hl").textContent,
  gapFiltered,
  hlFiltered,
  riskViewHasGapBadge: getEl("audit-risk-view").innerHTML.includes("缺口 "),
}));
"""
        proc = subprocess.run(
            [node_bin, "-e", probe, str(js_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        out = json.loads(proc.stdout.strip())
        self.assertEqual(out["kpi_risks"], "1")
        self.assertEqual(out["kpi_high"], "0")
        self.assertEqual(out["kpi_gap"], "0")
        self.assertEqual(out["kpi_pending"], "0")
        self.assertEqual(out["sum_count"], "1")
        self.assertEqual(out["badge_hl"], "1")
        self.assertEqual(out["gapFiltered"], [])
        self.assertEqual(out["hlFiltered"], ["2-2"])
        self.assertFalse(out["riskViewHasGapBadge"], "Risk card should show 0 active gap badges")

    # R5: Reject test_plan_data with wrong kind; reject CLI --analyze (test_plan) + --test-plan
    def test_r5_rejects_wrong_kind_test_plan_data(self) -> None:
        with self.assertRaises(ValueError):
            _join_test_plan([], {"kind": "bom", "parts": []})
        with self.assertRaises(ValueError):
            _join_test_plan([], {"parts": []})

    def test_r5_cli_rejects_test_plan_analyze_with_test_plan_flag(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            f1 = Path(td) / "tp1.xlsx"
            f2 = Path(td) / "tp2.xlsx"
            f1.write_bytes(b"stub")
            f2.write_bytes(b"stub")
            args = argparse.Namespace(
                analyze=str(f1),
                test_plan=str(f2),
                project_name="P",
                out_html=None,
                out_xlsx=None,
                out_csv=None,
                out_json=None,
            )
            fake_state = mock.MagicMock()
            fake_state.repo = self.repo
            fake_state.parse_workbook = lambda p: {"kind": "test_plan", "file_name": Path(p).name, "parts": []}
            fake_state.validate_export_path = lambda p: Path(p).resolve()
            fake_state.UnsupportedWorkbookError = RuntimeError

            stderr_buf = io.StringIO()
            with (
                mock.patch.object(wb_app, "WorkbenchState", return_value=fake_state),
                mock.patch("sys.stderr", stderr_buf),
            ):
                rc = wb_app._run_batch_cli(args)
            self.assertNotEqual(rc, 0)
            self.assertIn("test-plan", stderr_buf.getvalue().lower())

    # R9: Harden _safe_spreadsheet_cell while preserving legitimate negative numbers/temperatures
    def test_r9_safe_spreadsheet_cell_hardening(self) -> None:
        dangerous = [
            '\n=CMD|"/C calc"!A0',
            " =1+1",
            "\t=1+1",
            "\r\n=1+1",
            "  +SUM(A1:A2)",
            "-A1+B1",
            "-1+1",
            " -1+1",
            "-(1+1)",
            "-(A1+B1)",
            "-CMD|\"/C calc\"!A0",
            "-SUM(1,2)",
        ]
        for val in dangerous:
            with self.subTest(dangerous=val):
                out = _safe_spreadsheet_cell(val)
                self.assertEqual(out, "'" + val)

        safe = ["-20°C", "-0.5", "-10", "-40~85°C", "ABS", "PC+ABS", ""]
        for val in safe:
            with self.subTest(safe=val):
                self.assertEqual(_safe_spreadsheet_cell(val), val)

    # R10: ChecklistRepo catches InvalidFileException and ET.ParseError for JSON fallback
    def test_r10_checklist_repo_fallback_catches_invalid_file_and_parse_error(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            cache = tmp / "checklist.json"
            shutil.copy(DEFAULT_JSON_PATH, cache)
            xlsx = tmp / "bad.xlsx"
            xlsx.write_bytes(b"placeholder")

            for exc in (InvalidFileException("bad ext"), ET.ParseError("malformed xml")):
                with self.subTest(exc=type(exc).__name__):
                    repo = ChecklistRepo(xlsx, cache, DEFAULT_ASSETS_DIR)
                    with mock.patch.object(repo, "_load_from_xlsx", side_effect=exc):
                        status = repo.load()
                    self.assertEqual(status["source"], "json_fallback")
                    self.assertTrue(status["warning"])

    # R12: /api/export returns HTTP 400 when out_path is an existing directory
    def test_r12_export_to_directory_returns_http_400(self) -> None:
        state = wb_app.WorkbenchState()
        server, port, _thread = wb_app.start_http_server(port=0, state=state)
        try:
            with tempfile.TemporaryDirectory() as td:
                aid = state.cache_analysis({"project_summary": {"project_name": "P"}, "risks": []})
                body = json.dumps(
                    {
                        "analysis_id": aid,
                        "format": "csv",
                        "out_path": td,
                        "selected_sns": [],
                    }
                ).encode("utf-8")
                req = Request(
                    f"http://127.0.0.1:{port}/api/export",
                    data=body,
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with self.assertRaises(HTTPError) as ctx:
                    urlopen(req, timeout=10)
                self.assertEqual(ctx.exception.code, 400)
                err_payload = json.loads(ctx.exception.read().decode("utf-8"))
                self.assertIn("資料夾", err_payload.get("error", ""))
        finally:
            server.shutdown()
            server.server_close()
            state.cleanup_temp_uploads()


if __name__ == "__main__":
    unittest.main()
