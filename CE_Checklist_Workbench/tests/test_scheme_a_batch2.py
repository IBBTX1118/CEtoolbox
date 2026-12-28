"""Targeted regression tests for Scheme A batch 2 fixes (R6-R8, R11, R13-R19)."""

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
from urllib.request import urlopen

import openpyxl

from CE_Checklist_Workbench import app as wb_app
from CE_Checklist_Workbench.core.bom_parser import parse_workbook
from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo
from CE_Checklist_Workbench.core.report_exporter import export_html, export_xlsx
from CE_Checklist_Workbench.core.risk_matcher import (
    _detect_part_categories,
    _match_part_to_item,
    analyze_project,
)

WORKBENCH_DIR = Path(__file__).resolve().parents[1]


class TestSchemeABatch2Fixes(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.repo = ChecklistRepo()
        cls.repo.load()
        cls.by_sn = {it["sn"]: it for it in cls.repo.items}

    # R6: 5-11 matches Pogo / Charging Pin even when categorized as 金屬
    def test_r6_5_11_matches_metal_pogo_and_charging_pin(self) -> None:
        pogo = dict(
            sheet="BOM", row=2, part_number="PG-1", normalized_pns=["PG1"],
            drawing_no="D1", part_name="Pogo Pin", part_type="Metal",
            material_spec="Brass C3604", finish_process="Au 30u\"", color="Gold",
            cosmetic_part="Y", new_part="N",
        )
        chg_pin = dict(
            sheet="BOM", row=3, part_number="CP-1", normalized_pns=["CP1"],
            drawing_no="D2", part_name="Charging Contact Pin", part_type="Metal",
            material_spec="SUS304", finish_process="Ni-plated", color="Silver",
            cosmetic_part="Y", new_part="N",
        )
        plain_screw = dict(
            sheet="BOM", row=4, part_number="SC-1", normalized_pns=["SC1"],
            drawing_no="D3", part_name="M1.6 Screw", part_type="Metal",
            material_spec="SUS304", finish_process="", color="Silver",
            cosmetic_part="N", new_part="N",
        )
        chg_port_cover = dict(
            sheet="BOM", row=5, part_number="CPC-1", normalized_pns=["CPC1"],
            drawing_no="D4", part_name="Charging Port Cover", part_type="Metal",
            material_spec="AL6061", finish_process="Anodized", color="Black",
            cosmetic_part="Y", new_part="N",
        )
        for p in (pogo, chg_pin):
            cats = _detect_part_categories(p)
            self.assertIn("金屬", cats)
            ok, *_ = _match_part_to_item(p, cats, self.by_sn["5-11"])
            self.assertTrue(ok, f"Expected 5-11 to match {p['part_name']}")

        ok_screw, *_ = _match_part_to_item(plain_screw, _detect_part_categories(plain_screw), self.by_sn["5-11"])
        self.assertFalse(ok_screw)
        ok_cover, *_ = _match_part_to_item(chg_port_cover, _detect_part_categories(chg_port_cover), self.by_sn["5-11"])
        self.assertFalse(ok_cover)

    # R7: Silicone/rubber dust plugs/covers with blank Type must NOT false-match 線材接頭
    def test_r7_dust_plug_not_connector_while_real_connectors_match(self) -> None:
        dust_plugs = [
            dict(part_name="USB-C Dust Plug", part_type="", material_spec="Silicone 50A", finish_process="", color="Black"),
            dict(part_name="Type-C Port Cover", part_type="", material_spec="LSR 40A", finish_process="", color="Black"),
            dict(part_name="Audio Jack Dust Cap", part_type="", material_spec="Silicone 50A", finish_process="", color="Black"),
            dict(part_name="USB-C Plug", part_type="", material_spec="Silicone 50A", finish_process="", color="Black"),
            dict(part_name="USB-C 防塵塞", part_type="", material_spec="TPU", finish_process="", color="Black"),
        ]
        for p in dust_plugs:
            with self.subTest(false_pos=p["part_name"]):
                cats = _detect_part_categories(p)
                self.assertNotIn("線材接頭", cats)

        real_conns = [
            dict(part_name="USB-C Cable", part_type="", material_spec="TPU + Copper", finish_process="", color="Black"),
            dict(part_name="USB-C Connector", part_type="", material_spec="LCP + Brass + Silicone O-ring", finish_process="Au", color="Black"),
            dict(part_name="Type-C Receptacle", part_type="Connector", material_spec="SUS304 + LCP", finish_process="Ni", color="Silver"),
            dict(part_name="USB-C End Cap Connector", part_type="", material_spec="Brass", finish_process="Ni", color="Silver"),
            dict(part_name="Type-C Receptacle w/ Cap", part_type="", material_spec="SUS304 + LCP", finish_process="Ni", color="Silver"),
            dict(part_name="Type-C Connector w/ Silicone Cap", part_type="", material_spec="LCP + Brass", finish_process="Au", color="Black"),
            dict(part_name="USB-C Endcap Connector", part_type="", material_spec="Brass", finish_process="Ni", color="Silver"),
        ]
        for p in real_conns:
            with self.subTest(true_pos=p["part_name"]):
                cats = _detect_part_categories(p)
                self.assertIn("線材接頭", cats)

    # R8, R13, R14, R15: JS behavior verification via Node
    def test_r8_r13_r14_r15_js_behaviors(self) -> None:
        js_path = WORKBENCH_DIR / "web" / "app.js"
        node_bin = shutil.which("node")
        self.assertIsNotNone(node_bin, "node is required for JS verification")
        probe = r"""
const fs = require("fs");
const src = fs.readFileSync(process.argv[1], "utf8");

function makeEl(id) {
  const classes = new Set();
  const listeners = new Map();
  return {
    id,
    textContent: "",
    innerHTML: "",
    value: "",
    checked: false,
    hidden: false,
    disabled: false,
    className: "",
    title: "",
    scrollTop: 0,
    dataset: {},
    classList: {
      toggle(c, force) { if (force === undefined) { if (classes.has(c)) classes.delete(c); else classes.add(c); } else if (force) classes.add(c); else classes.delete(c); },
      add(c) { classes.add(c); },
      remove(c) { classes.delete(c); },
      contains(c) { return classes.has(c); },
    },
    addEventListener(evt, fn) { listeners.set(evt, fn); },
    getListener(evt) { return listeners.get(evt); },
    querySelectorAll() { return []; },
    querySelector() { return makeEl("child"); },
    setAttribute() {},
    toggleAttribute() {},
    appendChild() {},
    remove() {},
  };
}
const els = new Map();
const getEl = (id) => {
  if (!els.has(id)) els.set(id, makeEl(id));
  return els.get(id);
};
global.setTimeout = () => 0;
global.clearTimeout = () => {};
global.document = {
  getElementById: getEl,
  createElement: (tag) => makeEl(tag),
  querySelectorAll: () => [],
  querySelector: () => null,
  documentElement: { getAttribute: () => "light", setAttribute() {} },
  addEventListener() {},
};
global.localStorage = { getItem: () => null, setItem() {} };

let fetchImpl = async () => ({ ok: true, status: 200, json: async () => ({ items: [], facets: { categories: ["金屬"] } }) });
global.fetch = (...args) => fetchImpl(...args);

const patched = src.replace(
  'document.addEventListener("DOMContentLoaded", init);',
  'global.__wb = { state, buildExportPayload, loadHealth, runAudit, init };'
);
eval(patched);
const { state, buildExportPayload, loadHealth, runAudit, init } = global.__wb;

(async () => {
  init();
  await new Promise((r) => setImmediate(r));

  // R8: buildExportPayload prefers analysis.project_summary.project_name; btn-return-audit syncs input
  state.analysis = { analysis_id: "a1", project_summary: { project_name: "ProjectAlpha" }, risks: [] };
  getEl("bom-proj-name").value = "StaleTypedName";
  const r8PayloadName = buildExportPayload().project_name;
  getEl("btn-return-audit").getListener("click")();
  const r8SyncedInput = getEl("bom-proj-name").value;

  // R13: loadHealth checks res.ok and marks chip warn on HTTP 500
  getEl("db-status-chip").classList.remove("warn");
  fetchImpl = async () => ({ ok: false, status: 500, json: async () => ({}) });
  await loadHealth();
  const r13Warn = getEl("db-status-chip").classList.contains("warn");
  const r13Text = getEl("db-status-text").textContent;

  // R14: runAudit clears stale exp-path-msg
  getEl("exp-path-msg").hidden = false;
  getEl("exp-path-msg").textContent = "已儲存：old.html";
  getEl("bom-use-path").checked = true;
  getEl("path-bom").value = "";
  getEl("path-tp").value = "";
  await runAudit();
  const r14Hidden = getEl("exp-path-msg").hidden;
  const r14Text = getEl("exp-path-msg").textContent;

  // R15: btn-reload-db clears stale activeCategory missing from refreshed facets
  state.activeCategory = "舊分類";
  state.facets = { categories: ["舊分類"] };
  fetchImpl = async (url) => {
    if (String(url).startsWith("/api/reload")) return { ok: true, status: 200, json: async () => ({ source: "xlsx" }) };
    if (String(url).startsWith("/api/health")) return { ok: true, status: 200, json: async () => ({ version: "1", source: "xlsx", checklist_count: 1 }) };
    return { ok: true, status: 200, json: async () => ({ items: [], facets: { categories: ["金屬", "塑膠橡膠"] } }) };
  };
  await getEl("btn-reload-db").getListener("click")();
  const r15ActiveCat = state.activeCategory;

  console.log(JSON.stringify({ r8PayloadName, r8SyncedInput, r13Warn, r13Text, r14Hidden, r14Text, r15ActiveCat }));
})().catch((e) => { console.error(e); process.exit(1); });
"""
        proc = subprocess.run(
            [node_bin, "-e", probe, str(js_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=False,
        )
        self.assertEqual(proc.returncode, 0, f"node failed:\n{proc.stderr}")
        out = json.loads(proc.stdout.strip())
        self.assertEqual(out["r8PayloadName"], "ProjectAlpha")
        self.assertEqual(out["r8SyncedInput"], "ProjectAlpha")
        self.assertTrue(out["r13Warn"])
        self.assertEqual(out["r13Text"], "連線異常")
        self.assertTrue(out["r14Hidden"])
        self.assertEqual(out["r14Text"], "")
        self.assertEqual(out["r15ActiveCat"], "")

    # R11: Mixed workbook (BOM sheet first, test-plan-like sheet second) keeps kind == "bom"
    def test_r11_mixed_workbook_keeps_bom_kind(self) -> None:
        wb = openpyxl.Workbook()
        ws_bom = wb.active
        ws_bom.title = "ME BOM"
        ws_bom.append(["Part Number", "Part Name", "Material", "Finish", "Type"])
        ws_bom.append(["PN-1", "Top Cover", "ABS", "Texture", "Plastic"])

        ws_tp = wb.create_sheet("Rel Matrix")
        ws_tp.append(["", "", "", "Reliability Test Items", "", "", ""])
        ws_tp.merge_cells("D1:G1")
        ws_tp.append(["Part Number", "Part Name", "Material", "Drop Test", "Salt Spray", "Thermal Shock", "UV Test"])
        ws_tp.append(["PN-1", "Top Cover", "ABS", "V", "V", "", "V"])

        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "mixed.xlsx"
            wb.save(p)
            parsed = parse_workbook(p)
        self.assertEqual(parsed["kind"], "bom")

    # R16: CLI emits warning in JSON output and stderr when repo.warning is set
    def test_r16_cli_includes_repo_warning_in_json_and_stderr(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            bom_p = Path(td) / "bom.xlsx"
            bom_p.write_bytes(b"stub")
            out_json = Path(td) / "out.json"
            args = argparse.Namespace(
                analyze=str(bom_p), test_plan=None, project_name="P",
                out_html=None, out_xlsx=None, out_csv=None, out_json=str(out_json),
            )
            fake_state = mock.MagicMock()
            fake_state.repo = mock.MagicMock(items=self.repo.items, warning="Fallback cache active")
            fake_state.parse_workbook = lambda _p: {
                "kind": "bom", "file_name": "bom.xlsx", "sheets_parsed": ["BOM"],
                "parts": [], "project_planned_tests": [], "has_per_part_marks": False,
            }
            fake_state.analyze_project = analyze_project
            fake_state.validate_export_path = lambda p: Path(p).resolve()
            fake_state.UnsupportedWorkbookError = RuntimeError

            stdout_buf, stderr_buf = io.StringIO(), io.StringIO()
            with (
                mock.patch.object(wb_app, "WorkbenchState", return_value=fake_state),
                mock.patch("sys.stdout", stdout_buf),
                mock.patch("sys.stderr", stderr_buf),
            ):
                rc = wb_app._run_batch_cli(args)
            self.assertEqual(rc, 0)
            payload = json.loads(stdout_buf.getvalue())
            self.assertEqual(payload.get("warning"), "Fallback cache active")
            self.assertIn("Fallback cache active", stderr_buf.getvalue())

    # R17: HTML KPI cards and XLSX 專案摘要 include info_risk_count
    def test_r17_reports_include_info_risk_count(self) -> None:
        result = {
            "project_summary": {
                "project_name": "InfoProj",
                "high_risk_count": 1,
                "medium_risk_count": 2,
                "info_risk_count": 7,
                "matched_checklist_count": 10,
                "test_gap_count": 0,
                "pending_ce_risk_count": 0,
                "unique_parts_evaluated": 3,
                "total_parts": 3,
            },
            "risks": [],
        }
        html_text = export_html(result, project_name="InfoProj", out_path=None).decode("utf-8")
        self.assertIn("Info", html_text)
        self.assertIn(">7<", html_text)

        x_bytes = export_xlsx(result, project_name="InfoProj", out_path=None)
        wb = openpyxl.load_workbook(io.BytesIO(x_bytes))
        ws_sum = wb["專案摘要"]
        rows = {ws_sum.cell(r, 1).value: ws_sum.cell(r, 2).value for r in range(2, ws_sum.max_row + 1)}
        info_keys = [k for k in rows if isinstance(k, str) and "Info" in k]
        self.assertTrue(info_keys, f"No Info summary row found in {list(rows)}")
        self.assertEqual(rows[info_keys[0]], 7)

    # R18: APP_VERSION frozen _MEIPASS fallback, /web/* Cache-Control: no-store, no bom_source_path on TP-only
    def test_r18_app_version_cache_control_and_tp_only_no_bom_source(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fake_meipass = Path(td)
            (fake_meipass / "VERSION").write_text("9.9.9\n", encoding="utf-8")
            with mock.patch.object(wb_app.sys, "frozen", True, create=True), mock.patch.object(
                wb_app.sys, "_MEIPASS", str(fake_meipass), create=True
            ):
                self.assertEqual(wb_app._read_app_version(), "9.9.9")

        state = wb_app.WorkbenchState()
        server, port, _thread = wb_app.start_http_server(port=0, state=state)
        try:
            with urlopen(f"http://127.0.0.1:{port}/web/app.js", timeout=10) as resp:
                self.assertEqual(resp.headers.get("Cache-Control"), "no-store")
        finally:
            server.shutdown()
            server.server_close()
            state.cleanup_temp_uploads()

    def test_r18_api_analyze_tp_only_does_not_pass_bom_source_path(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Rel Test Plan"
        ws.append(["", "", "", "Reliability Test Items", "", "", ""])
        ws.merge_cells("D1:G1")
        ws.append(["Part Number", "Part Name", "Material", "Drop Test", "Salt Spray", "Thermal Shock", "UV Test"])
        ws.append(["TP-1", "Cover", "ABS", "V", "", "V", ""])

        state = wb_app.WorkbenchState()
        server, port, _thread = wb_app.start_http_server(port=0, state=state)
        try:
            with tempfile.TemporaryDirectory() as td:
                tp_file = Path(td) / "tp_only.xlsx"
                wb.save(tp_file)
                captured = {}
                orig_cache = state.cache_analysis

                def spy_cache(res, bom_source_path=None, temp_dir=None):
                    captured["bom_source_path"] = bom_source_path
                    captured["temp_dir"] = temp_dir
                    return orig_cache(res, bom_source_path=bom_source_path, temp_dir=temp_dir)

                body = json.dumps({"bom_path": str(tp_file)}).encode("utf-8")
                from urllib.request import Request

                req = Request(
                    f"http://127.0.0.1:{port}/api/analyze",
                    data=body,
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with mock.patch.object(state, "cache_analysis", side_effect=spy_cache):
                    with urlopen(req, timeout=10) as resp:
                        self.assertEqual(resp.status, 200)
                self.assertIsNone(captured["bom_source_path"])
        finally:
            server.shutdown()
            server.server_close()
            state.cleanup_temp_uploads()

    # R19: standalone SE does not trigger 1-32 low-carbon steel; SECC/SECD/SECE still do; unused helper removed
    def test_r19_se_narrowing_and_unused_helper_removed(self) -> None:
        se_false = dict(
            part_name="Bracket", part_type="Metal", material_spec="SE Special Edition Alloy",
            finish_process="Ni-plated", color="", cosmetic_part="N",
        )
        ok_false, *_ = _match_part_to_item(se_false, _detect_part_categories(se_false), self.by_sn["1-32"])
        self.assertFalse(ok_false)

        for mat in ("SECC T1.0", "SECD T1.2", "SECE T0.8"):
            with self.subTest(mat=mat):
                p = dict(
                    part_name="Bracket", part_type="Metal", material_spec=mat,
                    finish_process="Ni-plated", color="", cosmetic_part="N",
                )
                ok_true, *_ = _match_part_to_item(p, _detect_part_categories(p), self.by_sn["1-32"])
                self.assertTrue(ok_true)

        self.assertFalse(hasattr(wb_app, "_resolve_analyze_inputs"))


if __name__ == "__main__":
    unittest.main()
