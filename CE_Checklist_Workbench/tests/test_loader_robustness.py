"""Regression tests for ChecklistRepo loader robustness (diagnosed 2026-12-24)."""

from __future__ import annotations

import ast
import json
import shutil
import tempfile
import unittest
from pathlib import Path

import openpyxl

from CE_Checklist_Workbench.core.checklist_repo import (
    DEFAULT_ASSETS_DIR,
    DEFAULT_JSON_PATH,
    DEFAULT_SSOT_XLSX,
    ChecklistRepo,
)

WORKBENCH_DIR = Path(__file__).resolve().parents[1]


class TestLoaderRobustness(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.cache = self.tmp / "checklist.json"
        shutil.copy(DEFAULT_JSON_PATH, self.cache)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _repo(self, xlsx: Path) -> ChecklistRepo:
        return ChecklistRepo(xlsx, self.cache, DEFAULT_ASSETS_DIR)

    def _edited_copy(self, name: str, mutate) -> Path:
        wb = openpyxl.load_workbook(DEFAULT_SSOT_XLSX)
        mutate(wb["Checklist_DB"])
        out = self.tmp / name
        wb.save(out)
        return out

    def test_corrupt_or_empty_xlsx_falls_back_to_json_cache(self) -> None:
        # Excel mid-save / sync-client partial file must not crash the app at startup
        truncated = self.tmp / "truncated.xlsx"
        truncated.write_bytes(DEFAULT_SSOT_XLSX.read_bytes()[:5000])
        empty = self.tmp / "empty.xlsx"
        empty.write_bytes(b"")
        for bad in (truncated, empty):
            with self.subTest(file=bad.name):
                repo = self._repo(bad)
                status = repo.load()
                self.assertEqual(status["source"], "json_fallback")
                self.assertEqual(status["count"], 119)
                self.assertTrue(status["warning"])

    def test_duplicate_sn_is_deduped_with_warning(self) -> None:
        def dup(ws) -> None:
            ws.cell(3, 1).value = ws.cell(2, 1).value  # row 3 duplicates 1-1

        repo = self._repo(self._edited_copy("dup.xlsx", dup))
        status = repo.load()
        sns = [it["sn"] for it in repo.items]
        self.assertEqual(len(sns), len(set(sns)), "SN must be unique after load")
        self.assertEqual(sns.count("1-1"), 1)
        self.assertIn("1-1", status["warning"], "duplicate SN must be surfaced to the user")

    def test_severity_is_case_and_space_insensitive(self) -> None:
        def sev(ws) -> None:
            ws.cell(2, 13).value = "high"
            ws.cell(3, 13).value = " INFO "
            ws.cell(4, 13).value = "medium"

        repo = self._repo(self._edited_copy("sev.xlsx", sev))
        repo.load()
        got = [repo.items[i]["default_severity"] for i in range(3)]
        self.assertEqual(got, ["High", "Info", "Medium"])


class TestNoUndefinedNames(unittest.TestCase):
    def test_build_ssot_script_has_no_undefined_pending_sheet_name(self) -> None:
        src = (WORKBENCH_DIR / "scripts" / "build_ssot_checklist.py").read_text(encoding="utf-8")
        tree = ast.parse(src)
        assigned = {
            t.id
            for n in ast.walk(tree)
            if isinstance(n, ast.Assign)
            for t in n.targets
            if isinstance(t, ast.Name)
        }
        imported = {a.asname or a.name for n in ast.walk(tree) if isinstance(n, ast.ImportFrom) for a in n.names}
        used = {n.id for n in ast.walk(tree) if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load)}
        if "PENDING_SHEET_NAME" in used:
            self.assertTrue({"PENDING_SHEET_NAME"} & (assigned | imported), "PENDING_SHEET_NAME used but never defined")


if __name__ == "__main__":
    unittest.main()
