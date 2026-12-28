"""Regression tests for approved Scheme A fixes (P2-P6)."""

import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import ce_excel
import ce_toolbox


class _FakeRange:
    def __init__(self, value):
        self.value = value

    def options(self, ndim=1):
        return self


class _FakeSheet:
    def __init__(self, name, rows, *, visible=-1, used_last_row=None):
        self.name = name
        self._rows = rows
        self._used_last_row = used_last_row if used_last_row is not None else len(rows)
        self.deleted = False
        self.api = SimpleNamespace(Visible=visible)
        self.cells_written = {}

        last_col = max((len(r) for r in rows), default=1)
        self.used_range = SimpleNamespace(last_cell=SimpleNamespace(row=self._used_last_row, column=last_col))

    def range(self, addr_or_cell, col=None):
        if isinstance(addr_or_cell, str):
            return _FakeRange(self._rows)
        if isinstance(addr_or_cell, tuple) and col is None:
            r, c = addr_or_cell
            rng = MagicMock()
            rng.value = None

            def _record(val):
                self.cells_written[(r, c)] = val

            type(rng).value = property(lambda _: self.cells_written.get((r, c)), lambda _, v: _record(v))
            return rng
        if isinstance(addr_or_cell, tuple) and isinstance(col, tuple):
            r1, c1 = addr_or_cell
            r2, c2 = col
            vals = []
            for r in range(r1 - 1, r2):
                row = self._rows[r] if r < len(self._rows) else []
                vals.append([row[c] if c < len(row) else None for c in range(c1 - 1, c2)])
            if r1 == r2:
                return _FakeRange(vals[0] if vals else [])
            return _FakeRange(vals)
        return _FakeRange([])

    def delete(self):
        self.deleted = True


class _FakeSheets:
    def __init__(self, sheets):
        self._sheets = list(sheets)
        self._by_name = {s.name: s for s in self._sheets}

    def __iter__(self):
        return iter(self._sheets)

    def __getitem__(self, key):
        if isinstance(key, str):
            return self._by_name[key]
        return self._sheets[key]


class _FakeWorkbook:
    def __init__(self, name, sheets):
        self.name = name
        self.sheets = _FakeSheets(sheets)
        self.saved = []
        self.closed = False
        self.api = SimpleNamespace(Names=SimpleNamespace(Count=0))

    def save(self, path=None):
        self.saved.append(path)

    def close(self):
        self.closed = True


class _FakeApp:
    def __init__(self, books_by_path):
        self._books_by_path = books_by_path
        self.display_alerts = True
        self.screen_updating = True
        self.calculation = "automatic"
        self.api = SimpleNamespace(DisplayAlerts=True)
        self.books = SimpleNamespace(open=self._open)

    def _open(self, path, update_links=False):
        return self._books_by_path[os.path.abspath(path)]

    def quit(self):
        pass


class _FakeMatcher:
    def __init__(self, mapping):
        self._mapping = mapping
        self.all_valid_rows = set(mapping.values())
        self.last_match_info = {"type": "EXACT", "ratio": 1.0}

    def match_item(self, test_str="", id_str=""):
        return self._mapping.get(test_str) or self._mapping.get(id_str)


class TestDefinedNamesCleanupP6(unittest.TestCase):
    def _make_name(self, name_str, refers_to="=Sheet1!$A$1"):
        n = MagicMock()
        n.Name = name_str
        n.RefersTo = refers_to
        return n

    def test_keeps_legitimate_names_and_removes_conflicts_and_broken_refs(self):
        keep = [
            self._make_name("MyDatabase"),
            self._make_name("Sort_Key"),
            self._make_name("FilterCriteria"),
            self._make_name("DataExtract"),
            self._make_name("Price_Dist"),
            self._make_name("Color_Fill"),
            self._make_name("Sheet1!_xlnm.Print_Area"),
            self._make_name("_xlnm.Print_Titles"),
            self._make_name("_xlnm._FilterDatabase"),
        ]
        remove = [
            self._make_name("BrokenName", "=Sheet1!#REF!"),
            self._make_name("Criteria"),
            self._make_name("Sheet1!Criteria"),
            self._make_name("Database"),
            self._make_name("Extract"),
            self._make_name(r"\a"),
            self._make_name("Sheet1!_Key"),
            self._make_name("_Table1"),
            self._make_name("_Dist"),
            self._make_name("_Fill"),
            self._make_name("_xlnm.Criteria"),
            self._make_name("'Sheet 1'!_xlnm.Database"),
            self._make_name("_xlnm.Extract"),
        ]
        all_names = keep + remove

        class _NamesCollection:
            Count = len(all_names)

            def __iter__(self):
                return iter(all_names)

        wb = SimpleNamespace(name="test.xlsx", api=SimpleNamespace(Names=_NamesCollection()))
        deleted = ce_excel.clean_defined_names(wb)

        self.assertEqual(deleted, len(remove))
        for item in keep:
            item.Delete.assert_not_called()
        for item in remove:
            item.Delete.assert_called_once()

    def test_propagates_names_read_error(self):
        class _BrokenApi:
            @property
            def Names(self):
                raise RuntimeError("COM Names access denied")

        wb = SimpleNamespace(name="broken.xlsx", api=_BrokenApi())
        with self.assertRaises(RuntimeError) as ctx:
            ce_excel.clean_defined_names(wb)
        self.assertIn("Names access denied", str(ctx.exception))

    def test_logic_skips_save_when_zero_deleted_and_saves_when_positive(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.abspath(str(Path(tmp) / "plan.xlsx"))
            wb = _FakeWorkbook("plan.xlsx", [])
            fake_app = _FakeApp({path: wb})

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "clean_defined_names", return_value=0),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
            ):
                ce_toolbox.clean_defined_names_logic(path)
            self.assertEqual(wb.saved, [])

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "clean_defined_names", return_value=2),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
            ):
                ce_toolbox.clean_defined_names_logic(path)
            self.assertEqual(len(wb.saved), 1)


class TestGroupingAbortsBeforeDeleteP3(unittest.TestCase):
    def test_aborts_without_deleting_groups_when_sheet_configs_empty(self):
        with tempfile.TemporaryDirectory() as tmp:
            tp_path = os.path.abspath(str(Path(tmp) / "HDT1 Test Plan.xlsx"))
            template = _FakeSheet("測試項目列表 (all items)", [["No", "Code", "Item"]])
            data = _FakeSheet("Parts", [["ColA", "ColB"], [1, 2]])
            old_group = _FakeSheet("Group 1", [["Old"]])
            wb = _FakeWorkbook("tp.xlsx", [template, data, old_group])
            fake_app = _FakeApp({tp_path: wb})

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "clean_defined_names", return_value=0),
                patch.object(ce_toolbox, "last_used_row", return_value=2),
                patch.object(ce_toolbox, "_index_test_items", return_value=_FakeMatcher({"Drop": 5})),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
            ):
                with self.assertRaises(ValueError):
                    ce_toolbox.generate_test_grouping_logic(tp_path)

            self.assertFalse(old_group.deleted)
            self.assertEqual(wb.saved, [])

    def test_aborts_without_deleting_groups_when_groups_empty(self):
        with tempfile.TemporaryDirectory() as tmp:
            tp_path = os.path.abspath(str(Path(tmp) / "HDT1 Test Plan.xlsx"))
            template = _FakeSheet("測試項目列表 (all items)", [["No", "Code", "Item"]])
            data = _FakeSheet(
                "Parts",
                [
                    [None, None, "T1"],
                    ["Part No.", "Drawing", "Drop"],
                    ["PN-001", "DWG-1", "N/A"],
                ],
            )
            old_group = _FakeSheet("Group 1", [["Old"]])
            wb = _FakeWorkbook("tp.xlsx", [template, data, old_group])
            fake_app = _FakeApp({tp_path: wb})

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "clean_defined_names", return_value=0),
                patch.object(ce_toolbox, "last_used_row", return_value=3),
                patch.object(ce_toolbox, "_index_test_items", return_value=_FakeMatcher({"Drop": 5, "T1": 5})),
                patch.object(ce_toolbox, "get_clean_text", side_effect=lambda cell, value=None: str(value or "")),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
            ):
                with self.assertRaises(ValueError):
                    ce_toolbox.generate_test_grouping_logic(tp_path)

            self.assertFalse(old_group.deleted)
            self.assertEqual(wb.saved, [])


class TestDwsToTestPlanFixesP2P4P5(unittest.TestCase):
    def test_p2_aborts_before_deleting_groups_when_no_groups(self):
        with tempfile.TemporaryDirectory() as tmp:
            dws_path = os.path.abspath(str(Path(tmp) / "DWS.xlsx"))
            tp_path = os.path.abspath(str(Path(tmp) / "TP.xlsx"))
            dws_sheet = _FakeSheet(
                "Tests",
                [
                    ["Part Name", "Test Item"],
                    ["Main Housing", "Unknown Test"],
                ],
            )
            tp_template = _FakeSheet("測試項目列表", [["No", "Code", "Item"]])
            old_group = _FakeSheet("Group 1", [["Old"]])
            wb_dws = _FakeWorkbook("dws.xlsx", [dws_sheet])
            wb_tp = _FakeWorkbook("tp.xlsx", [tp_template, old_group])
            fake_app = _FakeApp({dws_path: wb_dws, tp_path: wb_tp})

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "_index_test_items", return_value=_FakeMatcher({"Drop Test": 5})),
                patch.object(ce_toolbox, "read_column", side_effect=lambda s, c, st, en: [s._rows[r - 1][c - 1] for r in range(st, en + 1)]),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
            ):
                with self.assertRaises(ValueError):
                    ce_toolbox.dws_to_test_plan_logic(dws_path, tp_path)

            self.assertFalse(old_group.deleted)
            self.assertEqual(wb_tp.saved, [])

    def test_p4_skips_header_only_sheet_and_ignores_one_char_substring_match(self):
        with tempfile.TemporaryDirectory() as tmp:
            dws_path = os.path.abspath(str(Path(tmp) / "DWS.xlsx"))
            tp_path = os.path.abspath(str(Path(tmp) / "TP.xlsx"))
            dws_sheet = _FakeSheet(
                "Tests",
                [
                    ["Part Name", "Test Item"],
                    ["Main Housing", "Drop Test"],
                ],
            )
            tp_template = _FakeSheet("測試項目列表", [["No", "Code", "Item"]])
            header_only_bom = _FakeSheet(
                "EmptyBOM",
                [["Part Name", "測項分頁"]],
                used_last_row=1,
            )
            bom_sheet = _FakeSheet(
                "BOM",
                [
                    ["Part Name", "測項分頁"],
                    ["a", None],
                    ["Main Housing", None],
                ],
                used_last_row=3,
            )
            wb_dws = _FakeWorkbook("dws.xlsx", [dws_sheet])
            wb_tp = _FakeWorkbook("tp.xlsx", [tp_template, header_only_bom, bom_sheet])
            fake_app = _FakeApp({dws_path: wb_dws, tp_path: wb_tp})

            read_calls = []

            def fake_read_column(s, c, st, en):
                read_calls.append((s.name, c, st, en))
                return [s._rows[r - 1][c - 1] for r in range(st, en + 1)]

            new_group = _FakeSheet("Group 1", [])
            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "_index_test_items", return_value=_FakeMatcher({"Drop Test": 5})),
                patch.object(ce_toolbox, "read_column", side_effect=fake_read_column),
                patch.object(ce_toolbox, "_copy_test_group", return_value=new_group),
                patch.object(ce_toolbox, "write_to_textbox", lambda *a, **k: None),
                patch.object(ce_toolbox, "add_sheet_hyperlink", lambda *a, **k: None),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
            ):
                result = ce_toolbox.dws_to_test_plan_logic(dws_path, tp_path)

            self.assertTrue(result)
            # Header-only BOM must never call read_column with end < start
            self.assertFalse(any(name == "EmptyBOM" for name, *_ in read_calls))
            # 1-char "a" must not be hijacked by "Main Housing"
            self.assertNotIn((2, 2), bom_sheet.cells_written)
            # Exact match "Main Housing" must be linked
            self.assertEqual(bom_sheet.cells_written.get((3, 2)), "Group 1")

    def test_p5_does_not_pair_header_columns_across_different_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            dws_path = os.path.abspath(str(Path(tmp) / "DWS.xlsx"))
            tp_path = os.path.abspath(str(Path(tmp) / "TP.xlsx"))
            dws_sheet = _FakeSheet(
                "Tests",
                [
                    ["Part Name", "Test Item"],
                    ["Main Housing", "Drop Test"],
                ],
            )
            tp_template = _FakeSheet("測試項目列表", [["No", "Code", "Item"]])
            split_header_bom = _FakeSheet(
                "SplitBOM",
                [
                    ["Part Name: Foo", "Note"],
                    ["Other", "Text"],
                    ["ColA", "測項分頁"],
                    ["Main Housing", None],
                ],
                used_last_row=4,
            )
            wb_dws = _FakeWorkbook("dws.xlsx", [dws_sheet])
            wb_tp = _FakeWorkbook("tp.xlsx", [tp_template, split_header_bom])
            fake_app = _FakeApp({dws_path: wb_dws, tp_path: wb_tp})

            read_calls = []

            def fake_read_column(s, c, st, en):
                read_calls.append((s.name, c, st, en))
                return [s._rows[r - 1][c - 1] for r in range(st, en + 1)]

            new_group = _FakeSheet("Group 1", [])
            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "_index_test_items", return_value=_FakeMatcher({"Drop Test": 5})),
                patch.object(ce_toolbox, "read_column", side_effect=fake_read_column),
                patch.object(ce_toolbox, "_copy_test_group", return_value=new_group),
                patch.object(ce_toolbox, "write_to_textbox", lambda *a, **k: None),
                patch.object(ce_toolbox, "add_sheet_hyperlink", lambda *a, **k: None),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
            ):
                ce_toolbox.dws_to_test_plan_logic(dws_path, tp_path)

            self.assertFalse(any(name == "SplitBOM" for name, *_ in read_calls))
            self.assertEqual(split_header_bom.cells_written, {})


if __name__ == "__main__":
    unittest.main()
