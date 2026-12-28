"""Regression tests for supplier split Excel COM preconditions and failure honesty."""

import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import ce_excel
import ce_toolbox


class _FakeRange:
    def __init__(self, data):
        self._data = data
        self.value = data

    def options(self, ndim=1):
        return self


class _FakeSheet:
    def __init__(self, name, rows):
        self.name = name
        self._rows = rows
        self.deleted = False
        self.api = type("Api", (), {"Visible": -1, "Rows": None})()
        self.shapes = []

    def range(self, addr_or_row, col=None):
        if isinstance(addr_or_row, str) and addr_or_row == "A1:BZ14":
            return _FakeRange(self._rows[:14])
        if isinstance(addr_or_row, tuple) and isinstance(col, tuple):
            r1, c1 = addr_or_row
            r2, c2 = col
            vals = []
            for r in range(r1 - 1, r2):
                row = self._rows[r] if r < len(self._rows) else []
                vals.append(row[c1 - 1] if c1 - 1 < len(row) else None)
            return _FakeRange(vals)
        return _FakeRange([])

    def delete(self):
        self.deleted = True


class _FakeSheets:
    """Supports both iteration and name indexing like xlwings Sheets."""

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
    def __init__(self, path, app, sheets_data, fail_save_vendors=()):
        self.path = path
        self._app = app
        self.sheets = _FakeSheets([_FakeSheet(name, rows) for name, rows in sheets_data.items()])
        self.closed = False
        self.saved = False
        self._fail_save_vendors = fail_save_vendors

    def close(self):
        if not self.closed:
            self.closed = True
            if self in self._app.open_books:
                self._app.open_books.remove(self)

    def save(self):
        for vendor in self._fail_save_vendors:
            if vendor in os.path.basename(self.path):
                raise RuntimeError(f"disk error saving {vendor}")
        self.saved = True


class _FakeBooks:
    def __init__(self, app, sheets_data, fail_open_vendors=(), fail_save_vendors=()):
        self._app = app
        self._sheets_data = sheets_data
        self._fail_open_vendors = fail_open_vendors
        self._fail_save_vendors = fail_save_vendors

    def open(self, path, update_links=False):
        for vendor in self._fail_open_vendors:
            if vendor in os.path.basename(path):
                raise RuntimeError(f"cannot open {vendor}")
        wb = _FakeWorkbook(path, self._app, self._sheets_data, self._fail_save_vendors)
        self._app.open_books.append(wb)
        return wb


class _FakeExcelApp:
    """Enforces Excel COM precondition: Calculation fails when 0 workbooks are open."""

    def __init__(self, sheets_data, fail_open_vendors=(), fail_save_vendors=()):
        self.open_books = []
        self.books = _FakeBooks(self, sheets_data, fail_open_vendors, fail_save_vendors)
        self.display_alerts = True
        self.screen_updating = True
        self._calculation = "automatic"
        self.api = type("AppApi", (), {"DisplayAlerts": True})()
        self.calculation_errors = []
        self.created_books = []
        self.quit_called = False

        orig_open = self.books.open

        def tracked_open(path, update_links=False):
            wb = orig_open(path, update_links=update_links)
            self.created_books.append(wb)
            return wb

        self.books.open = tracked_open

    @property
    def calculation(self):
        return self._calculation

    @calculation.setter
    def calculation(self, value):
        if not self.open_books:
            err = RuntimeError(
                "(-2147352567, '發生例外狀況。', (0, 'Microsoft Excel', "
                "'無法設定種類 Application 的 Calculation 屬性', 'xlmain11.chm', 0, -2146827284), None)"
            )
            self.calculation_errors.append((value, err))
            raise err
        self._calculation = value

    def quit(self):
        self.quit_called = True


def _sample_sheets():
    return {
        "#Cover": [["Project"]],
        "Items": [
            ["No", "Part", "Vendor"],
            [1, "Part A", "DP"],
            [2, "Part B", "GC"],
            [3, "Part C", "SM"],
        ],
    }


class TestSupplierSplitRobustness(unittest.TestCase):
    def _run_split(
        self,
        tmp,
        *,
        fail_open_vendors=(),
        fail_save_vendors=(),
        delete_return_override=None,
    ):
        src = Path(tmp) / "HDT659 Test Plan.xlsx"
        src.write_bytes(b"source-test-plan")
        fake_app = _FakeExcelApp(
            _sample_sheets(),
            fail_open_vendors=fail_open_vendors,
            fail_save_vendors=fail_save_vendors,
        )

        def fake_delete(ws, rows):
            if delete_return_override is not None:
                return delete_return_override(ws, rows)
            return list(rows)

        logs = []
        delete_calls = []
        self._last_fake_app = fake_app
        with (
            patch.object(ce_toolbox.xw, "App", return_value=fake_app),
            patch.object(ce_toolbox, "last_used_row", return_value=4),
            patch.object(ce_toolbox, "_row_hidden", return_value=False),
            patch.object(ce_toolbox, "_row_geometry", return_value=([], {})),
            patch.object(ce_toolbox, "_shape_rows", return_value={}),
            patch.object(
                ce_toolbox,
                "batch_delete_rows",
                side_effect=lambda ws, rows: (delete_calls.append((ws.name, list(rows))), fake_delete(ws, rows))[1],
            ),
            patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: logs.append((p, m))),
            patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
        ):
            output_dir = ce_toolbox.planned_output("split", str(src))
            result = ce_toolbox.split_by_supplier_logic(str(src))
            return result, output_dir, fake_app, delete_calls

    def test_succeeds_when_excel_forbids_calculation_with_zero_books(self):
        with tempfile.TemporaryDirectory() as tmp:
            result, output_dir, fake_app, delete_calls = self._run_split(tmp)
            self.assertEqual(result, output_dir)
            self.assertEqual(fake_app.calculation_errors, [])
            self.assertEqual(
                delete_calls,
                [("Items", [3, 4]), ("Items", [2, 4]), ("Items", [2, 3])],
            )
            for vendor in ("DP", "GC", "SM"):
                self.assertTrue((Path(output_dir) / f"HDT659 Test Plan_{vendor}.xlsx").is_file())
            self.assertTrue(all(wb.closed for wb in fake_app.created_books))

    def test_all_open_failures_raise_and_leave_no_unfiltered_copies(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "HDT659 Test Plan.xlsx"
            output_dir = ce_toolbox.planned_output("split", str(src))
            with self.assertRaises(RuntimeError):
                self._run_split(tmp, fail_open_vendors=("DP", "GC", "SM"))
            leftovers = list(Path(output_dir).glob("*.xlsx")) if Path(output_dir).exists() else []
            self.assertEqual(leftovers, [])

    def test_partial_save_failure_closes_workbook_removes_file_and_raises(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "HDT659 Test Plan.xlsx"
            output_dir = ce_toolbox.planned_output("split", str(src))
            with self.assertRaises(RuntimeError) as ctx:
                self._run_split(tmp, fail_save_vendors=("GC",))
            self.assertIn("GC", str(ctx.exception))
            self.assertTrue(all(wb.closed for wb in self._last_fake_app.created_books))
            self.assertTrue((Path(output_dir) / "HDT659 Test Plan_DP.xlsx").is_file())
            self.assertFalse((Path(output_dir) / "HDT659 Test Plan_GC.xlsx").exists())
            self.assertTrue((Path(output_dir) / "HDT659 Test Plan_SM.xlsx").is_file())

    def test_incomplete_row_delete_fails_vendor_and_removes_leaked_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "HDT659 Test Plan.xlsx"
            output_dir = ce_toolbox.planned_output("split", str(src))
            with self.assertRaises(RuntimeError) as ctx:
                self._run_split(
                    tmp,
                    delete_return_override=lambda ws, rows: rows[:-1] if rows else [],
                )
            self.assertIn("DP", str(ctx.exception))
            self.assertTrue(all(wb.closed for wb in self._last_fake_app.created_books))
            leftovers = list(Path(output_dir).glob("*.xlsx")) if Path(output_dir).exists() else []
            self.assertEqual(leftovers, [])

    def test_close_excel_restores_calculation_before_closing_books(self):
        fake_app = _FakeExcelApp(_sample_sheets())
        wb = fake_app.books.open("dummy.xlsx")
        fake_app.calculation = "manual"
        ce_excel.close_excel(fake_app, wb, restore=("screen_updating", "calculation", "alerts"))
        self.assertTrue(wb.closed)
        self.assertEqual(fake_app.calculation, "automatic")
        self.assertEqual(fake_app.calculation_errors, [])
        self.assertTrue(fake_app.quit_called)

    def test_close_excel_skips_calculation_when_no_books_open(self):
        fake_app = _FakeExcelApp(_sample_sheets())
        ce_excel.close_excel(fake_app, None, restore=("screen_updating", "calculation", "alerts"))
        self.assertEqual(fake_app.calculation_errors, [])
        self.assertTrue(fake_app.quit_called)

    def test_unrelated_sheet_delete_failure_fails_vendor_and_removes_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "HDT659 Test Plan.xlsx"
            src.write_bytes(b"source-test-plan")
            output_dir = ce_toolbox.planned_output("split", str(src))
            sheets_data = {
                **_sample_sheets(),
                "OtherVendorSecret": [["Confidential"]],
            }
            fake_app = _FakeExcelApp(sheets_data)
            orig_open = fake_app.books.open

            def open_with_undeletable_sheet(path, update_links=False):
                wb = orig_open(path, update_links=update_links)
                if os.path.basename(path).endswith("_GC.xlsx"):
                    def boom():
                        raise RuntimeError("sheet protected")
                    wb.sheets["OtherVendorSecret"].delete = boom
                return wb

            fake_app.books.open = open_with_undeletable_sheet

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "last_used_row", return_value=4),
                patch.object(ce_toolbox, "_row_hidden", return_value=False),
                patch.object(ce_toolbox, "_row_geometry", return_value=([], {})),
                patch.object(ce_toolbox, "_shape_rows", return_value={}),
                patch.object(ce_toolbox, "batch_delete_rows", side_effect=lambda ws, rows: list(rows)),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
            ):
                with self.assertRaises(RuntimeError) as ctx:
                    ce_toolbox.split_by_supplier_logic(str(src))

            self.assertIn("GC", str(ctx.exception))
            self.assertTrue(all(wb.closed for wb in fake_app.created_books))
            self.assertTrue((Path(output_dir) / "HDT659 Test Plan_DP.xlsx").is_file())
            self.assertFalse((Path(output_dir) / "HDT659 Test Plan_GC.xlsx").exists())
            self.assertTrue((Path(output_dir) / "HDT659 Test Plan_SM.xlsx").is_file())


if __name__ == "__main__":
    unittest.main()
