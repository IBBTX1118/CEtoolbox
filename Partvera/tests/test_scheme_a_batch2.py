"""Regression tests for approved Scheme A batch 2 fixes (P9-P12, P15-P17)."""

import os
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import ce_excel
import ce_toolbox


class TestBatch2ToolboxFixes(unittest.TestCase):
    def test_p9_dws_missing_template_raises_value_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            dws_path = os.path.abspath(str(Path(tmp) / "DWS.xlsx"))
            tp_path = os.path.abspath(str(Path(tmp) / "TP.xlsx"))
            wb_dws = SimpleNamespace(sheets=[], close=lambda: None)
            wb_tp = SimpleNamespace(sheets=[SimpleNamespace(name="Other")], close=lambda: None)
            books = {dws_path: wb_dws, tp_path: wb_tp}
            fake_app = SimpleNamespace(
                display_alerts=True,
                screen_updating=True,
                calculation="automatic",
                api=SimpleNamespace(DisplayAlerts=True),
                books=SimpleNamespace(open=lambda p, update_links=False: books[os.path.abspath(p)]),
                quit=lambda: None,
            )
            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
            ):
                with self.assertRaises(ValueError) as ctx:
                    ce_toolbox.dws_to_test_plan_logic(dws_path, tp_path)
            self.assertIn("測試項目列表", str(ctx.exception))

    def test_p9_grouping_missing_target_template_and_data_sheets_raise_value_error(self):
        with patch.object(ce_toolbox, "select_target_file", return_value=None):
            with self.assertRaises(ValueError):
                ce_toolbox.generate_test_grouping_logic(None)

        with tempfile.TemporaryDirectory() as tmp:
            tp_path = os.path.abspath(str(Path(tmp) / "HDT1 Test Plan.xlsx"))

            class _SheetList:
                def __init__(self, items):
                    self._items = list(items)
                    self._map = {s.name: s for s in self._items}

                def __iter__(self):
                    return iter(self._items)

                def __getitem__(self, key):
                    return self._map[key] if isinstance(key, str) else self._items[key]

            wb_no_tpl = SimpleNamespace(sheets=_SheetList([SimpleNamespace(name="Random")]), close=lambda: None)
            wb_no_data = SimpleNamespace(
                sheets=_SheetList([SimpleNamespace(name="測試項目列表 (all items)", api=SimpleNamespace(Visible=-1))]),
                close=lambda: None,
            )

            for wb in (wb_no_tpl, wb_no_data):
                fake_app = SimpleNamespace(
                    display_alerts=True,
                    screen_updating=True,
                    calculation="automatic",
                    api=SimpleNamespace(DisplayAlerts=True),
                    books=SimpleNamespace(open=lambda p, update_links=False, _wb=wb: _wb),
                    quit=lambda: None,
                )
                with (
                    patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                    patch.object(ce_toolbox, "clean_defined_names", return_value=0),
                    patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                ):
                    with self.assertRaises(ValueError):
                        ce_toolbox.generate_test_grouping_logic(tp_path)

    def test_p11_bom_staging_uses_short_fixed_filename(self):
        import ce_bom

        with tempfile.TemporaryDirectory() as tmp:
            bom_path = Path(tmp) / "HDT123_VeryLongProjectName_BOM.xlsx"
            tpl_path = Path(tmp) / "HDT xxx Rel. Part Test Plan.xlsx"
            bom_path.write_bytes(b"bom")
            tpl_path.write_bytes(b"tpl")

            fake_plan = SimpleNamespace(
                signature="sig1",
                errors=[],
                rows=[SimpleNamespace(source=SimpleNamespace(name="Sheet1", fields=set(), header=1), row=2, highlighted_columns=set())],
            )
            opened_paths = []

            class _StopAfterOpen(RuntimeError):
                pass

            def fake_open(path, update_links=False):
                opened_paths.append(path)
                raise _StopAfterOpen("stop after staging open")

            fake_app = SimpleNamespace(
                display_alerts=True,
                screen_updating=True,
                calculation="automatic",
                api=SimpleNamespace(DisplayAlerts=True),
                books=SimpleNamespace(open=fake_open),
                quit=lambda: None,
            )

            with (
                patch.object(ce_toolbox, "analyze_bom", return_value=fake_plan),
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
            ):
                with self.assertRaises(_StopAfterOpen):
                    ce_toolbox.bom_to_test_plan_logic(str(bom_path), str(tpl_path), project_code="HDT123")

            self.assertEqual(len(opened_paths), 1)
            self.assertEqual(os.path.basename(opened_paths[0]), "plan.xlsx")

    def test_p15_resolve_bom_template_raises_if_explicit_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            shared = root / "templates"
            shared.mkdir()
            (shared / "HDT xxx Rel. Part Test Plan.xlsx").touch()
            missing = str(root / "deleted_template.xlsx")
            source = str(root / "QA123_BOM.xlsx")

            with patch.object(ce_toolbox, "BASE_PATH", str(root)):
                with self.assertRaises(FileNotFoundError):
                    ce_toolbox.resolve_bom_template(source, explicit=missing)

    def test_p17_split_phase2_passes_include_text_true_to_row_hidden(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "HDT659 Test Plan.xlsx"
            src.write_bytes(b"src")

            class _FakeRange:
                def __init__(self, val):
                    self.value = val

                def options(self, ndim=1):
                    return self

            class _FakeSheet:
                def __init__(self, name, rows):
                    self.name = name
                    self._rows = rows
                    self.api = SimpleNamespace(Visible=-1)

                def range(self, a, b=None):
                    if a == "A1:BZ14":
                        return _FakeRange(self._rows)
                    return _FakeRange([])

                def delete(self):
                    pass

            class _FakeSheets:
                def __init__(self, sheets):
                    self._sheets = list(sheets)
                    self._map = {s.name: s for s in self._sheets}

                def __iter__(self):
                    return iter(self._sheets)

                def __getitem__(self, key):
                    return self._map[key] if isinstance(key, str) else self._sheets[key]

            def _make_wb():
                wb = SimpleNamespace(
                    sheets=_FakeSheets([_FakeSheet("Items", [["No", "Vendor"], [1, "DP"]])]),
                    save=lambda: None,
                    close=lambda: None,
                )
                return wb

            fake_app = SimpleNamespace(
                display_alerts=True,
                screen_updating=True,
                calculation="automatic",
                api=SimpleNamespace(DisplayAlerts=True),
                books=SimpleNamespace(open=lambda p, update_links=False: _make_wb()),
                quit=lambda: None,
            )

            hidden_calls = []

            def fake_row_hidden(sheet, row, include_text=False):
                hidden_calls.append((row, include_text))
                return False

            with (
                patch.object(ce_toolbox.xw, "App", return_value=fake_app),
                patch.object(ce_toolbox, "last_used_row", return_value=2),
                patch.object(ce_toolbox, "_row_hidden", side_effect=fake_row_hidden),
                patch.object(ce_toolbox, "_row_geometry", return_value=([], {})),
                patch.object(ce_toolbox, "_shape_rows", return_value={}),
                patch.object(ce_toolbox, "batch_delete_rows", side_effect=lambda ws, rows: list(rows)),
                patch.object(ce_toolbox, "read_column", return_value=["DP"]),
                patch.object(ce_toolbox, "CURRENT_UI_CALLBACK", lambda p, m: None),
                patch.object(ce_toolbox, "report_progress", lambda *a, **k: None),
            ):
                ce_toolbox.split_by_supplier_logic(str(src))

            # Phase 1 and Phase 2 must both pass include_text=True
            self.assertEqual(len(hidden_calls), 2)
            self.assertTrue(all(flag is True for _, flag in hidden_calls))


class TestBatch2ExcelAndLoggerFixes(unittest.TestCase):
    def test_p12_drawing_anchors_extracts_all_images_in_grouped_shape(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "grouped.xlsx"
            drawing_xml = (
                '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<xdr:twoCellAnchor>'
                '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
                '<xdr:grpSp>'
                '<xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic>'
                '<xdr:pic><xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill></xdr:pic>'
                '</xdr:grpSp>'
                '</xdr:twoCellAnchor></xdr:wsDr>'
            )
            rels_xml = (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img1.png"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img2.png"/>'
                '</Relationships>'
            )
            with zipfile.ZipFile(xlsx, "w") as zf:
                zf.writestr("xl/drawings/drawing1.xml", drawing_xml)
                zf.writestr("xl/drawings/_rels/drawing1.xml.rels", rels_xml)

            with zipfile.ZipFile(xlsx) as zf:
                members = set(zf.namelist())
                anchors = list(ce_excel._drawing_anchors(zf, "xl/drawings/drawing1.xml", members))

            self.assertEqual(anchors, [(4, "img1.png"), (4, "img2.png")])

    def test_p16_add_sheet_hyperlink_escapes_single_and_double_quotes(self):
        mock_cell = MagicMock()
        mock_cell.value = 'Part "A"'
        ce_excel.add_sheet_hyperlink(mock_cell, "Bob's Sheet", "B2")
        mock_cell.api.Hyperlinks.Add.assert_called_once_with(
            Anchor=mock_cell.api,
            Address="",
            SubAddress="'Bob''s Sheet'!B2",
            TextToDisplay='Part "A"',
        )

        mock_cell2 = MagicMock()
        mock_cell2.value = 'Part "B"'
        mock_cell2.api.Hyperlinks.Add.side_effect = RuntimeError("COM fail")
        ce_excel.add_sheet_hyperlink(mock_cell2, "Bob's Sheet", "C3")
        self.assertEqual(
            mock_cell2.formula,
            '=HYPERLINK("#\'Bob\'\'s Sheet\'!C3", "Part ""B""")',
        )

    def test_p10_utf8_logger_locks_file_write_and_flush(self):
        class _TrackingLock:
            def __init__(self):
                self.held = False
                self._inner = threading.Lock()

            def __enter__(self):
                self._inner.acquire()
                self.held = True
                return self

            def __exit__(self, *args):
                self.held = False
                self._inner.release()

        class _CheckingFile:
            def __init__(self, lock):
                self.lock = lock
                self.writes = []
                self.flushes = 0

            def write(self, msg):
                if not self.lock.held:
                    raise AssertionError("log_file.write called without lock")
                self.writes.append(msg)

            def flush(self):
                if not self.lock.held:
                    raise AssertionError("log_file.flush called without lock")
                self.flushes += 1

        with tempfile.TemporaryDirectory() as tmp:
            orig_out, orig_err = sys.stdout, sys.stderr
            try:
                import gui_app
            finally:
                sys.stdout, sys.stderr = orig_out, orig_err
            logger = gui_app.UTF8Logger(str(Path(tmp) / "test.log"))
            if logger.log_file:
                logger.log_file.close()
            tracking_lock = _TrackingLock()
            logger.lock = tracking_lock
            logger.log_file = _CheckingFile(tracking_lock)
            logger.write("hello")
            logger.flush()
            self.assertEqual(logger.log_file.writes, ["hello"])
            self.assertEqual(logger.log_file.flushes, 2)


if __name__ == "__main__":
    unittest.main()
