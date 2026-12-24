# Filename: test_ce_core.py
# Description: CE Toolbox v3.17.0 核心商業邏輯與演算法單元測試

import unittest
from unittest.mock import MagicMock, patch
import os
import sys

# 將專案根目錄加入 sys.path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from ce_config import (
    APP_NAME,
    APP_VERSION,
    MUTEX_NAME,
    NO_TEST_KEYWORDS,
    BOM_HEADER_KEYWORDS,
    clean_str,
    extract_chinese,
    extract_english_keywords,
)
from ce_matcher import TestItemMatcher
from ce_excel import add_sheet_hyperlink


class TestCeConfig(unittest.TestCase):
    """測試配置與工具函式"""

    def test_version_and_mutex(self):
        self.assertEqual(APP_NAME, "Partvera")
        self.assertRegex(APP_VERSION, r"^\d+\.\d+\.\d+$")
        self.assertIn("v3_19_1", MUTEX_NAME)

    def test_clean_str(self):
        self.assertEqual(clean_str("  Test (Code)_01 / Part  "), "testcode01part")
        self.assertEqual(clean_str(None), "")

    def test_extract_chinese(self):
        self.assertEqual(extract_chinese("冷熱衝擊測試 (Thermal Shock)"), "冷熱衝擊測試")
        self.assertEqual(extract_chinese("123 English Only!"), "")

    def test_extract_english_keywords(self):
        res = extract_english_keywords("按鍵壽命測試 (RCA 耐磨)")
        self.assertIn("rca 耐磨", res)
        self.assertIn("rca", [clean_str(x) for x in res])

        res2 = extract_english_keywords("Drop Test (1.2m)")
        self.assertTrue(any("drop test" in x for x in res2))

    def test_no_test_keywords(self):
        self.assertIn("X", NO_TEST_KEYWORDS)
        self.assertIn("N/A", NO_TEST_KEYWORDS)
        self.assertIn("-", NO_TEST_KEYWORDS)
        self.assertIn("無", NO_TEST_KEYWORDS)


class TestItemMatcherEngine(unittest.TestCase):
    """測試比對引擎的核心演算法與防禦行為"""

    def setUp(self):
        self.matcher = TestItemMatcher()
        # 模擬樣板資料
        # Row 1: Header
        # Row 2: B="1.1", C="外觀檢查", D=""
        # Row 3: B="2.1", C="冷熱衝擊 (Thermal Shock)", D=""
        # Row 4: B="3.1", C="落摔測試 (Drop Test)", D=""
        # Row 5: B="RCA", C="耐磨耗測試 (RCA Abrasion)", D=""
        b_vals = ["測試碼ID", "1.1", "2.1", "3.1", "RCA"]
        c_vals = ["測項 Test item", "外觀檢查", "冷熱衝擊 (Thermal Shock)", "落摔測試 (Drop Test)", "耐磨耗測試 (RCA Abrasion)"]
        d_vals = ["", "", "", "", ""]
        self.matcher.build_index_from_template(b_vals, c_vals, d_vals, max_r=5)

    def test_valid_rows_indexed(self):
        # 標題列（Row 1）被排除，有效列為 2, 3, 4, 5
        self.assertEqual(self.matcher.all_valid_rows, {2, 3, 4, 5})

    def test_match_by_id(self):
        matched = self.matcher.match_item(test_str="", id_str="1.1")
        self.assertEqual(matched, 2)
        self.assertEqual(self.matcher.last_match_info.get("type"), "ID")

    def test_match_by_exact_chinese(self):
        matched = self.matcher.match_item(test_str="外觀檢查")
        self.assertEqual(matched, 2)
        self.assertEqual(self.matcher.last_match_info.get("type"), "CN_EXACT")

    def test_match_by_chinese_substring(self):
        # 驗證反面審視抓出的重大回退：包含關係比對
        # 輸入「冷熱衝擊試驗」包含樣板「冷熱衝擊」
        matched = self.matcher.match_item(test_str="冷熱衝擊試驗")
        self.assertEqual(matched, 3)
        self.assertEqual(self.matcher.last_match_info.get("type"), "CN_SUBSTRING")

        # 樣板「耐磨耗測試」包含輸入「耐磨耗」
        matched2 = self.matcher.match_item(test_str="耐磨耗")
        self.assertEqual(matched2, 5)
        self.assertEqual(self.matcher.last_match_info.get("type"), "CN_SUBSTRING")

    def test_match_by_english_keywords(self):
        matched = self.matcher.match_item(test_str="thermal shock test")
        self.assertEqual(matched, 3)

        matched_rca = self.matcher.match_item(test_str="rca abrasion")
        self.assertEqual(matched_rca, 5)

    def test_match_non_existent(self):
        matched = self.matcher.match_item(test_str="完全不相關的神秘測項 XYZ")
        self.assertIsNone(matched)


class TestAddSheetHyperlink(unittest.TestCase):
    """測試超連結寫入函式"""

    def test_com_success(self):
        mock_cell = MagicMock()
        mock_cell.value = "Group 1"
        add_sheet_hyperlink(mock_cell, "Group 1", "A1")
        mock_cell.api.Hyperlinks.Add.assert_called_once_with(
            Anchor=mock_cell.api,
            Address="",
            SubAddress="'Group 1'!A1",
            TextToDisplay="Group 1"
        )

    def test_com_failure_fallback_to_formula(self):
        mock_cell = MagicMock()
        mock_cell.value = "Group 2"
        mock_cell.api.Hyperlinks.Add.side_effect = Exception("COM call rejected")

        add_sheet_hyperlink(mock_cell, "Group 2", "A1")
        # 驗證自動降級為公式
        self.assertEqual(mock_cell.formula, '=HYPERLINK("#\'Group 2\'!A1", "Group 2")')


class TestResolveDroppedFile(unittest.TestCase):
    """測試跨目錄拖曳路徑解析 API"""

    def test_resolve_from_dnd_state(self):
        from gui_app import Api
        from webview.dom import _dnd_state
        mock_win = MagicMock()
        api = Api(mock_win)

        # 模擬實體存在的檔案
        test_file = os.path.abspath(__file__)
        filename = os.path.basename(test_file)

        # 注入 _dnd_state['paths']
        _dnd_state['paths'].append((filename, test_file))

        resolved = api.resolve_dropped_file(filename)
        self.assertEqual(resolved, os.path.normpath(test_file))
        # 確認解析後已被移出
        self.assertNotIn((filename, test_file), _dnd_state['paths'])

    def test_resolve_non_existent(self):
        from gui_app import Api
        mock_win = MagicMock()
        api = Api(mock_win)
        self.assertIsNone(api.resolve_dropped_file("non_existent_file_xyz_123.xlsx"))
        self.assertIsNone(api.resolve_dropped_file(""))


class TestPartveraTaskBridge(unittest.TestCase):
    def test_bom_uses_shared_templates_if_source_has_no_template(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import ce_toolbox

        with TemporaryDirectory() as directory:
            root = Path(directory)
            shared = root / "templates"
            shared.mkdir()
            template = shared / "HDT xxx Rel. Part Test Plan.xlsx"
            template.touch()
            source_dir = root / "input"
            source_dir.mkdir()
            source = source_dir / "QA123_BOM.xlsx"
            with patch.object(ce_toolbox, "BASE_PATH", directory):
                self.assertEqual(ce_toolbox.resolve_bom_template(str(source)), str(template))

    def test_bom_preview_uses_the_source_directory_template_and_filename(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import ce_toolbox
        from gui_app import Api

        with TemporaryDirectory() as directory:
            source = Path(directory) / "QA123_BOM.xlsx"
            source.touch()
            template = source.with_name("HDT xxx Rel. Part Test Plan.xlsx")
            template.touch()
            api = Api.__new__(Api)
            preview = api.preview_task("run_bom_conversion", {"bom_path": str(source)})
            self.assertEqual(preview["template"], str(template))
            self.assertEqual(preview["output"], ce_toolbox.planned_output("bom", str(source)))
            self.assertTrue(Path(preview["output"]).name.startswith("QA123 "))
            self.assertFalse(preview["exists"])

    def test_name_cleaning_requires_confirmation_and_saves_in_place(self):
        import threading
        from types import SimpleNamespace

        from gui_app import Api

        api = Api.__new__(Api)
        api.window = MagicMock()
        api._task_lock = threading.Lock()
        source = os.path.abspath(__file__)
        with (
            patch("gui_app.threading.Thread", side_effect=lambda target, **_: SimpleNamespace(start=target)),
            patch("gui_app.print", create=True),
            patch("ce_toolbox.clean_defined_names_logic", return_value=source) as clean,
        ):
            api.run_task("run_name_cleaning", {"plan_path": source})
            clean.assert_not_called()
            self.assertIn('"error"', api.window.evaluate_js.call_args.args[0])

            api.run_task("run_name_cleaning", {"plan_path": source, "confirm_in_place": True})
            clean.assert_called_once_with(test_plan_path=source)
            self.assertIn('"success"', api.window.evaluate_js.call_args.args[0])


class TestOpenpyxlPreclone(unittest.TestCase):
    """測試 openpyxl 零剪貼簿預克隆樣板機制"""

    def test_openpyxl_worksheet_cloning(self):
        import openpyxl
        import tempfile

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "xxx專案部品可靠性測試項目"
        ws["A1"] = "Test Header"
        ws["B5"] = "Sample Data"

        clone_names = ["HDT_001-T3-PC", "HDT_002-T3-XBOX"]
        for cname in clone_names:
            cws = wb.copy_worksheet(ws)
            cws.title = cname

        wb.remove(ws)

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            temp_path = tf.name

        try:
            wb.save(temp_path)
            wb.close()

            wb_read = openpyxl.load_workbook(temp_path)
            self.assertEqual(set(wb_read.sheetnames), set(clone_names))
            self.assertEqual(wb_read["HDT_001-T3-PC"]["A1"].value, "Test Header")
            self.assertEqual(wb_read["HDT_001-T3-PC"]["B5"].value, "Sample Data")
            wb_read.close()
        finally:
            if os.path.exists(temp_path):
                try: os.remove(temp_path)
                except: pass

    def test_bom_clones_return_their_actual_unique_titles(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import Workbook, load_workbook

        from ce_toolbox import _preclone_bom_sheets

        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "template.xlsx"
            workbook = Workbook()
            workbook.active.title = "Test Plan"
            workbook.active["A1"] = "公版"
            workbook.create_sheet("QA_Parts")["A1"] = "既有內容"
            workbook.save(path)
            workbook.close()

            titles = _preclone_bom_sheets(path, ["QA_Parts", "QA_Parts"])
            result = load_workbook(path)
            try:
                self.assertEqual(len(set(titles)), 2)
                self.assertNotIn("QA_Parts", titles)
                self.assertEqual(result["QA_Parts"]["A1"].value, "既有內容")
                self.assertEqual([result[title]["A1"].value for title in titles], ["公版", "公版"])
            finally:
                result.close()


class TestExtractSheetImagesByRow(unittest.TestCase):
    """測試 OpenXML 零剪貼簿圖片提取與列號錨點映射"""

    def test_extract_sheet_images_from_real_template(self):
        from ce_excel import extract_sheet_images_by_row
        import shutil

        sample_file = os.path.join(os.path.dirname(__file__), "..", "templates", "HDT xxx Rel. Part Test Plan.xlsx")
        if not os.path.exists(sample_file):
            self.skipTest(f"缺少樣品檔案 {sample_file}")

        mapping, temp_dir = extract_sheet_images_by_row(sample_file)
        try:
            self.assertIsNotNone(temp_dir)
            self.assertTrue(os.path.exists(temp_dir))
            # 樣品檔案具有 test plan 工作表圖片
            self.assertIn("test plan", mapping)
            self.assertIn(1, mapping["test plan"])
            img_list = mapping["test plan"][1]
            self.assertTrue(len(img_list) > 0)
            self.assertTrue(os.path.exists(img_list[0]))
        finally:
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)

    def test_openpyxl_absolute_relationship_targets(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import Workbook
        from openpyxl.drawing.image import Image as ExcelImage
        from PIL import Image

        from ce_excel import extract_sheet_images_by_row

        with TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            image_path = folder / "source.png"
            book_path = folder / "source.xlsx"
            Image.new("RGB", (8, 8), "blue").save(image_path)
            workbook = Workbook()
            workbook.active.title = "Parts"
            workbook.active.add_image(ExcelImage(str(image_path)), "B5")
            workbook.save(book_path)
            workbook.close()

            mapping, _ = extract_sheet_images_by_row(book_path, temp_dir)
            self.assertEqual(list(mapping["Parts"]), [5])
            self.assertEqual(Path(mapping["Parts"][5][0]).read_bytes(), image_path.read_bytes())


class TestBatchDeleteRows(unittest.TestCase):
    def test_disjoint_chunks_keep_original_row_numbers(self):
        from ce_excel import batch_delete_rows

        worksheet = MagicMock()
        rows = list(range(1, 201))
        deleted = set(range(1, 181, 2))

        def select(address):
            self.assertLessEqual(len(address), 240)
            selected = set()
            for interval in address.split(","):
                first, last = map(int, interval.split(":"))
                selected.update(range(first, last + 1))
            block = MagicMock()

            def delete_selected():
                rows[:] = [value for number, value in enumerate(rows, 1) if number not in selected]

            block.api.EntireRow.Delete.side_effect = delete_selected
            return block

        worksheet.range.side_effect = select
        batch_delete_rows(worksheet, deleted)
        self.assertGreater(worksheet.range.call_count, 1)
        self.assertEqual(rows, [number for number in range(1, 201) if number not in deleted])


class TestV3191Fixes(unittest.TestCase):
    """驗證 v3.19.1 三項核心修復的商業邏輯意圖"""

    def test_clear_openpyxl_tab_selection_prevents_grouped_sheets(self):
        import openpyxl
        from ce_excel import clear_openpyxl_tab_selection

        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Sheet1"
        ws1.views.sheetView[0].tabSelected = True
        ws2 = wb.copy_worksheet(ws1)
        ws2.title = "Sheet2"
        ws2.views.sheetView[0].tabSelected = True
        ws3 = wb.copy_worksheet(ws1)
        ws3.title = "Sheet3"
        ws3.views.sheetView[0].tabSelected = True

        clear_openpyxl_tab_selection(wb)
        selected_flags = [ws.views.sheetView[0].tabSelected for ws in wb.worksheets]
        self.assertEqual(selected_flags, [True, False, False])

    def test_expand_template_rows_when_exceeding_capacity(self):
        from ce_excel import expand_template_rows_if_needed

        mock_sht = MagicMock()
        # 模擬 R5~R204 為編號 1..200，R205 空列，R206 為「備註：」
        col_a = list(range(1, 201)) + [None, "備註：\n1.可靠性測試項目..."] + [None] * 200
        range_calls = {}

        def fake_range(addr):
            r = MagicMock()
            if addr.startswith("A5:A"):
                r.value = col_a
            range_calls[addr] = r
            return r

        mock_sht.range.side_effect = fake_range

        # 情況 1：未超過 200 筆，不應插入列
        inserted_none = expand_template_rows_if_needed(mock_sht, start_row=5, needed_count=150)
        self.assertEqual(inserted_none, 0)
        mock_sht.api.Rows.assert_not_called()

        # 情況 2：239 筆超過 200 列，應在 R205 插入 39 列（R205:R243）並補寫編號 201..239
        inserted = expand_template_rows_if_needed(mock_sht, start_row=5, needed_count=239)
        self.assertEqual(inserted, 39)
        mock_sht.api.Rows.assert_called_once_with("205:243")
        mock_sht.api.Rows.return_value.Insert.assert_called_once_with(Shift=-4121, CopyOrigin=0)
        self.assertIn("A205:A243", range_calls)
        self.assertEqual(range_calls["A205:A243"].value, [[n] for n in range(201, 240)])

    def test_check_interrupt_raises_and_clears_flag(self):
        import ce_toolbox

        ce_toolbox.STOP_FLAG.set()
        with self.assertRaises(KeyboardInterrupt):
            ce_toolbox.check_interrupt()
        self.assertFalse(ce_toolbox.STOP_FLAG.is_set())


class TestPhase2Fixes(unittest.TestCase):
    def test_matcher_handles_short_english_codes_and_caches(self):
        from ce_matcher import TestItemMatcher

        matcher = TestItemMatcher()
        b_vals = [None, None, None, None, "T1", "T2", "T3", "T4"]
        c_vals = [None, None, None, None, "耐磨耗測試 (RCA)", "紫外線測試 (UV)", "靜電放電測試 (ESD)", "Thermal Shock"]
        d_vals = [None] * 8
        matcher.build_index_from_template(b_vals, c_vals, d_vals, max_r=8)

        self.assertEqual(matcher.match_item("RCA"), 5)
        self.assertEqual(matcher.match_item("UV"), 6)
        self.assertEqual(matcher.match_item("ESD"), 7)
        self.assertIn(("RCA", ""), matcher._match_cache)
        self.assertEqual(matcher.match_item("RCA"), 5)

    def test_extract_sheet_images_by_row_filters_sheet_names(self):
        import zipfile
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from ce_excel import extract_sheet_images_by_row

        with TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "multi.xlsx"
            with zipfile.ZipFile(xlsx, "w") as zf:
                zf.writestr(
                    "xl/workbook.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    '<sheets>'
                    '<sheet name="BOM1" sheetId="1" r:id="rId1"/>'
                    '<sheet name="BOM2" sheetId="2" r:id="rId2"/>'
                    '</sheets></workbook>',
                )
                zf.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
                    '</Relationships>',
                )
                zf.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>')
                zf.writestr("xl/worksheets/sheet2.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>')
                zf.writestr(
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rIdD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
                    '</Relationships>',
                )
                zf.writestr(
                    "xl/worksheets/_rels/sheet2.xml.rels",
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rIdD2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/>'
                    '</Relationships>',
                )
                anchor_xml = (
                    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>'
                    '<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
                    '<xdr:pic><xdr:blipFill><a:blip r:embed="rIdImg"/></xdr:blipFill></xdr:pic>'
                    '</xdr:twoCellAnchor></xdr:wsDr>'
                )
                zf.writestr("xl/drawings/drawing1.xml", anchor_xml.format(row=2))
                zf.writestr("xl/drawings/drawing2.xml", anchor_xml.format(row=4))
                zf.writestr(
                    "xl/drawings/_rels/drawing1.xml.rels",
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>'
                    '</Relationships>',
                )
                zf.writestr(
                    "xl/drawings/_rels/drawing2.xml.rels",
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/>'
                    '</Relationships>',
                )
                zf.writestr("xl/media/image1.png", b"png1")
                zf.writestr("xl/media/image2.png", b"png2")

            images_by_sheet, temp_dir = extract_sheet_images_by_row(str(xlsx), sheet_names=["BOM2"])
            try:
                self.assertEqual(list(images_by_sheet.keys()), ["BOM2"])
                self.assertEqual(list(images_by_sheet["BOM2"].keys()), [5])
                self.assertFalse((Path(temp_dir) / "image1.png").exists())
                self.assertTrue((Path(temp_dir) / "image2.png").exists())
            finally:
                import shutil
                shutil.rmtree(temp_dir, ignore_errors=True)

    def test_batch_delete_rows_returns_sorted_deleted_rows(self):
        from ce_excel import batch_delete_rows

        worksheet = MagicMock()
        deleted = batch_delete_rows(worksheet, [20, 5, 19, 5])
        self.assertEqual(deleted, [5, 19, 20])
        worksheet.range.assert_called_once()


if __name__ == "__main__":
    unittest.main()
