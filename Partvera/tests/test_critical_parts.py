import unittest
from collections import Counter
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

from ce_critical import TEMPLATE_NAME, _split_finish_and_process, analyze_critical, output_path, resolve_template


class TestCriticalParts(unittest.TestCase):
    def test_emc727_uses_test_plan_title_and_picks_41_rows(self):
        source = Path(__file__).resolve().parents[1] / "workbooks" / "EMC727 part level Rel. test plan 20260706.xlsx"
        if not source.is_file():
            self.skipTest("EMC727 樣本尚未提供")
        plan = analyze_critical(source)
        self.assertEqual(plan.project, "HDT727")
        self.assertEqual(Counter(part.variant for part in plan.parts), {"Black": 21, "White Smoke": 10, "Dew Drop Mint": 10})
        self.assertTrue(plan.parts[0].has_picture_column)
        self.assertEqual(plan.parts[0].number, "40RC72701201")
        self.assertEqual((plan.parts[0].finish, plan.parts[0].process), ("", ""))
        self.assertEqual((plan.parts[1].finish, plan.parts[1].process), ("Texture紋路：Glossy  SPI-A2", "R Icon-模刻"))
        self.assertEqual(plan.parts[5].finish, "Texture紋路：VDI-21\nPrint印刷：De-boss LOGO，Eclipse Grey\nUV 油墨")
        self.assertEqual(plan.parts[5].process, "")
        self.assertEqual((plan.parts[9].finish, plan.parts[9].process),
                         ("Texture紋路：Glossy  SPI-A2\nPrint印刷：絲印logo", "貼保護膜(需周轉到線材廠加工SR)"))
        self.assertEqual((plan.parts[10].finish, plan.parts[10].process), ("Texture紋路：VDI 21", "Finish-Matte"))
        self.assertEqual((plan.parts[11].finish, plan.parts[11].process), ("Finish: Matte\nTexture: VDI21", ""))

    def test_single_sheet_variants_and_exact_duplicates(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "Other Test Plan.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "HDT727_Test Plan"
            sheet.append(["HDT727 ME Part Test Plan"])
            sheet.append(["Part Diagram", "Part Name", "Merry PN", "Drawing No.", "Color",
                          "Cosmetic Part (Y/N)", "Other", "Supplier"])
            for values in (
                ["Cover", "001", "D001", "Black", "Y", "色版：Black", "A"],
                ["Cover", "001", "D001", "White", "Y", "色版：White", "A"],
                ["Cover", "001", "D001", "Black", "Y", "色版：Black", "A"],
                ["Cover", "001", "D001", "Black", "Y", "色版：Black", "B"],
                ["Cover", "001", "D002", "Black", "Y", "色版：Black", "A"],
                ["Cover", "", "", "Black", "Y", "色版：Black", ""],
                ["Other", "002", "", "", "N", "", "A"],
            ):
                sheet.append([None, *values])
            sheet.row_dimensions[7].hidden = True
            hidden = workbook.copy_worksheet(sheet)
            hidden.title = "Hidden"
            hidden.sheet_state = "hidden"
            workbook.save(path)
            workbook.close()
            plan = analyze_critical(path)
            self.assertEqual(plan.project, "HDT727")
            self.assertEqual(plan.duplicates, 1)
            self.assertEqual([part.row for part in plan.parts], [3, 6, 8, 4])
            self.assertTrue(plan.parts[2].pending_number and plan.parts[2].pending_supplier)
            self.assertEqual(plan.select([plan.parts[-1].id]), [plan.parts[-1]])
            with self.assertRaises(ValueError):
                plan.select(["missing:3"])

    def test_already_existing_list_gets_a_new_name(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "HDT727 Test Plan.xlsx"
            today = datetime(2026, 12, 10)
            first = output_path(source, "HDT727", today=today)
            first.touch()
            self.assertEqual(output_path(source, "HDT727", today=today).name, "HDT727 關鍵零件清單 20261210 (2).xlsx")

    def test_split_finish_and_process_cases(self):
        self.assertEqual(_split_finish_and_process("NA"), ("", ""))
        self.assertEqual(_split_finish_and_process("Anodized Black"), ("Anodized Black", ""))
        self.assertEqual(
            _split_finish_and_process("Texture紋路：VDI-21\nProcess製程：貼保護膜\n(需周轉)"),
            ("Texture紋路：VDI-21", "貼保護膜\n(需周轉)"),
        )

    def test_filename_project_fallback_and_template_resolution(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "sub" / "999_Test_Plan.xlsx"
            source.parent.mkdir()
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "999_Test Plan"
            sheet.append(["999 ME Part Test Plan"])
            sheet.append(["Part Name", "Merry PN", "Finish/Surface Treatment", "Cosmetic Part (Y/N)"])
            sheet.append(["Cover", "001", "Texture紋路：SPI-A2\nProcess製程：UV", "Y"])
            workbook.save(source)
            workbook.close()
            plan = analyze_critical(source)
            self.assertEqual(plan.project, "999")
            self.assertEqual((plan.parts[0].finish, plan.parts[0].process), ("Texture紋路：SPI-A2", "UV"))

            source_tpl = source.parent / TEMPLATE_NAME
            source_tpl.touch()
            self.assertEqual(resolve_template(base=root, source=source), str(source_tpl))
            (root / "templates").mkdir()
            main_tpl = root / "templates" / TEMPLATE_NAME
            main_tpl.touch()
            self.assertEqual(resolve_template(base=root, source=source), str(main_tpl))
