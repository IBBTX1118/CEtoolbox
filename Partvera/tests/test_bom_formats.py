"""BOM 樣本及單頁匯出資料的回歸測試。"""

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

from ce_bom import analyze_bom


class TestBomFormats(unittest.TestCase):
    def sample(self, prefix, selection=None):
        tests = Path(__file__).parent
        path = next((path for folder in (tests, tests.parent / "workbooks")
                     for path in sorted(folder.glob(prefix + "*.xlsx"))
                     if not path.name.startswith("~$")), None)
        if path is None:
            self.skipTest(f"需要 {prefix} BOM 樣本")
        return analyze_bom(path, selection)

    @staticmethod
    def parts(plan, sheet=None):
        return {item.row: item.part_number for item in plan.rows
                if sheet is None or item.source.name == sheet}

    def test_baza_uses_visible_primary_columns_and_mesh_requires_a_choice(self):
        result = self.sample("BAZA2")
        self.assertEqual(result.preview()["source_counts"], [{"sheet": "HDT572", "count": 76}, {"sheet": "HDT872", "count": 70}])
        self.assertEqual(result.fallback_count, 0)
        self.assertEqual(result.sources[1]["part_columns"], ["G"])
        self.assertIn("MESH", self.sample("BAZA2", {"MESH": None}).errors[0])
        mesh = self.sample("BAZA2", {"MESH": 3})
        self.assertFalse(mesh.errors)
        self.assertEqual(self.parts(mesh)[3], "46TX872EB007")

    def test_bhc_uses_final_then_provisional_and_allows_hidden_source(self):
        result = self.sample("BHC566")
        self.assertEqual(len(result.preview()["source_counts"]), 8)
        self.assertEqual(result.fallback_count, 8)
        parts = self.parts(result, "ME BOM-BLACK_R")
        self.assertEqual(parts[4], "40AC56600103")
        self.assertEqual(parts[18], "RFQ2753M021")
        green = self.sample("BHC566", {"ME BOM-Green": None})
        self.assertEqual(green.rows[0].source.state, "hidden")
        self.assertFalse(green.errors)

    def test_sabrina_keeps_the_multiple_final_numbers_in_one_cell(self):
        result = self.sample("EMC727_Sabrina")
        self.assertEqual(len(result.preview()["source_counts"]), 5)
        parts = self.parts(result, "Bose_Sabrina_(White Smoke)")
        self.assertEqual(parts[43], "46RC727A0107")
        self.assertTrue(parts[19].startswith("40RC72701107--加logo\n40RC7270110C--修R角"))
        self.assertIn("(修模後)", parts[6])

    def test_hdt683_keeps_all_reference_rows_and_marks_the_part_number(self):
        result = self.sample("HDT683")
        self.assertEqual(sum(s["selected"] for s in result.sources), 4)
        self.assertEqual(sum(s["state"] == "hidden" for s in result.sources), 6)
        references = [item for item in result.rows if item.part_number == "Same as Black PC"]
        self.assertEqual(len(references), 117)
        self.assertTrue(all(item.review_column == "D" for item in references))
        self.assertIn("EX06-T3-Switch_2(BlueYellow)", {item.source.name for item in references})
        self.assertEqual(result.rows[0].details["DRAWING"], "HDT683Z001")

    def test_hawkeye_assigns_individual_and_verified_merged_numbers(self):
        result = self.sample("Bose Hawkeye")
        self.assertEqual([s["name"] for s in result.sources if s["selected"]], ["Hawkeye"])
        self.assertEqual(result.sources[0]["part_columns"], ["K", "L", "M", "N"])
        shared = [item for item in result.rows if item.row == 5]
        variants = [item for item in result.rows if item.row == 6]
        self.assertEqual([item.colors for item in variants],
                         [("Nue Bose Black",), ("Smoke White",), ("RICH BURGUNDY",), ("GOLDEN SAND",)])
        self.assertEqual([item.part_number for item in shared], ["40TX66100101"] * 4)
        self.assertEqual([item.part_number for item in variants],
                         ["40TX66100201", "40TX66102101", "40TX66102102", "40TX66102103"])
        self.assertIn("Cocoa Sand", variants[0].details["COLOR"])
        self.assertTrue(any(item.part_number and item.review_column == "K" for item in result.rows))

    def test_strikethrough_and_hidden_rows_preserve_source_coordinates(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "fixture.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.append(["Part Number", "Description", "Drawing No.", "Color", "Final Part Number"])
            sheet.append(["TMP-0001", "Component A", "D-01", "Clear",
                          CellRichText(TextBlock(InlineFont(strike=True), "OLD-ID"), "00023")])
            sheet.append(["TMP-0002", "Component B", "D-02", "Black", "00024"])
            sheet.row_dimensions[3].hidden = True
            sheet.append(["", "Component C", "D-03", "Clear", "Same as PC"])
            sheet.append(["", "Component D", "", "", ""])
            blank_numbers = book.create_sheet("Missing numbers")
            blank_numbers.append(["Part Number", "Description", "Drawing No.", "Color"])
            blank_numbers.append(["", "Component E", "D-05", "Clear"])
            book.save(path)
            book.close()
            result = analyze_bom(path)
            self.assertEqual(self.parts(result, sheet.title), {2: "00023", 4: "Same as PC", 5: ""})
            self.assertIn("E4", result.rows[1].review_note)
            self.assertEqual(result.rows[2].highlighted_columns, {"D", "E", "F", "G", "H", "I", "L"})
            self.assertEqual(self.parts(result, blank_numbers.title), {2: ""})
            self.assertEqual(result.rows[3].review_column, "D")


if __name__ == "__main__":
    unittest.main()
