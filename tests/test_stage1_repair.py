"""Stage 1 Gate 1 black-box acceptance tests against SPEC.md §2 & §7."""

from __future__ import annotations

import datetime as dt
import functools
import hashlib
import json
import os
import re
import unittest
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from PIL import Image

WORKBENCH_DIR = Path(__file__).resolve().parents[1]
REPO_ROOT = WORKBENCH_DIR.parent
CHECKLIST_DIR = WORKBENCH_DIR / "Checklist"
ORIGINAL_XLSM = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S.xlsm"
REPAIRED_XLSX = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S_Repaired.xlsx"
WORKBOOKS_DIR = REPO_ROOT / "Partvera" / "workbooks"
CHECKLIST_JSON = WORKBENCH_DIR / "data" / "checklist.json"
ASSETS_DIR = WORKBENCH_DIR / "assets"

# Baseline manifest from SPEC.md §2.1 & §2.2
ORIGINAL_XLSM_MANIFEST = {
    "size": 386500,
    "last_write_time": "2026-03-19 13:52:59.0443704",
    "sha256": "6531AC22BFB95CFDDE9D44BE9AECF67CC18A1C5184D07AD08459CF67E5B4551B",
}

WORKBOOKS_MANIFEST = {
    "999 part level Rel. test plan 20261209.xlsx": (
        656508,
        "2026-12-09 13:39:49.8791200",
        "658DFFAE6A759399C9D9985FB86EDFE49D70E2B8F231643D34EBF02F1269B478",
    ),
    "BAZA2_ME BOM_FOR_MECH_MP_20261123.xlsx": (
        2871021,
        "2026-12-02 16:22:00.5536915",
        "6379BCF1342B89E0E667C0F1F890456F58C82516F5F1F0CABE7A5A20A911FA36",
    ),
    "BHC566(DVT2)_ME BOM_（黑色_白色_蓝色_玫红）A13_20261014.xlsx": (
        6954661,
        "2026-11-05 15:15:47.4426004",
        "4682F6A3A5943A62FFF71F3E78C8BBF025474C1E03F7F9AC7D76D9BC93268E46",
    ),
    "Bose Hawkeye ME BOM_20261118_V02.3.xlsx": (
        25001228,
        "2026-12-08 15:41:57.9465286",
        "B3685BD888CDE086DE000BCF186C7C3DE7C2E4E4E1AD297A0244A55FA76166C8",
    ),
    "EMC727 part level Rel. test plan 20260706.xlsx": (
        1532586,
        "2026-11-04 15:38:32.0646617",
        "8F99799F075F1A50D50E76AF9827A5A0C783B7AECDA801714A9D6ACE6D067400",
    ),
    "EMC727 關鍵零件清單 20260618.xlsx": (
        1164544,
        "2026-11-04 15:37:58.4005197",
        "759F821F3D05488F9B4F4334BCA9D848FE6A83C5FD3D5AA46CEBB24B1E1815B6",
    ),
    "EMC727_Sabrina_Base_on_Bose_ID_ME_BOM_20260812_VER.xlsx": (
        3440504,
        "2026-11-04 15:31:26.7974574",
        "4DAD8BFB76EBB83FA804C2FE2118C6A5F2BA3C1FEC9B6BF65E136A1F900E79CB",
    ),
    "HDT683_T3_ME_BOM_V1_SWITCH_2_20260915.xlsx": (
        3340689,
        "2026-09-22 10:50:43.4762424",
        "DEABA256723662E17C764C86056545EB8DECFFE534FDEFF0396F2DEF47DFCE95",
    ),
}

EXPECTED_SHEETS = [
    "履歷",
    "檢索",
    "(1) 金屬",
    "(2) 塑膠橡膠",
    "(3) 皮革編織品",
    "(4) 包裝",
    "(5) 線材接頭",
    "(6) PCB.FPC",
    "(7) Switch",
    "(8) EE",
    "待CE確認清單",
]

CATEGORY_SPECS = [
    (1, "金屬", "(1) 金屬", 28),
    (2, "塑膠橡膠", "(2) 塑膠橡膠", 32),
    (3, "皮革編織品", "(3) 皮革編織品", 7),
    (4, "包裝", "(4) 包裝", 3),
    (5, "線材接頭", "(5) 線材接頭", 9),
    (6, "PCB.FPC", "(6) PCB.FPC", 13),
    (7, "Switch", "(7) Switch", 3),
    (8, "EE", "(8) EE", 12),
]

CATEGORY_BY_ID = {cid: (cname, sname, count) for cid, cname, sname, count in CATEGORY_SPECS}

EXPECTED_CATEGORY_HEADERS = [
    "No.",
    "零件/應用場景",
    "材質細項",
    "製程/表面處理",
    "Check Point",
    "風險失效",
    "建議驗證測試",
    "工業標準",
    "設計/檢驗準則",
    "參考型號",
    "失效機制/案例說明",
    "資料確認狀態",
    "備註/原註解作者",
]

EXPECTED_SEARCH_HEADERS = [
    "SN",
    "材質分類",
    "零件/應用場景",
    "材質細項",
    "製程/表面處理",
    "Check",
    "Check Point",
    "風險失效",
    "建議驗證測試",
    "工業標準",
    "設計/檢驗準則",
    "Action",
    "失效機制/案例說明",
    "資料確認狀態",
]

EXPECTED_PENDING_SUMMARY_HEADERS = [
    "SN",
    "來源工作表",
    "零件/應用場景",
    "Check Point",
    "待確認類別",
    "現況與衝突/缺漏說明",
    "建議CE確認動作",
]

EXPECTED_ALL_SNS = [
    f"{cid}-{no}"
    for cid, _cname, _sname, count in CATEGORY_SPECS
    for no in range(1, count + 1)
]

EXPECTED_MISSING_COMMENT_SNS = {"1-24", "2-31", "8-9", "8-10"}

EXPECTED_PENDING_SNS = {
    "5-2", "5-3", "5-4", "5-5", "5-6",
    "8-1", "8-2", "8-3", "8-4", "8-5", "8-6", "8-7", "8-8", "8-9", "8-10", "8-11", "8-12",
    "1-23", "1-24", "1-25", "1-28", "6-13", "7-2", "7-3",
    "2-29", "2-30",
    "2-31",
}

EXPECTED_EMPTY_STD_SNS = {
    "1-23", "1-24", "1-25", "1-28",
    "5-2", "5-3", "5-4",
    "6-13",
    "7-2", "7-3",
    *(f"8-{i}" for i in range(1, 13)),
}

EXPECTED_EMPTY_TEST_SNS = {"8-3", "8-4", "8-6", "8-7", "8-8", "8-9", "8-10", "8-11", "8-12"}
EXPECTED_EMPTY_CRIT_SNS = {"8-5"}

EXPECTED_DEFAULT_CHECKED_Y = {"1-1", "1-5", "1-9"}

EXCEL_ERROR_TOKENS = ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "#NUM!")
LATEX_DOLLAR_RE = re.compile(r"\$[^$\n]+\$")
LATEX_CMD_RE = re.compile(r"\\(?:rightarrow|circ|pm|text|ge|le|times)\b")

JSON_REQUIRED_KEYS = {
    "sn",
    "category_id",
    "category_name",
    "sheet_name",
    "no",
    "part_scenario",
    "material_detail",
    "process_finish",
    "check_point",
    "failure_risk",
    "suggested_tests",
    "industrial_standards",
    "design_criteria",
    "reference_models",
    "lesson_learn",
    "review_status",
    "is_pending_ce",
    "pending_reasons",
    "images",
    "default_checked",
}


def _file_last_write_str(path: Path) -> str:
    st = os.stat(path)
    sec = st.st_mtime_ns // 1_000_000_000
    frac_100ns = (st.st_mtime_ns % 1_000_000_000) // 100
    return f"{dt.datetime.fromtimestamp(sec).strftime('%Y-%m-%d %H:%M:%S')}.{frac_100ns:07d}"


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def _norm_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val)


@functools.lru_cache(maxsize=2)
def _load_repaired_wb(data_only: bool) -> openpyxl.Workbook:
    return openpyxl.load_workbook(REPAIRED_XLSX, read_only=False, data_only=data_only)


# ---------------------------------------------------------------------------
# Lightweight black-box Excel lookup formula evaluator (for 檢索 dynamic cells)
# ---------------------------------------------------------------------------

def _split_top_level_args(arg_str: str) -> list[str]:
    args: list[str] = []
    buf: list[str] = []
    depth = 0
    in_str = False
    i = 0
    while i < len(arg_str):
        ch = arg_str[i]
        if ch == '"':
            buf.append(ch)
            if in_str and i + 1 < len(arg_str) and arg_str[i + 1] == '"':
                buf.append('"')
                i += 1
            else:
                in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
                buf.append(ch)
            elif ch == ")":
                depth -= 1
                buf.append(ch)
            elif ch == "," and depth == 0:
                args.append("".join(buf).strip())
                buf = []
                i += 1
                continue
            else:
                buf.append(ch)
        else:
            buf.append(ch)
        i += 1
    tail = "".join(buf).strip()
    if tail or args:
        args.append(tail)
    return args


def _find_top_level_op(expr: str, op: str) -> int | None:
    depth = 0
    in_str = False
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_str and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif depth == 0 and expr.startswith(op, i):
                return i
        i += 1
    return None


def _strip_outer_parens(expr: str) -> str:
    expr = expr.strip()
    while expr.startswith("(") and expr.endswith(")"):
        depth = 0
        in_str = False
        matched_end = True
        for i, ch in enumerate(expr):
            if ch == '"':
                in_str = not in_str
            elif not in_str:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0 and i < len(expr) - 1:
                        matched_end = False
                        break
        if matched_end:
            expr = expr[1:-1].strip()
        else:
            break
    return expr


def _parse_range_ref(ref: str, wb: openpyxl.Workbook, default_ws) -> tuple[Any, int, int, int, int]:
    ref = ref.strip()
    ws = default_ws
    if "!" in ref:
        sheet_part, coord_part = ref.split("!", 1)
        sheet_part = sheet_part.strip()
        if sheet_part.startswith("'") and sheet_part.endswith("'"):
            sheet_part = sheet_part[1:-1].replace("''", "'")
        ws = wb[sheet_part]
    else:
        coord_part = ref
    coord_part = coord_part.replace("$", "").strip()
    if ":" not in coord_part:
        m = re.fullmatch(r"([A-Za-z]+)(\d+)", coord_part)
        if not m:
            raise ValueError(f"Unsupported range ref: {ref}")
        c = column_index_from_string(m.group(1))
        r = int(m.group(2))
        return ws, r, r, c, c
    start_s, end_s = coord_part.split(":", 1)
    # Full column range like A:M or A:A
    if start_s.isalpha() and end_s.isalpha():
        return ws, 1, ws.max_row, column_index_from_string(start_s), column_index_from_string(end_s)
    # Full row range like 1:1
    if start_s.isdigit() and end_s.isdigit():
        return ws, int(start_s), int(end_s), 1, ws.max_column
    m1 = re.fullmatch(r"([A-Za-z]+)(\d+)", start_s)
    m2 = re.fullmatch(r"([A-Za-z]+)(\d+)", end_s)
    if not m1 or not m2:
        raise ValueError(f"Unsupported range ref: {ref}")
    return (
        ws,
        int(m1.group(2)),
        int(m2.group(2)),
        column_index_from_string(m1.group(1)),
        column_index_from_string(m2.group(1)),
    )


def _eval_excel_expr(expr: str, wb: openpyxl.Workbook, current_ws) -> Any:
    expr = _strip_outer_parens(expr)
    if expr.startswith("="):
        expr = _strip_outer_parens(expr[1:])

    # String literal
    if len(expr) >= 2 and expr.startswith('"') and expr.endswith('"'):
        # Check there is no unescaped quote splitting two strings
        inner = expr[1:-1]
        if '"' not in inner.replace('""', ""):
            return inner.replace('""', '"')

    # Numeric literal
    if re.fullmatch(r"-?\d+(?:\.\d+)?", expr):
        return int(expr) if "." not in expr else float(expr)

    # Top-level equality (used inside IF condition)
    eq_pos = _find_top_level_op(expr, "=")
    if eq_pos is not None:
        left = _eval_excel_expr(expr[:eq_pos], wb, current_ws)
        right = _eval_excel_expr(expr[eq_pos + 1 :], wb, current_ws)
        return left == right

    # Top-level string concatenation &
    amp_pos = _find_top_level_op(expr, "&")
    if amp_pos is not None:
        left = _eval_excel_expr(expr[:amp_pos], wb, current_ws)
        right = _eval_excel_expr(expr[amp_pos + 1 :], wb, current_ws)
        return ("" if left is None else str(left)) + ("" if right is None else str(right))

    # Top-level + or -
    for op in ("+", "-"):
        op_pos = _find_top_level_op(expr, op)
        if op_pos is not None and op_pos > 0:
            left = _eval_excel_expr(expr[:op_pos], wb, current_ws)
            right = _eval_excel_expr(expr[op_pos + 1 :], wb, current_ws)
            return (left + right) if op == "+" else (left - right)

    # Function call
    fn_match = re.fullmatch(r"([A-Za-z_][A-Za-z0-9_]*)\((.*)\)", expr, re.DOTALL)
    if fn_match:
        fn_name = fn_match.group(1).upper()
        args = _split_top_level_args(fn_match.group(2))
        if fn_name == "IF":
            cond = _eval_excel_expr(args[0], wb, current_ws)
            return _eval_excel_expr(args[1] if cond else args[2], wb, current_ws)
        if fn_name == "VALUE":
            val = _eval_excel_expr(args[0], wb, current_ws)
            s = str(val).strip()
            return int(s) if re.fullmatch(r"-?\d+", s) else float(s)
        if fn_name == "FIND":
            needle = str(_eval_excel_expr(args[0], wb, current_ws))
            haystack = str(_eval_excel_expr(args[1], wb, current_ws))
            start = int(_eval_excel_expr(args[2], wb, current_ws)) if len(args) > 2 else 1
            pos = haystack.find(needle, start - 1)
            if pos < 0:
                raise ValueError(f"FIND failed: {needle!r} in {haystack!r}")
            return pos + 1
        if fn_name == "MID":
            text = str(_eval_excel_expr(args[0], wb, current_ws))
            start = int(_eval_excel_expr(args[1], wb, current_ws))
            length = int(_eval_excel_expr(args[2], wb, current_ws))
            return text[start - 1 : start - 1 + length]
        if fn_name == "MATCH":
            lookup_val = _eval_excel_expr(args[0], wb, current_ws)
            ws, r1, r2, c1, c2 = _parse_range_ref(args[1], wb, current_ws)
            match_type = int(_eval_excel_expr(args[2], wb, current_ws)) if len(args) > 2 else 1
            if match_type != 0:
                raise ValueError(f"Only exact MATCH(..., 0) supported, got {match_type}")
            if c1 == c2:
                for r in range(r1, r2 + 1):
                    if ws.cell(r, c1).value == lookup_val:
                        return r - r1 + 1
            elif r1 == r2:
                for c in range(c1, c2 + 1):
                    if ws.cell(r1, c).value == lookup_val:
                        return c - c1 + 1
            raise ValueError(f"MATCH failed for {lookup_val!r} in {args[1]}")
        if fn_name == "INDEX":
            ws, r1, r2, c1, c2 = _parse_range_ref(args[0], wb, current_ws)
            row_idx = int(_eval_excel_expr(args[1], wb, current_ws))
            col_idx = int(_eval_excel_expr(args[2], wb, current_ws)) if len(args) > 2 else 1
            target_r = r1 + row_idx - 1
            target_c = c1 + col_idx - 1
            if not (r1 <= target_r <= r2 and c1 <= target_c <= c2):
                raise ValueError(f"INDEX out of bounds: ({target_r}, {target_c})")
            return ws.cell(target_r, target_c).value
        raise ValueError(f"Unsupported Excel function in formula: {fn_name}")

    # Cell reference
    ws, r1, r2, c1, c2 = _parse_range_ref(expr, wb, current_ws)
    if r1 == r2 and c1 == c2:
        val = ws.cell(r1, c1).value
        if isinstance(val, str) and val.startswith("="):
            return _eval_excel_expr(val, wb, ws)
        return val
    raise ValueError(f"Cannot evaluate range expression directly: {expr}")


class TestBaselineReadOnlyIntegrity(unittest.TestCase):
    """SPEC.md §2.1 & §2.2 immutable baseline verification."""

    def test_original_xlsm_unchanged(self) -> None:
        self.assertTrue(ORIGINAL_XLSM.exists(), f"Missing original xlsm: {ORIGINAL_XLSM}")
        self.assertEqual(ORIGINAL_XLSM.stat().st_size, ORIGINAL_XLSM_MANIFEST["size"])
        self.assertEqual(
            _file_last_write_str(ORIGINAL_XLSM),
            ORIGINAL_XLSM_MANIFEST["last_write_time"],
        )
        self.assertEqual(_file_sha256(ORIGINAL_XLSM), ORIGINAL_XLSM_MANIFEST["sha256"])

    def test_partvera_workbooks_manifest_unchanged(self) -> None:
        self.assertTrue(WORKBOOKS_DIR.is_dir(), f"Missing workbooks dir: {WORKBOOKS_DIR}")
        actual_files = {p.name: p for p in WORKBOOKS_DIR.iterdir()}
        self.assertEqual(
            set(actual_files.keys()),
            set(WORKBOOKS_MANIFEST.keys()),
            "Unexpected or missing files (e.g. ~$ lockfiles) in Partvera/workbooks",
        )
        for fname, (exp_size, exp_mtime, exp_sha) in WORKBOOKS_MANIFEST.items():
            fpath = actual_files[fname]
            with self.subTest(workbook=fname):
                self.assertEqual(fpath.stat().st_size, exp_size)
                self.assertEqual(_file_last_write_str(fpath), exp_mtime)
                self.assertEqual(_file_sha256(fpath), exp_sha)


class TestStage1RepairedWorkbook(unittest.TestCase):
    """SPEC.md §7 Gate 1 acceptance checks for Stage 1 repaired workbook & JSON."""

    def _require_repaired_wb(self, data_only: bool = False) -> openpyxl.Workbook:
        self.assertTrue(REPAIRED_XLSX.exists(), f"Repaired workbook not found: {REPAIRED_XLSX}")
        return _load_repaired_wb(data_only)

    def test_repaired_xlsx_opens_no_vba_and_11_sheets(self) -> None:
        self.assertTrue(REPAIRED_XLSX.exists(), f"Repaired workbook not found: {REPAIRED_XLSX}")
        with zipfile.ZipFile(REPAIRED_XLSX, "r") as zf:
            names = set(zf.namelist())
            self.assertNotIn("xl/vbaProject.bin", names, "Repaired .xlsx must not contain VBA macros")

        wb = self._require_repaired_wb(data_only=False)
        self.assertEqual(wb.sheetnames, EXPECTED_SHEETS)

    def test_category_sheets_counts_headers_and_contiguous_no(self) -> None:
        wb = self._require_repaired_wb(data_only=False)
        total_rows = 0
        for _cid, _cname, sname, exp_count in CATEGORY_SPECS:
            with self.subTest(sheet=sname):
                ws = wb[sname]
                headers = [ws.cell(1, c).value for c in range(1, 14)]
                self.assertEqual(headers, EXPECTED_CATEGORY_HEADERS)
                nos = [ws.cell(r, 1).value for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value is not None]
                self.assertEqual(len(nos), exp_count)
                self.assertEqual(nos, list(range(1, exp_count + 1)))
                total_rows += len(nos)
        self.assertEqual(total_rows, 107)

    def test_embedded_images_and_extracted_assets(self) -> None:
        wb = self._require_repaired_wb(data_only=False)
        ws_metal = wb["(1) 金屬"]
        images = getattr(ws_metal, "_images", [])
        self.assertEqual(len(images), 2, "Expected exactly 2 embedded images in (1) 金屬")

        found_images: dict[str, tuple[int, int, bytes]] = {}
        for img in images:
            anchor = img.anchor
            if isinstance(anchor, str):
                coord = anchor.replace("$", "")
            elif hasattr(anchor, "_from"):
                coord = f"{get_column_letter(anchor._from.col + 1)}{anchor._from.row + 1}"
            else:
                self.fail(f"Unsupported image anchor type: {type(anchor)}")
            raw = img._data()
            self.assertGreater(len(raw), 0)
            found_images[coord] = (int(img.width), int(img.height), raw)

        self.assertEqual(set(found_images.keys()), {"G3", "H12"})
        self.assertEqual(found_images["G3"][:2], (811, 736))
        self.assertEqual(found_images["H12"][:2], (1100, 372))

        asset_1_2 = ASSETS_DIR / "img_1_2_pogo_deflection.png"
        asset_1_11 = ASSETS_DIR / "img_1_11_ni_release.png"
        self.assertTrue(asset_1_2.is_file(), f"Missing extracted asset: {asset_1_2}")
        self.assertTrue(asset_1_11.is_file(), f"Missing extracted asset: {asset_1_11}")

        with Image.open(asset_1_2) as im1:
            self.assertEqual(im1.format, "PNG")
            self.assertEqual(im1.size, (811, 736))
        with Image.open(asset_1_11) as im2:
            self.assertEqual(im2.format, "PNG")
            self.assertEqual(im2.size, (1100, 372))

    def test_search_sheet_structure_merges_cf_and_107_rows(self) -> None:
        wb = self._require_repaired_wb(data_only=False)
        ws = wb["檢索"]

        self.assertEqual(ws.freeze_panes, "A6")
        self.assertIsNotNone(ws.auto_filter.ref)
        self.assertEqual(ws.auto_filter.ref.replace("$", ""), "A5:N112")

        actual_merges = {str(r).replace("$", "") for r in ws.merged_cells.ranges}
        expected_merges = {
            "A1:B1", "A2:B2", "A3:B3", "A4:B4",
            "C1:N1", "C2:N2", "C3:N3", "C4:N4",
        }
        self.assertEqual(actual_merges, expected_merges)

        meta_labels = [ws.cell(r, 1).value for r in range(1, 5)]
        self.assertEqual(meta_labels, ["專案代號：", "客戶別：", "日期：", "摘要："])

        headers = [ws.cell(5, c).value for c in range(1, 15)]
        self.assertEqual(headers, EXPECTED_SEARCH_HEADERS)

        sns = [ws.cell(r, 1).value for r in range(6, 113)]
        self.assertEqual(sns, EXPECTED_ALL_SNS)
        # Ensure no extra SN rows after row 112
        for r in range(113, ws.max_row + 1):
            self.assertIsNone(ws.cell(r, 1).value, f"Unexpected SN at row {r}")

        # Category normalization in col B & default Check in col F
        for r in range(6, 113):
            sn = ws.cell(r, 1).value
            cid = int(str(sn).split("-", 1)[0])
            exp_cat = CATEGORY_BY_ID[cid][0]
            self.assertEqual(ws.cell(r, 2).value, exp_cat, f"Category mismatch at {sn}")
            exp_check = "Y" if sn in EXPECTED_DEFAULT_CHECKED_Y else "N"
            self.assertEqual(ws.cell(r, 6).value, exp_check, f"Check flag mismatch at {sn}")

        # Conditional formatting ONLY on F6:F112 (never F5)
        cf_list = list(ws.conditional_formatting)
        self.assertGreater(len(cf_list), 0, "Expected conditional formatting on 檢索 F6:F112")
        for cf in cf_list:
            sqref = str(cf.sqref).replace("$", "").strip()
            self.assertEqual(sqref, "F6:F112", f"Unexpected CF range: {sqref}")

    def test_no_formula_errors_and_dynamic_formulas_resolve_to_sources(self) -> None:
        wb = self._require_repaired_wb(data_only=False)
        wb_val = self._require_repaired_wb(data_only=True)

        # Zero Excel error tokens in any cell across all 11 sheets (formula & cached)
        for book_label, book in (("formula", wb), ("cached", wb_val)):
            for sname in book.sheetnames:
                ws = book[sname]
                for row in ws.iter_rows(values_only=True):
                    for val in row:
                        if isinstance(val, str):
                            for err in EXCEL_ERROR_TOKENS:
                                self.assertNotIn(
                                    err,
                                    val,
                                    f"Found {err} in {book_label} sheet '{sname}': {val!r}",
                                )

        ws_search = wb["檢索"]
        ws_search_val = wb_val["檢索"]
        has_cached_values = ws_search_val["C6"].value is not None

        # Columns C:E (3..5), G:K (7..11), M:N (13..14) must be dynamic formulas
        formula_cols = (3, 4, 5, 7, 8, 9, 10, 11, 13, 14)
        # Map search col -> source col index in category sheet
        col_map = {
            3: 2,   # B 零件/應用場景
            4: 3,   # C 材質細項
            5: 4,   # D 製程/表面處理
            7: 5,   # E Check Point
            8: 6,   # F 風險失效
            9: 7,   # G 建議驗證測試
            10: 8,  # H 工業標準
            11: 9,  # I 設計/檢驗準則
            13: 11, # K 失效機制/案例說明
            14: 12, # L 資料確認狀態
        }

        for r in range(6, 113):
            sn = str(ws_search.cell(r, 1).value)
            cid, no_s = sn.split("-", 1)
            src_sheet_name = CATEGORY_BY_ID[int(cid)][1]
            src_ws = wb[src_sheet_name]
            src_row = int(no_s) + 1
            self.assertEqual(src_ws.cell(src_row, 1).value, int(no_s))
            is_checked_y = ws_search.cell(r, 6).value == "Y"

            for c in formula_cols:
                f_str = ws_search.cell(r, c).value
                self.assertIsInstance(f_str, str, f"Expected formula string at {sn} col {c}")
                self.assertTrue(f_str.startswith("="), f"Not a formula at {sn} col {c}: {f_str!r}")
                self.assertIn(src_sheet_name, f_str, f"Formula at {sn} col {c} missing source sheet {src_sheet_name}")

                evaluated = _norm_str(_eval_excel_expr(f_str, wb, ws_search))
                src_val = _norm_str(src_ws.cell(src_row, col_map[c]).value)
                expected = src_val if (c in (3, 4, 5, 14) or is_checked_y) else ""
                self.assertEqual(
                    evaluated,
                    expected,
                    f"Formula eval mismatch at {sn} col {c}: {f_str!r}",
                )

                if has_cached_values:
                    cached_raw = ws_search_val.cell(r, c).value
                    if c in (3, 4, 5, 14) or (is_checked_y and expected != ""):
                        self.assertIsNotNone(cached_raw, f"Missing cached <v> at {sn} col {c}")
                    if cached_raw is not None:
                        self.assertEqual(_norm_str(cached_raw), expected, f"Cached <v> mismatch at {sn} col {c}")

    def test_comments_extracted_to_k_and_zero_latex_or_typos(self) -> None:
        wb = self._require_repaired_wb(data_only=False)

        extracted_count = 0
        for cid, _cname, sname, count in CATEGORY_SPECS:
            ws = wb[sname]
            for r in range(2, count + 2):
                sn = f"{cid}-{ws.cell(r, 1).value}"
                k_val = _norm_str(ws.cell(r, 11).value).strip()
                f_comment = ws.cell(r, 6).comment
                if sn in EXPECTED_MISSING_COMMENT_SNS:
                    self.assertEqual(k_val, "", f"Expected empty K for missing-comment {sn}")
                else:
                    self.assertNotEqual(k_val, "", f"Expected non-empty K for {sn}")
                    self.assertFalse(
                        k_val.startswith("Jason Lin"),
                        f"Author prefix not stripped in K at {sn}: {k_val[:40]!r}",
                    )
                    self.assertIsNotNone(f_comment, f"Expected F-column comment preserved at {sn}")
                    extracted_count += 1
        self.assertEqual(extracted_count, 103)

        # Scan all cells & comments across all 11 sheets for leftover LaTeX / backslash typo
        for sname in wb.sheetnames:
            ws = wb[sname]
            for row in ws.iter_rows():
                for cell in row:
                    texts_to_check: list[tuple[str, str]] = []
                    if isinstance(cell.value, str) and not cell.value.startswith("="):
                        texts_to_check.append(("cell", cell.value))
                    if cell.comment and cell.comment.text:
                        texts_to_check.append(("comment", cell.comment.text))
                    for kind, text in texts_to_check:
                        self.assertIsNone(
                            LATEX_DOLLAR_RE.search(text),
                            f"Leftover $...$ LaTeX in {sname}!{cell.coordinate} ({kind}): {text!r}",
                        )
                        self.assertIsNone(
                            LATEX_CMD_RE.search(text),
                            f"Leftover LaTeX command in {sname}!{cell.coordinate} ({kind}): {text!r}",
                        )
                        self.assertNotIn(
                            "易\\受環溫",
                            text,
                            f"Leftover backslash typo in {sname}!{cell.coordinate} ({kind})",
                        )
                        self.assertNotIn("BCH133", text, f"Unfixed BCH133 typo in {sname}!{cell.coordinate}")
                        self.assertNotIn("鹽務測試", text, f"Unfixed 鹽務測試 typo in {sname}!{cell.coordinate}")
                        self.assertNotIn("落求測試", text, f"Unfixed 落求測試 typo in {sname}!{cell.coordinate}")

        # Specific typo & normalization checks
        ws_metal = wb["(1) 金屬"]
        for r in range(2, 6):
            val = _norm_str(ws_metal.cell(r, 2).value)
            self.assertIn("Pogo Pin", val)
            self.assertNotIn("Pogo pin", val)
        self.assertIn("BHC133", _norm_str(ws_metal.cell(2, 10).value))
        self.assertIn("BHC133", _norm_str(ws_metal.cell(4, 10).value))

        ws_cable = wb["(5) 線材接頭"]
        self.assertIn("鹽霧測試", _norm_str(ws_cable.cell(10, 7).value))

        ws_hist = wb["履歷"]
        hist_m = _norm_str(ws_hist.cell(14, 2).value)
        self.assertIn("(6) PCB.FPC", hist_m)
        self.assertNotIn("(8) FPC", hist_m)
        hist_s = _norm_str(ws_hist.cell(20, 2).value)
        self.assertIn("落球測試", hist_s)
        self.assertEqual(_norm_str(ws_hist.cell(21, 1).value).strip(), "T")
        self.assertNotEqual(_norm_str(ws_hist.cell(21, 2).value).strip(), "")

        # Standalone ALL case normalized while preserving ALL-ESD敏感器件
        ws_ee = wb["(8) EE"]
        self.assertIn("ALL-ESD敏感器件", _norm_str(ws_ee.cell(13, 2).value))
        for cid, _cname, sname, count in CATEGORY_SPECS:
            ws = wb[sname]
            for r in range(2, count + 2):
                for c in (2, 3, 4):
                    v = _norm_str(ws.cell(r, c).value).strip()
                    self.assertNotIn(v, ("all", "All"), f"Unnormalized '{v}' in {sname}!R{r}C{c}")

    def test_pending_ce_flags_summary_sheet_and_no_fabricated_data(self) -> None:
        wb = self._require_repaired_wb(data_only=False)

        actual_pending_sns: set[str] = set()
        by_sn: dict[str, tuple[Any, int]] = {}
        for cid, _cname, sname, count in CATEGORY_SPECS:
            ws = wb[sname]
            for r in range(2, count + 2):
                sn = f"{cid}-{ws.cell(r, 1).value}"
                by_sn[sn] = (ws, r)
                status = _norm_str(ws.cell(r, 12).value).strip()
                if "[待CE確認]" in status:
                    actual_pending_sns.add(sn)
                else:
                    self.assertEqual(status, "已確認", f"Unexpected review status at {sn}: {status!r}")

        self.assertEqual(len(actual_pending_sns), 27)
        self.assertEqual(actual_pending_sns, EXPECTED_PENDING_SNS)

        # Summary sheet 待CE確認清單
        ws_pending = wb["待CE確認清單"]
        headers = [ws_pending.cell(1, c).value for c in range(1, 8)]
        self.assertEqual(headers, EXPECTED_PENDING_SUMMARY_HEADERS)

        listed_sns = [
            _norm_str(ws_pending.cell(r, 1).value).strip()
            for r in range(2, ws_pending.max_row + 1)
            if _norm_str(ws_pending.cell(r, 1).value).strip()
        ]
        self.assertEqual(len(listed_sns), 27)
        self.assertEqual(set(listed_sns), EXPECTED_PENDING_SNS)

        # Zero fabricated standards, tests, or criteria
        for sn in EXPECTED_EMPTY_STD_SNS:
            ws, r = by_sn[sn]
            self.assertEqual(_norm_str(ws.cell(r, 8).value).strip(), "", f"Fabricated 工業標準 at {sn}")
        for sn in EXPECTED_EMPTY_TEST_SNS:
            ws, r = by_sn[sn]
            self.assertEqual(_norm_str(ws.cell(r, 7).value).strip(), "", f"Fabricated 建議驗證測試 at {sn}")
        for sn in EXPECTED_EMPTY_CRIT_SNS:
            ws, r = by_sn[sn]
            self.assertEqual(_norm_str(ws.cell(r, 9).value).strip(), "", f"Fabricated 設計/檢驗準則 at {sn}")

        # 5-2..5-6 authoritative source values preserved + conflict documented in col M
        ws_cable = wb["(5) 線材接頭"]
        for r in (3, 4, 5):  # 5-2..5-4
            self.assertEqual([ws_cable.cell(r, c).value for c in (2, 3, 4)], ["Cable", "ALL", "ALL"])
            self.assertNotEqual(_norm_str(ws_cable.cell(r, 13).value).strip(), "")
        for r in (6, 7):  # 5-5..5-6
            self.assertEqual([ws_cable.cell(r, c).value for c in (2, 3, 4)], ["Connector", "ALL", "ALL"])
            self.assertNotEqual(_norm_str(ws_cable.cell(r, 13).value).strip(), "")

    def test_checklist_json_schema_and_counts(self) -> None:
        self.assertTrue(CHECKLIST_JSON.is_file(), f"Missing checklist.json: {CHECKLIST_JSON}")
        raw = json.loads(CHECKLIST_JSON.read_text(encoding="utf-8"))
        if isinstance(raw, dict) and "items" in raw:
            items = raw["items"]
        elif isinstance(raw, list):
            items = raw
        else:
            self.fail(f"Unexpected checklist.json root type: {type(raw)}")
            return

        src_name = str(raw.get("source_workbook") or "") if isinstance(raw, dict) else ""
        is_ssot_source = (
            isinstance(raw, dict)
            and raw.get("workbook_format") == "ssot_xlsx"
        ) or ("SSOT" in src_name)
        is_rev_t = isinstance(raw, dict) and raw.get("workbook_version") == "T"
        self.assertEqual(len(items), 119 if is_rev_t else 107)
        seen_sns: list[str] = []
        pending_sns: set[str] = set()
        if is_ssot_source:
            ssot_path = CHECKLIST_DIR / src_name
            wb = openpyxl.load_workbook(ssot_path, data_only=False)
            ws_ssot = wb["Checklist_DB"]
            ssot_by_sn = {
                _norm_str(ws_ssot.cell(r, 1).value): r
                for r in range(2, ws_ssot.max_row + 1)
                if ws_ssot.cell(r, 1).value
            }
        else:
            wb = self._require_repaired_wb(data_only=False)
            ws_ssot = None
            ssot_by_sn = {}

        for item in items:
            self.assertIsInstance(item, dict)
            missing_keys = JSON_REQUIRED_KEYS - set(item.keys())
            self.assertEqual(missing_keys, set(), f"Missing keys in {item.get('sn')}: {missing_keys}")

            sn = item["sn"]
            seen_sns.append(sn)
            cid = item["category_id"]
            no = item["no"]
            self.assertEqual(sn, f"{cid}-{no}")
            exp_cname, exp_sname, _count = CATEGORY_BY_ID.get(cid, ("輔材/膠黏劑", "(9) 輔材/膠黏劑", 1))
            self.assertEqual(item["category_name"], exp_cname)
            if is_ssot_source:
                self.assertIn(item["sheet_name"], (exp_sname, "Checklist_DB"))
            else:
                self.assertEqual(item["sheet_name"], exp_sname)
            self.assertIsInstance(item["pending_reasons"], list)
            self.assertIsInstance(item["images"], list)
            self.assertIsInstance(item["default_checked"], bool)
            self.assertEqual(item["default_checked"], sn in EXPECTED_DEFAULT_CHECKED_Y)

            if item["is_pending_ce"]:
                pending_sns.add(sn)
                if is_ssot_source:
                    self.assertTrue(
                        any(tok in item["review_status"] for tok in ("待CE確認", "待CE/EE確認", "待覆核")),
                        f"Unexpected pending status at {sn}: {item['review_status']}",
                    )
                else:
                    self.assertIn("[待CE確認]", item["review_status"])
                self.assertGreater(len(item["pending_reasons"]), 0)
            else:
                if is_ssot_source:
                    self.assertTrue(item["review_status"].startswith("已確認"))
                else:
                    self.assertEqual(item["review_status"], "已確認")
                self.assertEqual(item["pending_reasons"], [])

            if sn in EXPECTED_MISSING_COMMENT_SNS and not is_ssot_source:
                self.assertEqual(item["lesson_learn"].strip(), "")
            else:
                self.assertNotEqual(item["lesson_learn"].strip(), "")

            if is_ssot_source and ws_ssot is not None:
                r = ssot_by_sn[sn]
                self.assertEqual(item["part_scenario"], _norm_str(ws_ssot.cell(r, 3).value))
                self.assertEqual(item["material_detail"], _norm_str(ws_ssot.cell(r, 4).value))
                self.assertEqual(item["process_finish"], _norm_str(ws_ssot.cell(r, 5).value))
                self.assertEqual(item["check_point"], _norm_str(ws_ssot.cell(r, 6).value))
                self.assertEqual(item["failure_risk"], _norm_str(ws_ssot.cell(r, 7).value))
                self.assertEqual(item["suggested_tests"], _norm_str(ws_ssot.cell(r, 8).value))
                self.assertEqual(item["industrial_standards"], _norm_str(ws_ssot.cell(r, 9).value))
                self.assertEqual(item["design_criteria"], _norm_str(ws_ssot.cell(r, 10).value))
                self.assertEqual(item["lesson_learn"], _norm_str(ws_ssot.cell(r, 11).value))
                self.assertEqual(item["reference_models"], _norm_str(ws_ssot.cell(r, 12).value))
                self.assertEqual(item["review_status"], _norm_str(ws_ssot.cell(r, 15).value))
            else:
                # Cross-check against repaired Excel authoritative category sheet
                ws = wb[exp_sname]
                r = no + 1
                self.assertEqual(item["part_scenario"], _norm_str(ws.cell(r, 2).value))
                self.assertEqual(item["material_detail"], _norm_str(ws.cell(r, 3).value))
                self.assertEqual(item["process_finish"], _norm_str(ws.cell(r, 4).value))
                self.assertEqual(item["check_point"], _norm_str(ws.cell(r, 5).value))
                self.assertEqual(item["failure_risk"], _norm_str(ws.cell(r, 6).value))
                self.assertEqual(item["suggested_tests"], _norm_str(ws.cell(r, 7).value))
                self.assertEqual(item["industrial_standards"], _norm_str(ws.cell(r, 8).value))
                self.assertEqual(item["design_criteria"], _norm_str(ws.cell(r, 9).value))
                self.assertEqual(item["reference_models"], _norm_str(ws.cell(r, 10).value))
                self.assertEqual(item["lesson_learn"], _norm_str(ws.cell(r, 11).value))
                self.assertEqual(item["review_status"], _norm_str(ws.cell(r, 12).value))

            for k, v in item.items():
                if isinstance(v, str):
                    self.assertIsNone(LATEX_DOLLAR_RE.search(v), f"LaTeX in JSON {sn}.{k}: {v!r}")

        if is_rev_t:
            expected_t_sns = sorted(
                EXPECTED_ALL_SNS
                + ["1-29", "1-30", "1-31", "1-32", "2-33", "2-34", "3-8", "5-10", "5-11", "6-14", "6-15", "9-1"],
                key=lambda s: tuple(int(x) for x in s.split("-")),
            )
            self.assertEqual(seen_sns, expected_t_sns)
        else:
            self.assertEqual(seen_sns, EXPECTED_ALL_SNS)
        if is_ssot_source:
            self.assertEqual(len(pending_sns), 0)
            self.assertEqual(pending_sns, set())
        else:
            self.assertEqual(len(pending_sns), 27)
            self.assertEqual(pending_sns, EXPECTED_PENDING_SNS)

        by_sn_item = {it["sn"]: it for it in items}
        self.assertIn("assets/img_1_2_pogo_deflection.png", by_sn_item["1-2"]["images"])
        self.assertIn("assets/img_1_11_ni_release.png", by_sn_item["1-11"]["images"])


if __name__ == "__main__":
    unittest.main()
