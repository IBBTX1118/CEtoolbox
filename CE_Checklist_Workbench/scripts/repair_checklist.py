"""Stage 1: Repair CE Design Review Checklist Excel workbook & export checklist.json.

Strictly read-only on the original `.xlsm` source file:
  Checklist/CE Design Review Checklist -Material Application_S.xlsm

Outputs:
  - Checklist/CE Design Review Checklist -Material Application_S_Repaired.xlsx
  - CE_Checklist_Workbench/data/checklist.json
  - CE_Checklist_Workbench/assets/img_1_2_pogo_deflection.png
  - CE_Checklist_Workbench/assets/img_1_11_ni_release.png
"""

from __future__ import annotations

import argparse
from copy import copy
import datetime as dt
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image

WORKBENCH_DIR = Path(__file__).resolve().parents[1]
REPO_ROOT = WORKBENCH_DIR.parent
CHECKLIST_DIR = WORKBENCH_DIR / "Checklist"
ORIGINAL_XLSM = CHECKLIST_DIR / "CE Design Review Checklist -Material Application_S.xlsm"
REPAIRED_XLSX = CHECKLIST_DIR / "CE Design Review Checklist -Material Application_S_Repaired.xlsx"
DATA_DIR = WORKBENCH_DIR / "data"
ASSETS_DIR = WORKBENCH_DIR / "assets"
CHECKLIST_JSON = DATA_DIR / "checklist.json"

IMG_1_2_PATH = ASSETS_DIR / "img_1_2_pogo_deflection.png"
IMG_1_11_PATH = ASSETS_DIR / "img_1_11_ni_release.png"

CATEGORY_SPECS: list[tuple[int, str, str, int]] = [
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

CATEGORY_EXTRA_HEADERS = [
    (11, "失效機制/案例說明"),
    (12, "資料確認狀態"),
    (13, "備註/原註解作者"),
]

SEARCH_HEADERS = [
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

PENDING_SHEET_NAME = "待CE確認清單"
PENDING_HEADERS = [
    "SN",
    "來源工作表",
    "零件/應用場景",
    "Check Point",
    "待確認類別",
    "現況與衝突/缺漏說明",
    "建議CE確認動作",
]

DEFAULT_CHECKED_Y = {"1-1", "1-5", "1-9"}

LATEX_REPLACEMENTS: list[tuple[str, str]] = [
    (
        r"$2Ag + H_2S + 1/2O_2 \rightarrow Ag_2S (黑色) + H_2O$",
        "2Ag + H₂S + ½O₂ → Ag₂S (黑色) + H₂O",
    ),
    (r"$10^{10} \text{個}/cm^2$", "10¹⁰ 個/cm²"),
    (r"$\pm 2^\circ C$", "±2°C"),
    (r"$>100^\circ C$", ">100°C"),
    (r"$R \ge 0.3mm$", "R ≥ 0.3mm"),
    (r"$\rightarrow$", "→"),
    (r"$R-COO-R'$", "R-COO-R'"),
    (r"$H_2O$", "H₂O"),
    (r"$Ag^+$", "Ag⁺"),
    (r"$Ag$", "Ag"),
    (r"$L_0$", "L₀"),
    (r"$D$", "D"),
    (r"$Cl^-$", "Cl⁻"),
    (r"$TiO_2$", "TiO₂"),
    (r"$K_t$", "Kₜ"),
    (r"$NO_x$", "NOₓ"),
    (r"易\受環溫", "易受環溫"),
]

AUTHOR_PREFIX_RE = re.compile(r"^\s*Jason Lin\s*\(QA_CE-林育誠\)\s*:\s*\n?")
POGO_PIN_RE = re.compile(r"Pogo\s*pin", re.IGNORECASE)
LATEX_DOLLAR_RE = re.compile(r"\$[^$\n]+\$")
LATEX_CMD_RE = re.compile(r"\\(?:rightarrow|circ|pm|text|ge|le|times)\b")


def _clean_text(text: str | None) -> str:
    if text is None:
        return ""
    out = str(text)
    for src, dst in LATEX_REPLACEMENTS:
        out = out.replace(src, dst)
    return out


def _strip_author_prefix(text: str) -> str:
    return AUTHOR_PREFIX_RE.sub("", text).strip()


def _norm_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def _cell_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val)


def _estimate_row_height(texts_and_widths: list[tuple[str, float]], min_h: float = 24.0, max_h: float = 340.0) -> float:
    max_lines = 1
    for txt, col_w in texts_and_widths:
        if not txt:
            continue
        effective_chars = max(8.0, (col_w - 2.0) * 0.85)
        lines = 0
        for para in txt.splitlines() or [""]:
            # Approximate CJK char as ~1.7x narrow char width
            weighted_len = sum(1.7 if ord(ch) > 127 else 1.0 for ch in para)
            lines += max(1, math.ceil(weighted_len / effective_chars))
        if lines > max_lines:
            max_lines = lines
    return float(max(min_h, min(max_h, max_lines * 16.5 + 8.0)))


def extract_embedded_images(xlsm_path: Path) -> None:
    """Extract the two embedded PNGs from original .xlsm to CE_Checklist_Workbench/assets."""
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(xlsm_path, "r") as zf:
        img2_bytes = zf.read("xl/media/image2.png")  # G3 (1-2), 811x736
        img1_bytes = zf.read("xl/media/image1.png")  # H12 (1-11), 1100x372

    IMG_1_2_PATH.write_bytes(img2_bytes)
    IMG_1_11_PATH.write_bytes(img1_bytes)

    with Image.open(IMG_1_2_PATH) as im:
        assert im.size == (811, 736), f"Unexpected 1-2 image size: {im.size}"
    with Image.open(IMG_1_11_PATH) as im:
        assert im.size == (1100, 372), f"Unexpected 1-11 image size: {im.size}"


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _capture_original_search_snapshot(ws_search) -> dict[str, dict[str, Any]]:
    snapshot: dict[str, dict[str, Any]] = {}
    for r in range(6, ws_search.max_row + 1):
        sn = _norm_str(ws_search.cell(r, 1).value)
        if not sn:
            continue
        snapshot[sn] = {
            "category": _norm_str(ws_search.cell(r, 2).value),
            "part_scenario": _norm_str(ws_search.cell(r, 3).value),
            "material_detail": _norm_str(ws_search.cell(r, 4).value),
            "process_finish": _norm_str(ws_search.cell(r, 5).value),
            "check": _norm_str(ws_search.cell(r, 6).value) or "N",
            "action": ws_search.cell(r, 12).value,
        }
    return snapshot


def _repair_history_sheet(ws_hist) -> None:
    # M version (row 14): (8) FPC -> (6) PCB.FPC
    m_cell = ws_hist.cell(14, 2)
    if m_cell.value:
        m_cell.value = str(m_cell.value).replace("(8) FPC", "(6) PCB.FPC")

    # S version (row 20): 落求測試 -> 落球測試
    s_cell = ws_hist.cell(20, 2)
    if s_cell.value:
        s_cell.value = str(s_cell.value).replace("落求測試", "落球測試")

    # Add T version at row 21
    t_notes = (
        "1. 補齊「檢索」分頁遺漏之18筆項目(5-7~5-9、7-1~7-3、8-1~8-12)，改為全動態跨表公式並修復條件格式(F6:F112)\n"
        "2. 將8張分類表F欄103則失效機制/案例說明註解提取至K欄，清理LaTeX語法為Unicode並修正錯字(BHC133、鹽霧測試、落球測試、Pogo Pin、ALL)\n"
        "3. 新增L欄「資料確認狀態」、M欄「備註/原註解作者」與第11張分頁「待CE確認清單」(明確標記27筆待CE確認項目，不編造數據)\n"
        "4. 轉存為無巨集.xlsx格式並預先設定自動換行與計算列高"
    )
    ws_hist.cell(21, 1).value = "T"
    ws_hist.cell(21, 2).value = t_notes
    ws_hist.cell(21, 3).value = "QA_CE / 修補腳本"
    ws_hist.cell(21, 4).value = dt.datetime(2026, 12, 23)

    for c in range(1, 5):
        _copy_cell_style(ws_hist.cell(20, c), ws_hist.cell(21, c))
        align = copy(ws_hist.cell(21, c).alignment)
        align.wrap_text = True
        ws_hist.cell(21, c).alignment = align
    ws_hist.row_dimensions[21].height = 96.0


def _build_pending_info(
    sn: str,
    part_scenario: str,
    suggested_tests: str,
    industrial_standards: str,
    design_criteria: str,
    has_comment: bool,
    orig_search_snap: dict[str, dict[str, Any]],
) -> tuple[list[str], str, str, str]:
    """Return (reasons, category_tag, description, action_suggestion) for pending CE review."""
    reasons: list[str] = []
    tags: list[str] = []
    details: list[str] = []
    actions: list[str] = []

    if sn in {"5-2", "5-3", "5-4", "5-5", "5-6"}:
        snap = orig_search_snap.get(sn, {})
        reasons.append("檢索與(5)線材接頭歷史欄位差異")
        tags.append("跨表欄位差異")
        details.append(
            f"原檢索快照為「{snap.get('part_scenario', '')} / {snap.get('material_detail', '')} / {snap.get('process_finish', '')}」，"
            f"與(5)線材接頭來源表實值不同（疑似舊版插入3筆Cable造成編號位移）；修補版已以公式同步來源表並保留快照於M欄"
        )
        actions.append("請 CE 確認(5)線材接頭與原檢索快照以何者為準，並確認編號對應是否無誤")

    if not industrial_standards:
        reasons.append("缺工業標準")
        tags.append("缺工業標準")
        details.append("H欄「工業標準」空白")
        actions.append("請 CE 補充適用工業標準（或確認不適用標準並註記 N/A）")

    if not suggested_tests:
        reasons.append("缺建議驗證測試")
        tags.append("缺建議驗證測試")
        details.append("G欄「建議驗證測試」空白")
        actions.append("請 CE 補充建議驗證測試項目與條件")

    if not design_criteria:
        reasons.append("缺設計/檢驗準則")
        tags.append("缺設計/檢驗準則")
        details.append("I欄「設計/檢驗準則」空白")
        actions.append("請 CE 補充設計或檢驗合格準則")

    if sn in {"2-29", "2-30"}:
        reasons.append("2-29與2-30失效機制註解重複")
        tags.append("註解重複")
        details.append(
            "2-29(壓縮變形)與2-30(耐化學性)原F欄註解完全相同（皆為「焦耳熱效應 / 交聯密度」），疑似複製貼上錯誤"
        )
        actions.append("請 CE 釐清 2-30(耐化學性) 之正確失效機理並更新 K 欄與 F 欄註解")

    if not has_comment:
        reasons.append("缺原F欄失效機制註解")
        tags.append("缺原F欄註解")
        details.append("原工作簿F欄無失效機制/案例說明註解（K欄暫留空）")
        actions.append("請 CE 補齊此項目之失效物理/化學機理或過往案例說明")

    if sn == "8-7":
        reasons.append("I欄準則疑似誤貼8-8(PTC)內容")
        tags.append("欄位疑義(誤貼)")
        details.append(
            "項目為「FULL COLOR LED」，但 I 欄「設計/檢驗準則」內容為「需量測 PTC的初始R值與多次過流保護後的R值」，疑似誤貼 8-8(PTC) 準則"
        )
        actions.append("請 CE 與 EE 確認 8-7(FULL COLOR LED) 的正確 MSL/ESD 設計檢驗準則")

    if sn == "8-10":
        reasons.append("E/F欄語意重複(皆寫成品功能失效)")
        tags.append("欄位語意不清")
        details.append(
            "項目為「MLCC LCR Meter」，E欄(Check Point)與F欄(風險失效)皆僅填寫「成品功能失效」，語意不清"
        )
        actions.append("請 CE 與 EE 明確改寫 8-10 Check Point（如 MLCC 容值量測頻率/電壓/預熱條件確認）")

    return (
        reasons,
        " / ".join(tags),
        "；".join(details),
        "；".join(actions),
    )


def _repair_category_sheets(
    wb: openpyxl.Workbook,
    orig_search_snap: dict[str, dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    items: list[dict[str, Any]] = []
    pending_rows: list[dict[str, str]] = []

    for cid, cname, sname, exp_count in CATEGORY_SPECS:
        ws = wb[sname]

        # Add K, L, M headers copying style from J1
        j1 = ws.cell(1, 10)
        for col_idx, title in CATEGORY_EXTRA_HEADERS:
            hcell = ws.cell(1, col_idx)
            hcell.value = title
            _copy_cell_style(j1, hcell)

        # Column widths
        ws.column_dimensions["K"].width = 56.0
        ws.column_dimensions["L"].width = 34.0
        ws.column_dimensions["M"].width = 36.0
        ws.auto_filter.ref = f"A1:M{exp_count + 1}"

        for r in range(2, exp_count + 2):
            no_val = ws.cell(r, 1).value
            assert no_val == r - 1, f"Non-contiguous No. in {sname} row {r}: {no_val}"
            sn = f"{cid}-{no_val}"

            # Clean LaTeX & normalize typos across A..J
            for c in range(2, 11):
                cell = ws.cell(r, c)
                if isinstance(cell.value, str):
                    txt = _clean_text(cell.value)
                    if c in (2, 3, 4) and txt.strip().lower() == "all":
                        txt = "ALL"
                    if cid == 1 and c in (2, 5):
                        txt = POGO_PIN_RE.sub("Pogo Pin", txt)
                    if cid == 1 and no_val in (1, 3) and c == 10:
                        txt = txt.replace("BCH133", "BHC133")
                    if cid == 5 and no_val == 9 and c == 7:
                        txt = txt.replace("鹽務測試", "鹽霧測試")
                    cell.value = txt

            # Extract & clean F-column comment
            f_cell = ws.cell(r, 6)
            raw_comment = f_cell.comment
            has_comment = raw_comment is not None and bool(_norm_str(raw_comment.text))
            lesson_learn = ""
            orig_author = ""
            if raw_comment is not None:
                orig_author = _norm_str(raw_comment.author) or "Jason Lin (QA_CE-林育誠)"
                cleaned_cmt_text = _clean_text(raw_comment.text)
                new_cmt = Comment(cleaned_cmt_text, orig_author)
                new_cmt.width = getattr(raw_comment, "width", 360)
                new_cmt.height = getattr(raw_comment, "height", 240)
                f_cell.comment = new_cmt
                lesson_learn = _strip_author_prefix(cleaned_cmt_text)

            part_scenario = _cell_str(ws.cell(r, 2).value)
            material_detail = _cell_str(ws.cell(r, 3).value)
            process_finish = _cell_str(ws.cell(r, 4).value)
            check_point = _cell_str(ws.cell(r, 5).value)
            failure_risk = _cell_str(ws.cell(r, 6).value)
            suggested_tests = _cell_str(ws.cell(r, 7).value)
            industrial_standards = _cell_str(ws.cell(r, 8).value)
            design_criteria = _cell_str(ws.cell(r, 9).value)
            reference_models = _cell_str(ws.cell(r, 10).value)

            reasons, pending_tag, pending_desc, pending_action = _build_pending_info(
                sn=sn,
                part_scenario=part_scenario.strip(),
                suggested_tests=suggested_tests.strip(),
                industrial_standards=industrial_standards.strip(),
                design_criteria=design_criteria.strip(),
                has_comment=has_comment,
                orig_search_snap=orig_search_snap,
            )

            is_pending = len(reasons) > 0
            review_status = f"[待CE確認] {'；'.join(reasons)}" if is_pending else "已確認"

            note_parts: list[str] = []
            if orig_author:
                note_parts.append(f"原註解作者: {orig_author}")
            else:
                note_parts.append("原工作簿無F欄註解")
            if sn in {"5-2", "5-3", "5-4", "5-5", "5-6"}:
                snap = orig_search_snap.get(sn, {})
                note_parts.append(
                    f"原檢索快照差異: 原檢索B~D欄誤標為 [{snap.get('part_scenario', '')} / {snap.get('material_detail', '')} / {snap.get('process_finish', '')}]"
                )
            note_col_m = "\n".join(note_parts)

            ws.cell(r, 11).value = lesson_learn if lesson_learn else ""
            ws.cell(r, 12).value = review_status
            ws.cell(r, 13).value = note_col_m

            # Style K..M consistent with existing data cells + wrap_text
            template_data_cell = ws.cell(r, 6)
            for col_idx in (11, 12, 13):
                c_obj = ws.cell(r, col_idx)
                _copy_cell_style(template_data_cell, c_obj)
                c_obj.alignment = Alignment(
                    horizontal="left",
                    vertical="center",
                    wrap_text=True,
                )
                if col_idx == 12 and is_pending:
                    c_obj.font = Font(
                        name=template_data_cell.font.name or "微軟正黑體",
                        size=template_data_cell.font.size or 11,
                        bold=True,
                        color="9C0006",
                    )

            for col_idx in range(1, 11):
                c_obj = ws.cell(r, col_idx)
                al = copy(c_obj.alignment)
                al.wrap_text = True
                c_obj.alignment = al

            # Adjust row height cleanly
            col_pairs = [
                (str(ws.cell(r, col_idx).value or ""), ws.column_dimensions[get_column_letter(col_idx)].width or 14.0)
                for col_idx in range(1, 14)
            ]
            est_h = _estimate_row_height(col_pairs, min_h=26.0, max_h=340.0)
            curr_h = ws.row_dimensions[r].height or 0.0
            if est_h > curr_h:
                ws.row_dimensions[r].height = est_h

            images_list: list[str] = []
            if sn == "1-2":
                images_list.append("assets/img_1_2_pogo_deflection.png")
            elif sn == "1-11":
                images_list.append("assets/img_1_11_ni_release.png")

            items.append(
                {
                    "sn": sn,
                    "category_id": cid,
                    "category_name": cname,
                    "sheet_name": sname,
                    "no": int(no_val),
                    "part_scenario": part_scenario,
                    "material_detail": material_detail,
                    "process_finish": process_finish,
                    "check_point": check_point,
                    "failure_risk": failure_risk,
                    "suggested_tests": suggested_tests,
                    "industrial_standards": industrial_standards,
                    "design_criteria": design_criteria,
                    "reference_models": reference_models,
                    "lesson_learn": lesson_learn,
                    "review_status": review_status,
                    "is_pending_ce": is_pending,
                    "pending_reasons": reasons,
                    "images": images_list,
                    "default_checked": sn in DEFAULT_CHECKED_Y,
                }
            )

            if is_pending:
                pending_rows.append(
                    {
                        "sn": sn,
                        "sheet_name": sname,
                        "part_scenario": part_scenario,
                        "check_point": check_point,
                        "category_tag": pending_tag,
                        "description": pending_desc,
                        "action": pending_action,
                    }
                )

    return items, pending_rows


def _rebuild_search_sheet(
    wb: openpyxl.Workbook,
    items: list[dict[str, Any]],
    orig_search_snap: dict[str, dict[str, Any]],
) -> None:
    ws = wb["檢索"]

    # Unmerge existing C1:L4 and A1:B4, then re-create clean 8 separate merges
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    for r in range(1, 5):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=14)
        for c in (13, 14):
            _copy_cell_style(ws.cell(r, 12), ws.cell(r, c))

    # Row 5 headers (A5:N5)
    k5_template = ws.cell(5, 11)
    for idx, header_text in enumerate(SEARCH_HEADERS, start=1):
        cell = ws.cell(5, idx)
        cell.value = header_text
        if idx >= 12:
            _copy_cell_style(k5_template, cell)
        al = copy(cell.alignment)
        al.wrap_text = True
        cell.alignment = al

    ws.column_dimensions["M"].width = 56.0
    ws.column_dimensions["N"].width = 34.0

    # Clear any old rows >= 6 up to existing max_row
    old_max = max(ws.max_row, 112)
    for r in range(6, old_max + 1):
        for c in range(1, 15):
            ws.cell(r, c).value = None

    # Populate rows 6..112 (107 items)
    base_font = Font(name="微軟正黑體", size=11, bold=False)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for idx, item in enumerate(items):
        r = 6 + idx
        sn = item["sn"]
        sname = item["sheet_name"]
        cname = item["category_name"]
        snap = orig_search_snap.get(sn, {})
        check_val = "Y" if sn in DEFAULT_CHECKED_Y else "N"
        action_val = snap.get("action")

        ws.cell(r, 1).value = sn
        ws.cell(r, 2).value = cname
        ws.cell(r, 3).value = (
            f'=INDEX(\'{sname}\'!$B:$B, MATCH(VALUE(MID($A{r}, FIND("-", $A{r})+1, 10)), \'{sname}\'!$A:$A, 0))&""'
        )
        ws.cell(r, 4).value = (
            f'=INDEX(\'{sname}\'!$C:$C, MATCH(VALUE(MID($A{r}, FIND("-", $A{r})+1, 10)), \'{sname}\'!$A:$A, 0))&""'
        )
        ws.cell(r, 5).value = (
            f'=INDEX(\'{sname}\'!$D:$D, MATCH(VALUE(MID($A{r}, FIND("-", $A{r})+1, 10)), \'{sname}\'!$A:$A, 0))&""'
        )
        ws.cell(r, 6).value = check_val

        for c in (7, 8, 9, 10, 11, 13):
            col_ltr = get_column_letter(c)
            ws.cell(r, c).value = (
                f'=IF($F{r}="Y", INDEX(\'{sname}\'!$A:$M, '
                f'MATCH(VALUE(MID($A{r}, FIND("-", $A{r})+1, 10)), \'{sname}\'!$A:$A, 0), '
                f'MATCH({col_ltr}$5, \'{sname}\'!$1:$1, 0))&"", "")'
            )

        ws.cell(r, 12).value = action_val
        ws.cell(r, 14).value = (
            f'=INDEX(\'{sname}\'!$L:$L, MATCH(VALUE(MID($A{r}, FIND("-", $A{r})+1, 10)), \'{sname}\'!$A:$A, 0))&""'
        )

        for c in range(1, 15):
            cell = ws.cell(r, c)
            cell.font = copy(base_font)
            cell.fill = PatternFill(fill_type=None)
            cell.alignment = left_align if c in (7, 8, 9, 11, 12, 13, 14) else center_align

        if check_val == "Y":
            col_pairs = [
                (item["check_point"], 18.8),
                (item["failure_risk"], 48.8),
                (item["suggested_tests"], 48.8),
                (item["design_criteria"], 20.0),
                (item["lesson_learn"], 56.0),
                (item["review_status"], 34.0),
            ]
            ws.row_dimensions[r].height = _estimate_row_height(col_pairs, min_h=48.0, max_h=300.0)
        else:
            col_pairs = [
                (item["part_scenario"], 18.8),
                (item["material_detail"], 13.0),
                (item["process_finish"], 13.0),
                (item["review_status"], 34.0),
            ]
            ws.row_dimensions[r].height = _estimate_row_height(col_pairs, min_h=24.0, max_h=90.0)

    # Freeze panes & autofilter
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = "A5:N112"

    # Replace conditional formatting strictly on F6:F112
    ws.conditional_formatting._cf_rules.clear()
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    red_font = Font(color="9C0006", bold=True)
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    green_font = Font(color="006100", bold=True)

    ws.conditional_formatting.add(
        "F6:F112",
        CellIsRule(operator="equal", formula=['"Y"'], stopIfTrue=True, fill=red_fill, font=red_font),
    )
    ws.conditional_formatting.add(
        "F6:F112",
        CellIsRule(operator="equal", formula=['"N"'], stopIfTrue=True, fill=green_fill, font=green_font),
    )


def _create_pending_summary_sheet(
    wb: openpyxl.Workbook,
    pending_rows: list[dict[str, str]],
) -> None:
    if PENDING_SHEET_NAME in wb.sheetnames:
        del wb[PENDING_SHEET_NAME]
    ws = wb.create_sheet(title=PENDING_SHEET_NAME)

    header_fill = PatternFill(start_color="333F48", end_color="333F48", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=12, bold=True, color="FFFFFF")
    thin_side = Side(border_style="thin", color="D0D7DE")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    widths = [10.0, 18.0, 26.0, 26.0, 26.0, 56.0, 44.0]
    for idx, (title, width) in enumerate(zip(PENDING_HEADERS, widths), start=1):
        c = ws.cell(1, idx)
        c.value = title
        c.fill = copy(header_fill)
        c.font = copy(header_font)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = copy(cell_border)
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[1].height = 30.0

    data_font = Font(name="微軟正黑體", size=11)
    sn_font = Font(name="微軟正黑體", size=11, bold=True, color="9C0006")

    for row_offset, info in enumerate(pending_rows, start=2):
        values = [
            info["sn"],
            info["sheet_name"],
            info["part_scenario"],
            info["check_point"],
            info["category_tag"],
            info["description"],
            info["action"],
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row_offset, col_idx)
            cell.value = val
            cell.font = copy(sn_font if col_idx == 1 else data_font)
            cell.border = copy(cell_border)
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (1, 2) else "left",
                vertical="center",
                wrap_text=True,
            )
        ws.row_dimensions[row_offset].height = _estimate_row_height(
            list(zip(values, widths)), min_h=30.0, max_h=160.0
        )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(pending_rows) + 1}"


def _verify_saved_workbook(xlsx_path: Path) -> bool:
    """Verify repaired workbook invariants (images, comments, CF, no Excel errors)."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws_metal = wb["(1) 金屬"]
    if len(getattr(ws_metal, "_images", [])) != 2:
        return False

    coords = set()
    for im in ws_metal._images:
        anc = im.anchor
        if hasattr(anc, "_from"):
            coords.add(f"{get_column_letter(anc._from.col + 1)}{anc._from.row + 1}")
    if coords != {"G3", "H12"}:
        return False

    ws_search = wb["檢索"]
    cf_ranges = {str(cf.sqref).replace("$", "").strip() for cf in ws_search.conditional_formatting}
    if cf_ranges != {"F6:F112"}:
        return False

    comment_cnt = 0
    for _cid, _cname, sname, count in CATEGORY_SPECS:
        ws = wb[sname]
        for r in range(2, count + 2):
            if ws.cell(r, 6).comment is not None:
                comment_cnt += 1
    if comment_cnt != 103:
        return False

    # Verify cached values have no error tokens
    wb_val = openpyxl.load_workbook(xlsx_path, data_only=True)
    for sname in wb_val.sheetnames:
        ws = wb_val[sname]
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str):
                    for err in ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "#NUM!"):
                        if err in v:
                            return False
    return True


def _run_excel_com_recalc(xlsx_path: Path, timeout_sec: int = 20) -> bool:
    """Attempt headless Excel COM recalculation in an isolated subprocess with strict timeout.

    Restores backup automatically if COM fails, times out, or alters images/CF/comments.
    """
    backup_fd, backup_name = tempfile.mkstemp(suffix=".xlsx")
    os.close(backup_fd)
    backup_path = Path(backup_name)
    shutil.copy2(xlsx_path, backup_path)

    com_code = r"""
import os, sys, win32com.client, win32process
path = sys.argv[1]
pid_file = sys.argv[2]
app = None
wb = None
try:
    app = win32com.client.DispatchEx("Excel.Application")
    _, excel_pid = win32process.GetWindowThreadProcessId(app.Hwnd)
    with open(pid_file, "w", encoding="utf-8") as fh:
        fh.write(str(excel_pid))
    app.Visible = False
    app.DisplayAlerts = False
    app.AskToUpdateLinks = False
    app.ScreenUpdating = False
    app.EnableEvents = False
    wb = app.Workbooks.Open(path, UpdateLinks=0, ReadOnly=False)
    app.CalculateFullRebuild()
    wb.Save()
finally:
    if wb is not None:
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
    if app is not None:
        try:
            app.Quit()
        except Exception:
            pass
"""
    pid_fd, pid_name = tempfile.mkstemp(suffix=".pid")
    os.close(pid_fd)
    pid_path = Path(pid_name)
    try:
        proc = subprocess.run(
            [sys.executable, "-c", com_code, str(xlsx_path.resolve()), str(pid_path)],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
        if proc.returncode != 0:
            shutil.copy2(backup_path, xlsx_path)
            return False
        if not _verify_saved_workbook(xlsx_path):
            shutil.copy2(backup_path, xlsx_path)
            return False
        return True
    except (subprocess.TimeoutExpired, OSError):
        try:
            pid_txt = pid_path.read_text(encoding="utf-8").strip()
            if pid_txt.isdigit():
                subprocess.run(
                    ["taskkill", "/F", "/PID", pid_txt],
                    capture_output=True,
                    timeout=5,
                )
        except Exception:
            pass
        shutil.copy2(backup_path, xlsx_path)
        return False
    finally:
        pid_path.unlink(missing_ok=True)
        if backup_path.exists():
            backup_path.unlink(missing_ok=True)


def _atomic_write_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_suffix(".json.tmp")
    tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp_path, path)


def run_repair(skip_com: bool = False, com_timeout: int = 20) -> dict[str, Any]:
    if not ORIGINAL_XLSM.is_file():
        raise FileNotFoundError(f"Original workbook not found: {ORIGINAL_XLSM}")

    # 1. Extract embedded images
    extract_embedded_images(ORIGINAL_XLSM)

    # 2. Load original .xlsm read-only in memory (never overwrite original!)
    wb = openpyxl.load_workbook(ORIGINAL_XLSM, data_only=False)
    orig_search_snap = _capture_original_search_snapshot(wb["檢索"])

    # 3. Repair history, category sheets, search sheet, pending summary sheet
    _repair_history_sheet(wb["履歷"])
    items, pending_rows = _repair_category_sheets(wb, orig_search_snap)
    _rebuild_search_sheet(wb, items, orig_search_snap)
    _create_pending_summary_sheet(wb, pending_rows)

    # 4. Save repaired .xlsx cleanly (strip VBA automatically via .xlsx)
    REPAIRED_XLSX.parent.mkdir(parents=True, exist_ok=True)
    tmp_xlsx = REPAIRED_XLSX.with_name(REPAIRED_XLSX.stem + ".tmp.xlsx")
    wb.save(tmp_xlsx)
    os.replace(tmp_xlsx, REPAIRED_XLSX)

    if not _verify_saved_workbook(REPAIRED_XLSX):
        raise RuntimeError("Saved repaired workbook failed integrity verification")

    com_used = False
    if not skip_com:
        com_used = _run_excel_com_recalc(REPAIRED_XLSX, timeout_sec=com_timeout)

    # 5. Export structured checklist.json
    payload = {
        "schema_version": "1.0",
        "workbook_version": "T",
        "source_workbook": REPAIRED_XLSX.name,
        "total_count": len(items),
        "pending_ce_count": len(pending_rows),
        "com_recalculated": com_used,
        "items": items,
    }
    _atomic_write_json(CHECKLIST_JSON, payload)

    return {
        "repaired_xlsx": str(REPAIRED_XLSX),
        "checklist_json": str(CHECKLIST_JSON),
        "total_count": len(items),
        "pending_ce_count": len(pending_rows),
        "com_recalculated": com_used,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Repair CE Design Review Checklist workbook.")
    parser.add_argument("--skip-com", action="store_true", help="Skip headless Excel COM recalculation")
    parser.add_argument("--com-timeout", type=int, default=20, help="Timeout seconds for Excel COM recalc")
    args = parser.parse_args()

    result = run_repair(skip_com=args.skip_com, com_timeout=args.com_timeout)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
