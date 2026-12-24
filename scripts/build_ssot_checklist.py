"""Build the Single-Source-of-Truth (SSOT) CE Design Review Checklist .xlsx workbook.

Reads strictly read-only from the original `.xlsm` backup:
  Checklist/archive/CE Design Review Checklist -Material Application_S.xlsm

Outputs:
  - Checklist/CE Design Review Checklist -Material Application_T.xlsx
      Sheets: Checklist_DB (Excel Table SSOT), 參考圖示, 使用說明, 履歷
  - CE_Checklist_Workbench/data/checklist.json (schema v2.3, backward-compatible keys)
  - CE_Checklist_Workbench/assets/img_1_2_pogo_deflection.png
  - CE_Checklist_Workbench/assets/img_1_11_ni_release.png
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
import sys
from typing import Any

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

SCRIPT_DIR = Path(__file__).resolve().parent
WORKBENCH_DIR = SCRIPT_DIR.parent
REPO_ROOT = WORKBENCH_DIR.parent
if str(WORKBENCH_DIR) not in sys.path:
    sys.path.insert(0, str(WORKBENCH_DIR))

from scripts.repair_checklist import (
    ASSETS_DIR,
    CATEGORY_SPECS,
    CHECKLIST_DIR,
    CHECKLIST_JSON,
    DEFAULT_CHECKED_Y,
    IMG_1_2_PATH,
    IMG_1_11_PATH,
    POGO_PIN_RE,
    _atomic_write_json,
    _build_pending_info,
    _capture_original_search_snapshot,
    _cell_str,
    _clean_text,
    _estimate_row_height,
    _norm_str,
    _strip_author_prefix,
    extract_embedded_images,
)

ARCHIVE_ORIGINAL_XLSM = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S.xlsm"
SSOT_XLSX = CHECKLIST_DIR / "CE Design Review Checklist -Material Application_T.xlsx"

DB_SHEET_NAME = "Checklist_DB"
IMAGES_SHEET_NAME = "參考圖示"
GUIDE_SHEET_NAME = "使用說明"
HISTORY_SHEET_NAME = "履歷"

DB_COLUMNS: list[tuple[str, float]] = [
    ("SN", 10),
    ("分類", 14),
    ("零件/應用場景", 22),
    ("材質細項", 18),
    ("製程/表面處理", 18),
    ("Check Point", 28),
    ("風險失效", 34),
    ("建議驗證測試", 34),
    ("工業標準", 24),
    ("設計/檢驗準則", 36),
    ("失效機制/案例說明", 52),
    ("參考型號", 20),
    ("預設風險等級", 14),
    ("建議責任RD", 16),
    ("資料確認狀態", 26),
]

CATEGORY_NAMES = [c[1] for c in CATEGORY_SPECS] + ["輔材/膠黏劑"]
ALLOWED_SEVERITIES = ("High", "Medium", "Info")
ALLOWED_RD_ROLES = ("ME", "EE", "CMF", "SQE", "ID", "PKG", "CE")

# Visual tokens aligned with Partvera light engineering palette
FONT_NAME = "Microsoft JhengHei UI"
NAVY_FILL = PatternFill("solid", fgColor="1E3A6E")
SUB_FILL = PatternFill("solid", fgColor="EDF2FB")
ZEBRA_FILL = PatternFill("solid", fgColor="F7FAFF")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
AMBER_FILL = PatternFill("solid", fgColor="FFF4E0")
GREEN_FILL = PatternFill("solid", fgColor="E7F6EE")
RED_SOFT_FILL = PatternFill("solid", fgColor="FDECEC")
BLUE_SOFT_FILL = PatternFill("solid", fgColor="EAF1FC")
CARD_HEADER_FILL = PatternFill("solid", fgColor="2757BD")

THIN_BORDER = Border(
    left=Side(style="thin", color="D4DFEE"),
    right=Side(style="thin", color="D4DFEE"),
    top=Side(style="thin", color="D4DFEE"),
    bottom=Side(style="thin", color="D4DFEE"),
)

HDR_FONT = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT_NAME, size=9.5, color="142440")
SN_FONT = Font(name=FONT_NAME, size=9.5, bold=True, color="1E4AAB")
MUTED_FONT = Font(name=FONT_NAME, size=9, color="435570")
TITLE_FONT = Font(name=FONT_NAME, size=14, bold=True, color="142440")
SUBTITLE_FONT = Font(name=FONT_NAME, size=10, bold=True, color="1E4AAB")


def infer_default_owners(
    category_name: str,
    part_scenario: str,
    process_finish: str,
    check_point: str,
) -> list[str]:
    """Rule-based initial suggested RD roles (editable by CE during review)."""
    blob = " ".join((category_name, part_scenario, process_finish, check_point)).casefold()
    roles: list[str] = []

    def add(role: str) -> None:
        if role not in roles:
            roles.append(role)

    if category_name == "包裝":
        add("PKG")
        add("CE")
        return roles

    if category_name in ("PCB.FPC", "EE"):
        add("EE")
        if any(k in blob for k in ("fpc", "彎折", "補強板", "電池", "battery", "膨脹")):
            add("ME")
        if any(k in blob for k in ("esd", "燒錄", "殘膠", "吃錫", "smt", "msl")):
            add("SQE")
        return roles

    if category_name == "Switch":
        add("EE")
        add("ME")
        if "回收料" in blob:
            add("SQE")
        return roles

    if category_name == "皮革編織品":
        add("CMF")
        add("ME")
        return roles

    if category_name == "線材接頭":
        add("ME")
        if any(k in blob for k in ("usb", "眼圖", "阻抗", "含銀", "腐蝕", "ee")):
            add("EE")
        if any(k in blob for k in ("黃變", "tpu")):
            add("CMF")
        return roles

    if category_name == "塑膠橡膠":
        add("ME")
        if any(k in blob for k in ("噴漆", "iml", "色差", "黃變", "發黃", "油墨", "手感", "啞光", "淺色", "voc", "uv")):
            add("CMF")
        if any(k in blob for k in ("回收料", "水口", "含水率", "防火")):
            add("SQE")
        return roles

    # 金屬
    add("ME")
    if any(k in blob for k in ("外觀件", "陽極", "色差", "鍍真金")):
        add("CMF")
    if any(k in blob for k in ("電鍍", "有無添加鉛", "含ni", "含ag", "含al", "氫脆", "膜厚", "硬金", "滑牙", "生鏽")):
        add("SQE")
    if any(k in blob for k in ("pogo", "solid pin", "metal pin", "電腐蝕", "磁性干擾")):
        add("EE")
    return roles


def infer_default_severity(
    category_name: str,
    check_point: str,
    failure_risk: str,
    is_pending_ce: bool,
) -> str:
    """Initial baseline severity hint (CE can override per project)."""
    blob = f"{check_point} {failure_risk}".casefold()
    high_kw = (
        "斷裂",
        "開路",
        "短路",
        "電弧",
        "燒毀",
        "爆炸",
        "起火",
        "漏液",
        "安規",
        "法規",
        "禁售",
        "過敏",
        "鎳",
        "含ni",
        "防水",
        "腐蝕",
        "氫脆",
        "爆板",
        "盲孔",
        "esd",
        "擊穿",
        "脫落",
        "卡死",
    )
    if any(k in blob for k in high_kw):
        return "High"
    if category_name == "包裝" and not any(k in blob for k in ("阻塞", "刮傷")):
        return "Medium"
    if is_pending_ce:
        return "Medium"
    return "Medium"


def _normalize_ref_models(text: str) -> str:
    cleaned = _clean_text(text).strip()
    if cleaned:
        cleaned = cleaned.replace("BCH133", "BHC133")
    return cleaned


def _normalize_part_scenario(text: str) -> str:
    cleaned = _clean_text(text).strip()
    return POGO_PIN_RE.sub("Pogo Pin", cleaned)


# ==============================================================================
# Finalized resolutions for the 27 originally flagged items (Rev S finalized, 2026-12-23)
# Per CE confirmation: 待CE確認 sheet removed; all 107 rows finalized as 已確認.
# Where original standards were untraceable (不可考) or drafts were added,
# brief notes remain transparent without disguising drafts as historical cases.
# ==============================================================================
CURATED_CLOSED_CONFIRMED: dict[str, str] = {
    "5-5": "已確認（經核對原檔位移，確認以現有 (5) 線材接頭來源表 Connector / ALL / ALL 為準）",
    "5-6": "已確認（經核對原檔位移，確認以現有 (5) 線材接頭來源表 Connector / ALL / ALL 為準）",
    "2-29": "已確認（保留原 F 欄硫化交聯密度註解，已移除與 2-30 的重複疑慮）",
}

CURATED_DRAFTS: dict[str, dict[str, str]] = {
    # --- Group B: Duplicate / Missing failure mechanisms (3 items) ---
    "2-30": {
        "lesson_learn": (
            "【通用工程失效機理補充】\n"
            "溶脹與硬化降解 (Swelling & Degradation)：彈性體（LSR / Silicone / NBR）接觸人體油脂、防曬乳、化妝品或溶劑時，"
            "極性相近的小分子會滲入交聯網絡之間，導致體積膨脹、硬度下降或表面發黏；若選錯材質（如 Silicone 接觸非極性油酯或 NBR 接觸強極性溶劑），"
            "亦可能造成增塑劑/低分子析出、尺寸超差與密封力喪失，進而使防水氣密失效。"
        ),
        "status": "已確認（原重複註解已替換為通用機理說明）",
    },
    "2-31": {
        "lesson_learn": (
            "【通用工程失效機理補充】\n"
            "合模線毛邊與密封旁通 (Parting Line Flash Bypass)：射出/模壓成型模具分模面若磨損、鎖模力不足或排氣槽過深，"
            "會在 O-ring 內/外徑形成微米級溢料毛邊 (Flash)。當毛邊剛好位於密封壓縮接觸線（Sealing Line）上時，"
            "受壓後無法完全貼合溝槽表面，會形成微滲漏通道導致氣密/IPX7+ 測試失效。"
        ),
        "status": "已確認（原無註解，已補入通用機理說明）",
    },
    "1-24": {
        "lesson_learn": (
            "【通用工程失效機理補充】\n"
            "微動滑移與預緊力衰減 (Transverse Vibration Loosening)：螺絲在運輸或使用振動（特別是橫向剪力振動）下，"
            "螺牙接觸面與螺帽支撐面發生相對微滑移，使原本靠摩擦力維持的防鬆阻力瞬間喪失，產生旋轉退牙與夾緊力 (Clamp Load) 衰減；"
            "搭配塑膠殼體時亦可能因材料潛變加速鬆動，引發異音或結構分離。"
        ),
        "industrial_standards": "DIN 65151 / ISO 16130（Junker 振動測試）或廠內/客戶振動規範（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    # --- Group C: Non-EE missing industrial standards (9 more items) ---
    "1-23": {
        "industrial_standards": "ASTM B117 / ISO 9227（中性鹽霧 NSS）；人工汗液依廠內/客戶規範（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "1-25": {
        "industrial_standards": "ASTM D2244 / ISO 11664（色差 ΔE*）；視認條件依廠內限度樣（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "1-28": {
        "industrial_standards": "N/A（依廠內/客戶外觀鍍層規格）；膜厚/耐蝕可參考 ISO 2360 / ASTM B487（原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "5-2": {
        "industrial_standards": "N/A（依線材廠內/客戶拉力與外觀規格）；抗拉可參考 UL 758 / EIA-364（原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "5-3": {
        "industrial_standards": "USB-IF Compliance Specification（Eye Diagram / TDR 90Ω 差分阻抗，參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "5-4": {
        "industrial_standards": "ISO 4892 / ASTM G154（QUV 耐黃變）；水解/吐霜依廠內/客戶規格（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "6-13": {
        "industrial_standards": "IPC-6013（Flex PCB 補強板要求）；熱壓/剝離依廠內規格（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "7-2": {
        "industrial_standards": "N/A（依開關廠內壽命與高低溫阻值規格）；可參考 IEC 61058（原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "7-3": {
        "industrial_standards": "N/A（依開關機械壽命規格與廠內/客戶手感力值規範，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    # --- Group D: (8) EE 12 items ---
    "8-1": {
        "industrial_standards": "IPC-A-610 / J-STD-001（SMT 吃錫與焊接外觀）；依廠內錫膏規格（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-2": {
        "industrial_standards": "N/A（依元件 Datasheet 與廠內 IR 感測距離 Limit 規格，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-3": {
        "suggested_tests": "On-board RF 性能驗證（TX Power / RX Sensitivity）與產線 ESD 抽查（參考建議）",
        "industrial_standards": "IEC 61000-4-2（ESD 系統級）；RF 依各國認證/專案規格（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-4": {
        "suggested_tests": "FW/IC 匹配性交叉驗證（冷熱開機循環、異常掉電與 DFU 觸發再現測試，參考建議）",
        "industrial_standards": "N/A（依專案 FW/系統開機驗證規範，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-5": {
        "industrial_standards": "N/A（依專案 Touch 靈敏度與 FW/機構匹配規範，原標準不可考）",
        "design_criteria": "整機組裝完成後，須確認 FW 參數與感測墊機構間隙匹配，Touch 觸發成功率符合專案規格（依廠內規範）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-6": {
        "suggested_tests": "IC 來料底碼 (Bootloader/Code) 確認與 SMT 後燒錄讀回校驗（參考建議）",
        "industrial_standards": "N/A（依原廠燒錄規範與廠內 ICT/FCT 流程，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-7": {
        "suggested_tests": "SMT 前 MSL 拆封暴露時間與烘烤稽核；外包廠產線與測試站 ESD 防護點檢（參考建議）",
        "industrial_standards": "IPC/JEDEC J-STD-033（MSL 管控）；ANSI/ESD S20.20（產線 ESD 防護，參考建議，原標準不可考）",
        "design_criteria": "已移除原誤貼之 8-8(PTC) 準則；依廠內 EE 規範與元件 MSL 等級管控烘烤條件及外包廠 ESD 防護",
        "status": "已確認（已移除誤貼 PTC 準則，原標準不可考／依廠內 EE 規範）",
    },
    "8-8": {
        "suggested_tests": "依產線實際 Reflow 次數與過流保護測試次數，量測 PTC 初始與回復後 R 值曲線（參考建議）",
        "industrial_standards": "N/A（依 PTC 原廠 Datasheet 與廠內回復時間規格，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-9": {
        "suggested_tests": "Varistor 漏電流測試與額定/壓敏電壓確認（依元件規格，參考建議）",
        "industrial_standards": "IEC 61051 / UL 1449（Varistor 參考）；依元件 Datasheet（原標準不可考）",
        "lesson_learn": (
            "【通用工程失效機理補充】\n"
            "壓敏電阻 (Varistor) 若經歷多次突波衝擊或工作電壓餘裕不足，可能導致漏電流上升與劣化擊穿；"
            "於低功耗穿戴產品中會造成異常耗電甚至功能失效。"
        ),
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-10": {
        "check_point": "MLCC LCR Meter 量測條件與元件容值確認（原僅寫「成品功能失效」，依廠內 EE 規範／待實務補齊）",
        "suggested_tests": "依規格設定 LCR Meter 量測頻率／測試電壓與預熱回復條件量測 MLCC 容值/DF（參考建議）",
        "industrial_standards": "IEC 60384（固定電容器參考）或原廠 Datasheet 量測條件（原標準不可考）",
        "lesson_learn": (
            "【通用工程失效機理補充】\n"
            "MLCC（特別是 X5R/X7R 等高介電常數陶瓷電容）受 DC 偏壓、溫度及高溫回流老化（Aging）影響，"
            "量測條件不一致易造成誤判或實際有效容值不足導致功能異常；實際專案準則依廠內 EE 規範／待實務補齊。"
        ),
        "status": "已確認（依廠內 EE 規範／待實務補齊）",
    },
    "8-11": {
        "suggested_tests": "確認 Diode 工作電壓/逆向崩潰電壓規格與實測漏電流/耐壓抽檢（參考建議）",
        "industrial_standards": "N/A（依 Diode Datasheet 與專案電路降額規範，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
    "8-12": {
        "suggested_tests": "BOM 關鍵元件選型時核對原廠 HBM ESD 等級報告（≥1000V，依廠內 ESD 文件，參考建議）",
        "industrial_standards": "ANSI/ESDA/JEDEC JS-001（HBM ESD 分級）；廠內 ESD 規範（參考建議，原標準不可考）",
        "status": "已確認（原標準不可考，參考建議／廠內規範）",
    },
}


def _read_source_records(xlsm_path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[list[Any]]]:
    wb = openpyxl.load_workbook(xlsm_path, data_only=False, keep_vba=True)
    try:
        search_snapshot = _capture_original_search_snapshot(wb["檢索"])
        history_rows: list[list[Any]] = []
        ws_hist = wb["履歷"]
        for r in range(2, ws_hist.max_row + 1):
            vals = [ws_hist.cell(r, c).value for c in range(1, 5)]
            if any(v is not None and str(v).strip() != "" for v in vals):
                if str(vals[1] or "").strip():
                    vals[1] = (
                        str(vals[1])
                        .replace("新增落求測試", "新增落球測試")
                        .replace("(8) FPC分頁", "(6) PCB.FPC分頁")
                    )
                history_rows.append(vals)

        records: list[dict[str, Any]] = []
        pending_rows: list[dict[str, Any]] = []

        for cid, cname, sname, expected_cnt in CATEGORY_SPECS:
            ws = wb[sname]
            sheet_records = 0
            for r in range(2, ws.max_row + 1):
                no_raw = ws.cell(r, 1).value
                if no_raw is None or str(no_raw).strip() == "":
                    continue
                no_int = int(float(str(no_raw).strip()))
                sn = f"{cid}-{no_int}"
                sheet_records += 1

                part_scenario = _normalize_part_scenario(_cell_str(ws.cell(r, 2).value))
                material_detail = _clean_text(_cell_str(ws.cell(r, 3).value)).strip()
                process_finish = _clean_text(_cell_str(ws.cell(r, 4).value)).strip()
                check_point = _clean_text(_cell_str(ws.cell(r, 5).value)).strip()
                failure_risk = _clean_text(_cell_str(ws.cell(r, 6).value)).strip()
                suggested_tests = _clean_text(_cell_str(ws.cell(r, 7).value)).strip()
                industrial_standards = _clean_text(_cell_str(ws.cell(r, 8).value)).strip()
                design_criteria = _clean_text(_cell_str(ws.cell(r, 9).value)).strip()
                reference_models = _normalize_ref_models(_cell_str(ws.cell(r, 10).value))

                f_comment = ws.cell(r, 6).comment
                raw_comment = f_comment.text if f_comment else ""
                lesson_learn = _clean_text(_strip_author_prefix(raw_comment))

                if sn == "1-2":
                    lesson_learn = (lesson_learn + "\n\n【附圖說明】請見「參考圖示」分頁（1-2 Pogo Pin 偏擺角度示意圖 0±3°）。").strip()
                elif sn == "1-11":
                    lesson_learn = (lesson_learn + "\n\n【附圖說明】請見「參考圖示」分頁（1-11 鎳釋放測試標準對照表 EN 1811 / EN 12472 / PD CR 12471）。").strip()

                if sn in CURATED_CLOSED_CONFIRMED:
                    is_pending = False
                    pending_reasons: list[str] = []
                    review_status = CURATED_CLOSED_CONFIRMED[sn]
                elif sn in CURATED_DRAFTS:
                    draft = CURATED_DRAFTS[sn]
                    if "check_point" in draft:
                        check_point = draft["check_point"]
                    if "suggested_tests" in draft:
                        suggested_tests = draft["suggested_tests"]
                    if "industrial_standards" in draft:
                        industrial_standards = draft["industrial_standards"]
                    if "design_criteria" in draft:
                        design_criteria = draft["design_criteria"]
                    if "lesson_learn" in draft:
                        lesson_learn = draft["lesson_learn"]
                    is_pending = False
                    review_status = draft["status"]
                    pending_reasons = []
                else:
                    pending_reasons, pending_cat_tag, pending_detail, pending_action = _build_pending_info(
                        sn=sn,
                        part_scenario=part_scenario,
                        suggested_tests=suggested_tests,
                        industrial_standards=industrial_standards,
                        design_criteria=design_criteria,
                        has_comment=bool(f_comment and raw_comment.strip()),
                        orig_search_snap=search_snapshot,
                    )
                    is_pending = bool(pending_reasons)
                    review_status = (
                        f"[待CE確認] {'；'.join(pending_reasons)}"
                        if is_pending
                        else "已確認"
                    )
                    if is_pending:
                        pending_rows.append(
                            {
                                "sn": sn,
                                "category_name": cname,
                                "sheet_name": sname,
                                "part_scenario": part_scenario,
                                "check_point": check_point,
                                "pending_categories": pending_cat_tag,
                                "detail": pending_detail,
                                "suggested_action": pending_action,
                            }
                        )

                images: list[str] = []
                if sn == "1-2":
                    images.append("assets/img_1_2_pogo_deflection.png")
                elif sn == "1-11":
                    images.append("assets/img_1_11_ni_release.png")

                default_owners = infer_default_owners(cname, part_scenario, process_finish, check_point)
                default_severity = infer_default_severity(cname, check_point, failure_risk, is_pending)

                records.append(
                    {
                        "sn": sn,
                        "category_id": cid,
                        "category_name": cname,
                        "sheet_name": sname,
                        "no": no_int,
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
                        "pending_reasons": pending_reasons,
                        "images": images,
                        "default_checked": sn in DEFAULT_CHECKED_Y,
                        "default_severity": default_severity,
                        "default_owners": default_owners,
                        "action": "",
                    }
                )

            if sheet_records != expected_cnt:
                raise RuntimeError(f"Expected {expected_cnt} records in {sname}, got {sheet_records}")

        return records, pending_rows, history_rows
    finally:
        wb.close()


def _build_db_sheet(wb: openpyxl.Workbook, records: list[dict[str, Any]]) -> None:
    ws = wb.active
    ws.title = DB_SHEET_NAME
    ws.views.sheetView[0].showGridLines = True

    # Header row
    ws.row_dimensions[1].height = 30
    for col_idx, (title, width) in enumerate(DB_COLUMNS, start=1):
        c = ws.cell(1, col_idx, title)
        c.font = HDR_FONT
        c.fill = NAVY_FILL
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for row_idx, rec in enumerate(records, start=2):
        owners_str = ", ".join(rec["default_owners"])
        vals = [
            rec["sn"],
            rec["category_name"],
            rec["part_scenario"],
            rec["material_detail"],
            rec["process_finish"],
            rec["check_point"],
            rec["failure_risk"],
            rec["suggested_tests"],
            rec["industrial_standards"],
            rec["design_criteria"],
            rec["lesson_learn"],
            rec["reference_models"],
            rec["default_severity"],
            owners_str,
            rec["review_status"],
        ]
        zebra = ZEBRA_FILL if row_idx % 2 == 1 else WHITE_FILL
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row_idx, col_idx, val)
            cell.border = THIN_BORDER
            cell.fill = zebra
            cell.font = SN_FONT if col_idx == 1 else BODY_FONT
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (1, 2, 13, 14) else "left",
                vertical="top",
                wrap_text=True,
            )

        # Highlight subtle status cell
        sev_cell = ws.cell(row_idx, 13)
        if rec["default_severity"] == "High":
            sev_cell.fill = RED_SOFT_FILL
            sev_cell.font = Font(name=FONT_NAME, size=9, bold=True, color="AA3039")
        elif rec["default_severity"] == "Medium":
            sev_cell.fill = BLUE_SOFT_FILL
            sev_cell.font = Font(name=FONT_NAME, size=9, bold=True, color="1E4AAB")

        status_cell = ws.cell(row_idx, 15)
        if rec["is_pending_ce"]:
            status_cell.fill = AMBER_FILL
            status_cell.font = Font(name=FONT_NAME, size=9, color="85520F")
        else:
            status_cell.fill = GREEN_FILL
            status_cell.font = Font(name=FONT_NAME, size=9, color="13744D")

        ws.row_dimensions[row_idx].height = _estimate_row_height(
            [(str(v), DB_COLUMNS[i][1]) for i, v in enumerate(vals)],
            min_h=28.0,
            max_h=220.0,
        )

    last_row = len(records) + 1
    ws.freeze_panes = "A2"

    # Excel Table for true SSOT maintenance (auto-expands when appending rows)
    tbl = Table(displayName="tbl_ChecklistDB", ref=f"A1:O{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)

    # Data validations (allow blank for future rows, cover down to row 500)
    dv_cat = DataValidation(
        type="list",
        formula1=f'"{",".join(CATEGORY_NAMES)}"',
        allow_blank=False,
    )
    dv_cat.prompt = "請選擇標準分類（共 9 類）"
    ws.add_data_validation(dv_cat)
    dv_cat.add("B2:B500")

    dv_sev = DataValidation(
        type="list",
        formula1=f'"{",".join(ALLOWED_SEVERITIES)}"',
        allow_blank=False,
    )
    dv_sev.prompt = "預設風險等級：High / Medium / Info"
    ws.add_data_validation(dv_sev)
    dv_sev.add("M2:M500")

    dv_status = DataValidation(
        type="list",
        formula1='"已確認,[待CE確認]"',
        allow_blank=True,
    )
    dv_status.errorStyle = "warning"
    dv_status.prompt = "選擇「已確認」或以「[待CE確認] ...」說明待釐清事項"
    ws.add_data_validation(dv_status)
    dv_status.add("O2:O500")

    # Conditional formatting strictly on data rows O2:O500 (never touching header row 1)
    ws.conditional_formatting.add(
        "O2:O500",
        CellIsRule(
            operator="containsText",
            formula=['"待"'],
            fill=AMBER_FILL,
            font=Font(name=FONT_NAME, size=9, color="85520F"),
        ),
    )
    ws.conditional_formatting.add(
        "M2:M500",
        CellIsRule(
            operator="equal",
            formula=['"High"'],
            fill=RED_SOFT_FILL,
            font=Font(name=FONT_NAME, size=9, bold=True, color="AA3039"),
        ),
    )


def _build_pending_sheet(wb: openpyxl.Workbook, pending_rows: list[dict[str, Any]]) -> None:
    ws = wb.create_sheet(PENDING_SHEET_NAME)
    ws.views.sheetView[0].showGridLines = True
    headers = [
        ("SN", 10),
        ("分類", 14),
        ("零件/應用場景", 24),
        ("Check Point", 30),
        ("待確認類別", 22),
        ("現況與衝突/缺漏說明", 46),
        ("建議CE確認動作", 42),
    ]
    ws.row_dimensions[1].height = 28
    for ci, (t, w) in enumerate(headers, start=1):
        c = ws.cell(1, ci, t)
        c.font = HDR_FONT
        c.fill = PatternFill("solid", fgColor="85520F")
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(ci)].width = w

    for ri, item in enumerate(pending_rows, start=2):
        vals = [
            item["sn"],
            item["category_name"],
            item["part_scenario"],
            item["check_point"],
            item["pending_categories"],
            item["detail"],
            item["suggested_action"],
        ]
        fill = AMBER_FILL if ri % 2 == 0 else WHITE_FILL
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(ri, ci, v)
            c.font = SN_FONT if ci == 1 else BODY_FONT
            c.fill = fill
            c.border = THIN_BORDER
            c.alignment = Alignment(
                horizontal="center" if ci in (1, 2) else "left",
                vertical="top",
                wrap_text=True,
            )
        ws.row_dimensions[ri].height = _estimate_row_height(
            [(str(v), headers[i][1]) for i, v in enumerate(vals)],
            min_h=28.0,
            max_h=160.0,
        )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(pending_rows) + 1}"


def _build_images_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet(IMAGES_SHEET_NAME)
    ws.views.sheetView[0].showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 88

    ws.cell(2, 2, "CE Design Review Checklist — 參考圖示").font = TITLE_FONT
    ws.cell(3, 2, "兩張圖檔自原 .xlsm (1) 金屬完整保留，集中存放於本分頁以免干擾 Checklist_DB 排序與列高。").font = MUTED_FONT

    # Image 1-2
    ws.cell(5, 2, "1-2  Pogo Pin 結構與偏擺角度示意圖（0±3°，原位於 G3）").font = SUBTITLE_FONT
    img_1_2 = XLImage(str(IMG_1_2_PATH))
    img_1_2.width = 486
    img_1_2.height = 441
    ws.add_image(img_1_2, "B6")

    # Image 1-11
    ws.cell(31, 2, "1-11  鎳釋放測試方法對照表（EN 1811 / EN 12472 / PD CR 12471，原位於 H12）").font = SUBTITLE_FONT
    img_1_11 = XLImage(str(IMG_1_11_PATH))
    img_1_11.width = 715
    img_1_11.height = 242
    ws.add_image(img_1_11, "B32")


def _build_guide_sheet(wb: openpyxl.Workbook, record_count: int) -> None:
    ws = wb.create_sheet(GUIDE_SHEET_NAME)
    ws.views.sheetView[0].showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 78

    ws.cell(2, 2, "CE Design Review Checklist — SSOT 維護指南").font = TITLE_FONT
    ws.merge_cells("B2:C2")

    rows = [
        ("主檔設計原則", "本工作簿為「單一真相來源（SSOT）」，取消原 .xlsm 的「8 張分類分頁 + 檢索硬編碼公式」結構，徹底杜絕漏接與同步錯誤；亦已移除非必要 VBA 巨集。"),
        ("目前資料規模", f"Checklist_DB 共 {record_count} 筆條目（含原 Rev S 107 筆 + Rev T 擴充 P0 12 筆，含新增分類「輔材/膠黏劑」；全數已確認；暫無廠內既有測試門檻處已明確標註）。"),
        ("如何新增條目", "1. 切換至 Checklist_DB 分頁，捲動至表格最末列。\n2. 在緊接下一列填寫資料，Excel 表格（tbl_ChecklistDB）會自動延伸格式與篩選範圍。\n3. SN 建議維持「分類代碼-流水號」格式（例如 1-29、2-33、8-13）。"),
        ("如何同步至工具", "存檔並關閉 Excel 後，於 CE Design Review 工作台右上角點擊「重載資料庫」即可即時載入最新條目（工作台開啟時也會自動重新讀取）。"),
        ("欄位填寫說明", "• 分類 / 預設風險等級 / 資料確認狀態：具下拉選單驗證。\n• 建議責任RD：可填逗號分隔角色代碼（ME / EE / CMF / SQE / ID / PKG / CE），供 BOM 核對預設帶入。\n• 失效機制/案例說明：收納原隱藏註解，支援全文搜尋與報告匯出。"),
        ("原檔備份與對照", "原始 .xlsm（Rev S）、Rev S 正式版 .xlsx 與過渡版本（_S_Repaired.xlsx、_SSOT.xlsx）皆完整封存於 Checklist\\archive 資料夾未更動，可隨時追溯歷史。"),
    ]

    r = 4
    for k, v in rows:
        ck = ws.cell(r, 2, k)
        cv = ws.cell(r, 3, v)
        ck.font = Font(name=FONT_NAME, size=10, bold=True, color="1E4AAB")
        ck.fill = SUB_FILL
        ck.border = THIN_BORDER
        ck.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        cv.font = BODY_FONT
        cv.fill = WHITE_FILL
        cv.border = THIN_BORDER
        cv.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.row_dimensions[r].height = _estimate_row_height([(v, 76)], min_h=30.0, max_h=120.0)
        r += 1


def _build_history_sheet(wb: openpyxl.Workbook, history_rows: list[list[Any]]) -> None:
    ws = wb.create_sheet(HISTORY_SHEET_NAME)
    ws.views.sheetView[0].showGridLines = True
    headers = [("版別", 10), ("更新內容", 64), ("修訂者", 18), ("日期", 16)]
    ws.row_dimensions[1].height = 28
    for ci, (t, w) in enumerate(headers, start=1):
        c = ws.cell(1, ci, t)
        c.font = HDR_FONT
        c.fill = NAVY_FILL
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(ci)].width = w

    all_rows = [list(r) for r in history_rows]
    if all_rows and str(all_rows[-1][0] or "").strip() == "S":
        existing_note = str(all_rows[-1][1] or "").rstrip()
        all_rows[-1][1] = (
            existing_note
            + "\n5. SSOT 結構重整與 CE 確認定案（2026-12-23）：轉存正式 .xlsx（保留版別 S）、補齊漏接 18 筆並移除「待CE確認」分頁；"
            "原 103 則註解展開為欄位、2 張圖片集中於「參考圖示」分頁；部分不可考標準已註記依廠內規範／參考建議，原 .xlsm 與過渡檔封存於 Checklist\\archive\\。"
        )
    else:
        all_rows.append(
            [
                "S",
                "SSOT 結構重整與 CE 確認定案（2026-12-23）：正式版 .xlsx，全 107 筆已確認，移除待CE確認分頁。",
                "CE Toolbox",
                dt.datetime(2026, 12, 23),
            ]
        )

    all_rows.append(
        [
            "T",
            "1. 依耳機系統廠風險深度研究報告，核准導入 P0 擴充條目共 12 筆（107 → 119 筆），新增分類「(9) 輔材/膠黏劑」：\n"
            "   - (1) 金屬：1-29（SUS 鎳釋放量 EN 1811:2023）、1-30（SUS301-CSP 頭帶/滑軌疲勞）、1-31（不鏽鋼鈍化與 SCC / ASTM A967）、1-32（低碳鋼電鍍鎳耐蝕 ASTM B456 / ISO 1456）\n"
            "   - (2) 塑膠橡膠：2-33（PCR PC/ABS 劣化與 ESC）、2-34（親膚矽膠生物相容 ISO 10993-10 / -23）\n"
            "   - (3) 皮革編織品：3-8（PU 蛋白皮水解叢林測試 ISO 1419 Method C）\n"
            "   - (5) 線材接頭：5-10（EU 2022/2380 USB-C / USB PD）、5-11（帶電汗液電解枝晶微短路 ECM）\n"
            "   - (6) PCB.FPC：6-14（EU 2023/1542 2027 電池可拆換）、6-15（IEC 62133-2 / IEC 62368-1 電池膨脹與熱失控）\n"
            "   - (9) 輔材/膠黏劑：9-1（矽膠系膠黏劑矽氧烷 D4/D5/D6 逸氣毒化接點 / REACH SVHC）\n"
            "2. 廠內既有測試門檻目前暫無可參考數據，相關設計/檢驗準則已明確標註「依廠內／客戶規範制定」。\n"
            "3. 未納入項目說明：聲學/防水透音分類（ePTFE、MEMS Mic）與 P1/P2 候選條目暫留研究報告待後續評估。Rev S 正式版已封存於 Checklist\\archive\\。",
            "CE Toolbox",
            dt.datetime(2026, 12, 23),
        ]
    )

    for ri, row in enumerate(all_rows, start=2):
        fill = ZEBRA_FILL if ri % 2 == 1 else WHITE_FILL
        for ci, val in enumerate(row[:4], start=1):
            c = ws.cell(ri, ci, val)
            c.font = SN_FONT if ci == 1 else BODY_FONT
            c.fill = fill
            c.border = THIN_BORDER
            if ci == 4 and isinstance(val, (dt.datetime, dt.date)):
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center", vertical="top")
            else:
                c.alignment = Alignment(
                    horizontal="center" if ci in (1, 3) else "left",
                    vertical="top",
                    wrap_text=True,
                )
        ws.row_dimensions[ri].height = _estimate_row_height(
            [(str(row[1] or ""), 64)], min_h=24.0, max_h=140.0
        )

    ws.freeze_panes = "A2"


REV_T_STATUS = "已確認（Rev T P0 擴充導入；暫無廠內既有測試門檻）"

REV_T_P0_RECORDS: list[dict[str, Any]] = [
    {
        "sn": "1-29",
        "category_id": 1,
        "category_name": "金屬",
        "sheet_name": "Checklist_DB",
        "no": 29,
        "part_scenario": "頭帶鋼帶 / 滑軌 / 外觀金屬件",
        "material_detail": "SUS301 / SUS304 / SUS316",
        "process_finish": "鈍化 / 噴砂 / 髮絲紋 / 電鍍鎳",
        "check_point": "鎳釋放量（親膚長期接觸合規）",
        "failure_risk": "皮膚過敏接觸性皮膚炎；歐盟 REACH Annex XVII Entry 27 禁售風險",
        "suggested_tests": "1. EN 1811:2023 鎳釋放量萃取測試\n2. 帶電鍍或塗層件須加做 EN 12472:2020 模擬磨耗腐蝕前處理後雙重測試",
        "industrial_standards": "REACH Annex XVII Entry 27；EN 1811:2023；EN 12472:2020",
        "design_criteria": "親膚長期接觸金屬件鎳釋放量 ≤ 0.5 μg/cm²/week（EN 1811:2023 規定單一樣品須個別合格，不得以平均值抵銷）；其他廠內加嚴條件依客戶規範制定。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\nREACH Entry 27 管制的是「鎳釋放速率」而非總含鎳量。不鏽鋼（如 SUS304/316）若表面鈍化不良，或低碳鋼/銅材電鍍鎳上方保護層磨損露底，均可能在汗液萃取下超標。EN 1811:2023 已取消舊版平均判定容許並明確要求複雜組件遮蔽拆解。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["CE", "SQE", "ME"],
        "action": "",
    },
    {
        "sn": "1-30",
        "category_id": 1,
        "category_name": "金屬",
        "sheet_name": "Checklist_DB",
        "no": 30,
        "part_scenario": "頭帶外鋼帶 / 滑軌夾片 (HEADBAND Outer, SLIDER CLIP)",
        "material_detail": "SUS301-CSP (FH / EH)",
        "process_finish": "冷軋彈簧鋼 / 衝壓 / 折彎",
        "check_point": "頭帶夾持力疲勞與應力消除",
        "failure_risk": "多次開合後夾持力永久衰減（頭戴鬆垮）、應力集中處疲勞斷裂",
        "suggested_tests": "1. 高週次張開疲勞循環測試（量測夾持力衰減率）\n2. 衝壓折彎處去應力熱處理參數稽核",
        "industrial_standards": "N/A（依廠內／客戶疲勞壽命規範制定；材料可參考 SUS301-CSP FH/EH 等級）",
        "design_criteria": "依廠內／客戶規範制定（暫無既有門檻）；設計須避免尖銳內角應力集中，並確認衝壓後是否需執行去應力回火。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\nSUS301 具高加工硬化率，冷軋至 FH/EH 狀態可提供優異彈性極限與耐疲勞壽命，適合頭帶與夾片；但衝壓/折彎殘留應力與銳角會大幅降低疲勞極限，造成頭帶夾持力提早衰減或斷裂。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["ME", "SQE"],
        "action": "",
    },
    {
        "sn": "1-31",
        "category_id": 1,
        "category_name": "金屬",
        "sheet_name": "Checklist_DB",
        "no": 31,
        "part_scenario": "頭帶 / 外觀不鏽鋼件",
        "material_detail": "SUS301 / SUS304",
        "process_finish": "噴砂 / 髮絲紋 / 震動研磨 / 鈍化",
        "check_point": "不鏽鋼表面鈍化與氯離子應力腐蝕開裂 (SCC)",
        "failure_risk": "汗液氯離子與長期張應力作用下產生微裂紋、表面游離鐵生鏽點蝕",
        "suggested_tests": "1. 化學鈍化處理確認（游離鐵檢測）\n2. 中性鹽霧測試 / 人工汗液耐蝕測試（含受應力狀態樣品）",
        "industrial_standards": "ASTM A967 / A967M（化學鈍化）；ASTM B117 / ISO 9227（鹽霧參考）",
        "design_criteria": "依廠內／客戶規範制定（暫無既有鹽霧/人工汗液時數門檻）；須確認震動研磨/噴砂/加工後是否執行完整鈍化清洗。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n沃斯田鐵系不鏽鋼（SUS301/304）在衝壓、研磨或接觸含鐵治具後表面易殘留游離鐵，成為鏽蝕起點；且在人體汗液氯離子與張應力並存下具應力腐蝕開裂（SCC）風險。依 ASTM A967 執行化學鈍化可強化 Cr2O3 保護膜。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["SQE", "ME", "CMF"],
        "action": "",
    },
    {
        "sn": "1-32",
        "category_id": 1,
        "category_name": "金屬",
        "sheet_name": "Checklist_DB",
        "no": 32,
        "part_scenario": "頭帶連接夾 / 內部結構件 (ARMCLIP)",
        "material_detail": "低碳鋼",
        "process_finish": "電鍍鎳（或銅+鎳+鉻）",
        "check_point": "鍍鎳層耐蝕等級、膜厚與針孔防護",
        "failure_risk": "基材低碳鋼於汗液/高濕環境下紅鏽穿透、起泡剝落導致結構卡滯",
        "suggested_tests": "1. 鍍層膜厚量測（XRF 或金相切片）\n2. 中性鹽霧 (NSS) / CASS 加速腐蝕測試\n3. 百格附著力測試",
        "industrial_standards": "ASTM B456（SC1~SC5 等級）；ISO 1456",
        "design_criteria": "依廠內／客戶規範制定（暫無既有膜厚與鹽霧時數門檻）；應明確指定使用環境等級（SC 等級）與底層阻隔結構。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n低碳鋼本身無耐蝕性，完全仰賴電鍍鎳層阻隔；若鍍層存在針孔、低電流區膜厚不足或邊角覆蓋不良，汗液滲入後將觸發電偶腐蝕並從基材底層向外頂起紅鏽與起泡剝落。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["SQE", "ME"],
        "action": "",
    },
    {
        "sn": "2-33",
        "category_id": 2,
        "category_name": "塑膠橡膠",
        "sheet_name": "Checklist_DB",
        "no": 33,
        "part_scenario": "頭帶 / 殼體 / 結構件",
        "material_detail": "PCR PC/ABS 回收料",
        "process_finish": "射出成型（含噴漆或素面）",
        "check_point": "分子鏈劣化、批次變異與耐環境應力開裂 (ESC)",
        "failure_risk": "斷裂伸長率與缺口衝擊下降（掉落/卡扣脆斷）、UV 黃變粉化、濕熱水解與護膚品接觸開裂",
        "suggested_tests": "1. 批次 MFI / 衝擊強度抽檢\n2. 跌落 / 扭轉強度測試\n3. UV 老化與雙 85 (85°C/85% RH) 測試\n4. 防曬乳/皮脂耐環境應力開裂 (ESC) 測試",
        "industrial_standards": "N/A（依廠內／客戶 PCR 導入規範制定；搭配供應商回收認證與批次報告）",
        "design_criteria": "依廠內／客戶規範制定（暫無既有門檻）；高應力卡扣與螺柱避免尖角，並確認是否添加耐水解劑與 UV 穩定劑。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n消費後回收（PCR）PC/ABS 經多次熱加工與前生命週期老化，ABS 橡膠相易氧化交聯、PC 分子量微降，導致缺口衝擊強度與耐水解性不如新料，且批次間 MFI 波動較大；若未強化 R 角或穩定劑，易於跌落或接觸護膚品時脆裂。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["ME", "SQE", "CMF"],
        "action": "",
    },
    {
        "sn": "2-34",
        "category_id": 2,
        "category_name": "塑膠橡膠",
        "sheet_name": "Checklist_DB",
        "no": 34,
        "part_scenario": "耳塞 / 耳墊 / 親膚矽膠與外殼",
        "material_detail": "LSR / Solid Silicone",
        "process_finish": "模壓 / 液態射出",
        "check_point": "親膚生物相容性（皮膚刺激與致敏原管控）",
        "failure_risk": "低分子矽氧烷殘留或過氧化物催化劑引發耳道紅腫、發炎或遲發型過敏性皮膚炎",
        "suggested_tests": "1. ISO 10993-12 極性/非極性溶劑萃取\n2. ISO 10993-5 細胞毒性\n3. ISO 10993-23 皮膚刺激性（RhE 體外模型）\n4. ISO 10993-10 皮膚致敏性評估",
        "industrial_standards": "ISO 10993-10；ISO 10993-23；ISO 10993-12；ISO 10993-5",
        "design_criteria": "依廠內／客戶生物相容性規範制定（暫無既有門檻）；入耳親膚矽膠優先評估鉑金硫化體系並執行二次硫化烘烤以降低殘留。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n新版 ISO 10993 已將皮膚刺激獨立為 ISO 10993-23（優先採用 RhE 體外重組表皮模型），ISO 10993-10 專責遲發型皮膚致敏評估。入耳式耳塞封閉濕熱環境會放大汗液萃取雜質/未反應低分子物對耳道的刺激與過敏風險。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["CE", "SQE", "ME"],
        "action": "",
    },
    {
        "sn": "3-8",
        "category_id": 3,
        "category_name": "皮革編織品",
        "sheet_name": "Checklist_DB",
        "no": 8,
        "part_scenario": "耳墊 / 頭墊蛋白皮",
        "material_detail": "聚酯型 / 聚醚型 PU 合成皮",
        "process_finish": "濕式塗層 / 貼合",
        "check_point": "水解加速老化等級（叢林測試）",
        "failure_risk": "濕熱環境數年內酯鍵斷裂，表皮發黏、剝落掉屑（聚酯型 PU 風險遠高於聚醚型）",
        "suggested_tests": "1. ISO 1419 Method C 叢林測試（70°C / 95% RH）\n2. 老化前後開裂、發黏、剝離強度與掉粉檢視",
        "industrial_standards": "ISO 1419 Method C（Tropical / Jungle Test）",
        "design_criteria": "依廠內／客戶耐水解週數規範制定（暫無既有週數門檻）；選材時須確認 PU 樹脂為聚酯型或聚醚型（高耐久產品優先評估聚醚型）。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n蛋白皮/PU 合成皮的剝落掉屑主因為水氣與汗液滲入微孔，攻擊聚氨酯分子鏈中的酯鍵引發水解斷鏈。ISO 1419 Method C 以 70°C/95% RH 加速評估塗層布抗水解等級。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["CMF", "SQE", "ME"],
        "action": "",
    },
    {
        "sn": "5-10",
        "category_id": 5,
        "category_name": "線材接頭",
        "sheet_name": "Checklist_DB",
        "no": 10,
        "part_scenario": "有線充電耳機 / 充電盒 (USB-C)",
        "material_detail": "USB-C 母座 / 充電協議 IC",
        "process_finish": "介面與協議設計",
        "check_point": "歐盟通用充電器強制規範 (USB-C / PD)",
        "failure_risk": "未採用 USB-C 或快充（>5V/3A/15W）未支援 USB PD 協議，導致無法於歐盟市場銷售",
        "suggested_tests": "1. USB-C 介面機械/電氣規格核對（EN IEC 62680-1-3）\n2. USB PD 協議驗證（如支援 >15W）\n3. 未附充電器包裝選項確認",
        "industrial_standards": "Directive (EU) 2022/2380（修訂 RED 2014/53/EU）；EN IEC 62680-1-3",
        "design_criteria": "輸歐有線充電耳機／充電盒必須配置 USB-C 母座；支援 >5V/3A/15W 快充時須相容 USB PD 協議並提供不附充電頭 SKU。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n歐盟通用充電器指令 (EU) 2022/2380 已將耳機、頭戴式耳機與真無線耳機納入強制範圍，涵蓋硬體母座規格（EN IEC 62680-1-3）、快充協議（USB PD）與包裝解綁要求。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["EE", "CE"],
        "action": "",
    },
    {
        "sn": "5-11",
        "category_id": 5,
        "category_name": "線材接頭",
        "sheet_name": "Checklist_DB",
        "no": 11,
        "part_scenario": "TWS 充電盒 Pogo Pin / USB-C 充電口",
        "material_detail": "鍍金/鍍鎳銅材",
        "process_finish": "電鍍 + 電源控制",
        "check_point": "帶電汗液電解腐蝕與枝晶生長微短路 (ECM)",
        "failure_risk": "汗液鹽水於直流偏壓下觸發陽極溶解與金屬枝晶微短路，造成異常發熱、針腳燒黑、誤偵測入盒與寄生耗電",
        "suggested_tests": "1. 人工汗液通電電解/ECM 測試\n2. 負載開關與握手前斷電（0V）邏輯確認\n3. 異常短路保護（OCP/SCP）與溫升驗證",
        "industrial_standards": "IEC 62368-1（異常短路防護評估）；人工汗液電解條件依廠內／客戶規範制定",
        "design_criteria": "依廠內／客戶規範制定（暫無既有測試時數門檻）；建議導入未完成入盒握手前 Pin 維持 0V 設計、防漏密封或耐蝕強化鍍層（如 Pd-Ni/加厚鍍金）。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n運動後耳機帶汗直接放入充電盒時，含鹽汗水會橋接相鄰充電腳位；若 Pogo Pin 常駐 5V 偏壓，會引發陽極溶解並生長導電枝晶造成微短路與局部過熱，進一步干擾 CC/CV 充電波形。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["EE", "ME", "SQE"],
        "action": "",
    },
    {
        "sn": "6-14",
        "category_id": 6,
        "category_name": "PCB.FPC",
        "sheet_name": "Checklist_DB",
        "no": 14,
        "part_scenario": "TWS / 頭戴式內建鋰電池",
        "material_detail": "扣式 / 軟包鋰電池",
        "process_finish": "結構組裝 / 點膠 / 焊接",
        "check_point": "電池可拆卸與可替換設計合規（2027 懸崖）",
        "failure_risk": "採超音波熔接／永久點膠封死無法更換，或以韌體鎖死第三方電池，2027/02/18 起面臨歐盟無法上市風險",
        "suggested_tests": "1. 電池拆解更換可行性評估（免加熱/特殊溶劑/破壞外殼）\n2. 第三方相容電池無韌體鎖定驗證\n3. 5 年備品供應計畫審查",
        "industrial_standards": "Regulation (EU) 2023/1542 Article 11（2027-02-18 生效）",
        "design_criteria": "依產品類型與歐盟最新指引評估適用「終端使用者」或「獨立專業人員」可拆換設計；禁止使用軟體/韌體鎖定相容電池；最後一批上市後須維持至少 5 年備品供應。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n歐盟電池法 (EU) 2023/1542 第 11 條將於 2027/02/18 起適用所有投放歐盟市場的產品，徹底改變傳統封死式/不可維修耳機結構設計，並影響防水密封與膠黏方案選型。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["ME", "EE", "CE"],
        "action": "",
    },
    {
        "sn": "6-15",
        "category_id": 6,
        "category_name": "PCB.FPC",
        "sheet_name": "Checklist_DB",
        "no": 15,
        "part_scenario": "充電盒 / 耳機鋰電池系統",
        "material_detail": "鋰離子 / 聚合物電池",
        "process_finish": "保護板 / 充電 IC",
        "check_point": "異常充電/微短路引發電池膨脹與熱失控防護",
        "failure_risk": "接觸阻抗異常、過充或過溫導致電解液分解產氣膨脹，擠壓破袋引發內部短路甚至起火",
        "suggested_tests": "1. 電池單體安全測試（IEC 62133-2）\n2. JEITA 溫度保護與 OCP/SCP 異常關斷驗證\n3. 高溫儲存膨脹率與單一故障熱評估",
        "industrial_standards": "IEC 62133-2；IEC 62368-1（ES1/ES2 與防火防護）",
        "design_criteria": "須通過 IEC 62133-2 與整機 IEC 62368-1 單一故障安全要求；膨脹空間預留與充電保護門檻依廠內／客戶規範制定（暫無既有數值門檻）。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n外部 Pogo Pin/USB-C 微短路或異常接觸阻抗會干擾 CC/CV 充電並造成反覆熱衝擊，加速負極 SEI 膜受損與電解液分解產氣（CO2/CO/CH4），引發電池鼓包與安全風險。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["EE", "CE", "SQE"],
        "action": "",
    },
    {
        "sn": "9-1",
        "category_id": 9,
        "category_name": "輔材/膠黏劑",
        "sheet_name": "Checklist_DB",
        "no": 1,
        "part_scenario": "密閉腔體內密封膠 / 矽膠墊片 / 矽膠膠帶",
        "material_detail": "矽膠系材料 (Silicone / PSA)",
        "process_finish": "塗膠 / 模切貼合",
        "check_point": "揮發性矽氧烷 (D4/D5/D6) 逸氣毒化開關/接點",
        "failure_risk": "低分子量環狀矽氧烷揮發吸附於開關/繼電器/微動接點，電弧高溫下轉化為絕緣 SiO2 層，導致接觸電阻飆升與間歇斷路；另具 REACH SVHC 通報義務",
        "suggested_tests": "1. 低揮發加成型矽膠選型與二次烘烤確認\n2. 密閉腔體內矽膠用量與非矽膠替代評估\n3. D4/D5/D6 物質聲明與 SVHC 含量盤點",
        "industrial_standards": "REACH SVHC Candidate List（D4/D5/D6，0.1% w/w 通報與 SCIP 義務）",
        "design_criteria": "依廠內／客戶規範制定（暫無既有逸氣濃度門檻）；開關/接點附近密閉腔體應優先避用一般矽膠膠材或確認低揮發規格。",
        "reference_models": "",
        "lesson_learn": "【產業標準與文獻風險補充｜Rev T】\n未反應之環狀低分子矽氧烷（D4/D5/D6）在密閉溫升環境會持續揮發並沉積於電氣接點表面，經切換電弧裂解形成不導電二氧化矽（SiO2）玻化層，引發難以重現的接觸不良與訊號雜訊。同時 D4/D5/D6 均列入 REACH SVHC（現行共 253 項）管制清單。",
        "review_status": REV_T_STATUS,
        "is_pending_ce": False,
        "pending_reasons": [],
        "images": [],
        "default_checked": False,
        "default_severity": "High",
        "default_owners": ["EE", "ME", "CE", "SQE"],
        "action": "",
    },
]


def build_ssot(xlsm_path: Path = ARCHIVE_ORIGINAL_XLSM, out_xlsx: Path = SSOT_XLSX, out_json: Path = CHECKLIST_JSON) -> dict[str, Any]:
    if not xlsm_path.is_file():
        raise FileNotFoundError(f"Original .xlsm not found: {xlsm_path}")

    extract_embedded_images(xlsm_path)
    records, pending_rows, history_rows = _read_source_records(xlsm_path)
    records.extend(REV_T_P0_RECORDS)
    records.sort(key=lambda r: (int(r["category_id"]), int(r["no"])))

    wb = openpyxl.Workbook()
    _build_db_sheet(wb, records)
    _build_images_sheet(wb)
    _build_guide_sheet(wb, len(records))
    _build_history_sheet(wb, history_rows)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_xlsx)

    payload = {
        "schema_version": "2.3",
        "workbook_format": "ssot_xlsx",
        "workbook_version": "T",
        "source_workbook": out_xlsx.name,
        "total_count": len(records),
        "pending_ce_count": len(pending_rows),
        "items": records,
    }
    _atomic_write_json(out_json, payload)

    return {
        "xlsx_path": str(out_xlsx),
        "json_path": str(out_json),
        "total_records": len(records),
        "pending_ce_count": len(pending_rows),
        "sheets": wb.sheetnames,
    }


def main() -> int:
    summary = build_ssot()
    print(f"SSOT built: {summary['xlsx_path']}")
    print(f"Records: {summary['total_records']} | Pending CE: {summary['pending_ce_count']}")
    print(f"Sheets: {summary['sheets']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
