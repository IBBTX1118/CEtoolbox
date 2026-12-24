# 全域名稱、路徑與欄位關鍵字。

import os
import sys
import re

APP_NAME = "Partvera"
with open(os.path.join(os.path.dirname(__file__), "VERSION"), encoding="utf-8-sig") as _version_file:
    APP_VERSION = _version_file.read().strip()
# 與前版共用鎖，避免兩個版本同時處理工作簿。
MUTEX_NAME = "Global\\CEToolBox_v3_19_1_Mutex_Unique_String"

# 定義全域基礎路徑
if getattr(sys, "frozen", False):
    BASE_PATH = os.path.dirname(sys.executable)
else:
    BASE_PATH = os.path.dirname(os.path.abspath(__file__))

USER_DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), APP_NAME)
LOG_DIRECTORY = os.path.join(USER_DATA_DIR, "Logs")
MAIL_DATA_PATH = os.path.join(USER_DATA_DIR, "mail_templates.json")
SETTINGS_DATA_PATH = os.path.join(USER_DATA_DIR, "settings.json")

# 排除的工作表關鍵字清單
EXCLUDE_SHEET_KEYWORDS = [
    "原則",
    "變更",
    "CHANGE",
    "LIST",
    "履歷",
    "HISTORY",
    "COVER",
    "INDEX",
]

# BOM 表頭辨識關鍵字矩陣
BOM_HEADER_KEYWORDS = {
    "PN": ["PART NUMBER", "PN", "PLM", "料號"],
    "DESC": ["DESCRIPTION", "PART NAME", "描述", "名稱"],
    "DRAWING": ["DRAWING NO", "圖號", "DRAW"],
    "MAT": ["MATERIAL SPEC", "材質", "MATERIAL"],
    "FINISH": ["FINISH", "SURFACE TREATMENT", "表面處理", "SURFACE"],
    "COLOR": ["COLOR", "顏色"],
    "COSMETIC": ["COSMETIC PART", "外觀件", "COSMETIC"],
    "PIC": ["PICTURE", "圖片", "PHOTO"],
    "SUPPLIER": ["VENDOR", "SUPPLIER", "供應商"],
}

# 視為「不測試」的儲存格文字
NO_TEST_KEYWORDS = {"X", "-", "N/A", "NA", "無", "NONE", "N", "NO"}


def clean_str(s) -> str:
    """清理字串：小寫並移除所有空格、括號、底線與斜線"""
    if s is None:
        return ""
    s = str(s).strip().lower()
    return re.sub(r'[\s\(\)（）_\\/\-\[\]]', '', s)


def extract_chinese(s) -> str:
    """僅保留中文字元"""
    if s is None:
        return ""
    return re.sub(r'[^\u4e00-\u9fff]', '', str(s)).strip()


def extract_english_keywords(s) -> list:
    """擷取字串中顯著的英文關鍵字（包含括弧內的英文代碼如 RCA, UV 等）"""
    if s is None:
        return []
    s = str(s)
    keywords = []
    # 擷取括弧內的英文
    bracket_matches = re.findall(r'[\(\uff08]([A-Za-z][^\)\uff09]{1,})[\)\uff09]', s)
    for m in bracket_matches:
        kw = m.strip().lower()
        if len(kw) > 1:
            keywords.append(kw)
    # 擷取整段純英文字
    en_only = re.sub(r'[^a-zA-Z0-9 ]', ' ', s)
    en_only = ' '.join(en_only.split()).lower()
    if len(en_only) > 1:
        keywords.append(en_only)
    return keywords
