"""從 Test Plan 挑選外觀件，產生 SQE 清單的資料。"""

import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from ce_bom import _reference, _usable_pn, read_part_sheets
from ce_config import BASE_PATH


TEMPLATE_NAME = "NPI Project_關鍵零件清單 良率資料_ HDTXXX.xlsx"
_PROJECT_CODE = re.compile(r"(?<![A-Za-z0-9])[A-Za-z]{2,}[0-9]{2,}(?![0-9])")
_VARIANT = re.compile(r"^[ \t]*(?:產品色版|色版)[ \t]*[:：][ \t]*(.+)", re.MULTILINE)
_SUPPORT_TAB = re.compile(r"^(?:group(?:[_ -]|\d|$)|componentpattern$|bom\s*待確認$)", re.I)
_UNSPECIFIED = {"", "-", "/", "n/a", "na", "none", "tbd", "待定", "無", "无"}
_COSMETIC = {"y", "yes", "是"}


_PROCESS_KEY = re.compile(r"^(?:process\s*製程|process|製程)$", re.I)
_FINISH_KEY = re.compile(r"^(\s*[^:：\n]+?\s*[:：]\s*)(.*)$")


def _key(value):
    return " ".join(value.casefold().split())


def _split_finish_and_process(text):
    """從表面處理欄位拆出有效表面處理文字與 Process 製程。"""
    if not text or _key(text) in _UNSPECIFIED:
        return "", ""
    sections = []
    for raw_line in str(text).splitlines():
        line = raw_line.strip()
        if not line:
            continue
        match = _FINISH_KEY.match(line)
        if match:
            prefix, value = match.group(1), match.group(2).strip()
            key_name = prefix.rstrip(":： ").strip()
            sections.append([bool(_PROCESS_KEY.match(key_name)), prefix, [value] if value else []])
        elif sections:
            sections[-1][2].append(line)
        else:
            sections.append([False, "", [line]])
    finish_parts, process_parts = [], []
    for is_process, prefix, values in sections:
        kept = [v for v in values if _key(v) not in _UNSPECIFIED]
        if not kept:
            continue
        joined = "\n".join(kept)
        if is_process:
            process_parts.append(joined)
        else:
            finish_parts.append(f"{prefix}{joined}" if prefix else joined)
    return "\n".join(finish_parts), "\n".join(process_parts)


def resolve_template(explicit=None, *, base=BASE_PATH, source=None):
    if explicit:
        path = Path(explicit)
        return str(path) if path.is_file() else None
    source_dir = Path(source).parent if source else None
    candidates = [Path(base) / "templates" / TEMPLATE_NAME]
    if source_dir:
        candidates.append(source_dir / TEMPLATE_NAME)
    candidates.append(Path(base) / TEMPLATE_NAME)
    for path in candidates:
        if path.is_file():
            return str(path)
    return None


def output_path(source, project, *, today=None):
    project = project.strip().upper()
    if not project or re.search(r'[<>:"/\\|?*\x00-\x1f]', project) or project.rstrip(". ") != project:
        raise ValueError("請填寫有效的專案代碼。")
    stamp = (today or datetime.now()).strftime("%Y%m%d")
    stem = Path(source).absolute().with_name(f"{project} 關鍵零件清單 {stamp}")
    candidate = Path(str(stem) + ".xlsx")
    number = 2
    while candidate.exists():
        candidate = Path(f"{stem} ({number}).xlsx")
        number += 1
    return candidate


def _sheet_variant(sheet_name, title_codes):
    label = _key(sheet_name)
    if re.search(r"test[ _-]*plan|測試計畫|測試計劃", label) or any(label == _key(code) for code in title_codes):
        return ""
    return sheet_name


@dataclass(frozen=True)
class CriticalPart:
    sheet: str
    row: int
    variant: str
    number: str
    name: str
    color: str
    supplier: str
    finish: str
    process: str
    has_picture_column: bool
    pending_number: bool
    pending_supplier: bool

    @property
    def id(self):
        return f"{self.sheet}:{self.row}"

    def preview(self):
        return {
            "id": self.id, "sheet": self.sheet, "row": self.row, "variant": self.variant,
            "number": self.number, "name": self.name, "supplier": self.supplier,
            "pending_number": self.pending_number, "pending_supplier": self.pending_supplier,
        }


@dataclass
class CriticalParts:
    signature: str
    project: str
    parts: list
    duplicates: int

    def select(self, selected):
        if selected is None:
            return self.parts
        if not isinstance(selected, list) or not all(isinstance(item, str) for item in selected):
            raise ValueError("料件選擇無效，請重新分析 Test Plan。")
        identifiers = set(selected)
        parts = [item for item in self.parts if item.id in identifiers]
        if identifiers != {item.id for item in parts}:
            raise ValueError("料件清單已變動，請重新分析 Test Plan。")
        return parts

    def preview(self):
        return {"signature": self.signature, "project": self.project, "duplicates": self.duplicates,
                "parts": [item.preview() for item in self.parts]}


def analyze_critical(source, check=lambda: None):
    signature, sheets = read_part_sheets(source)
    project_codes = set()
    groups = {}
    seen = set()
    duplicates = 0
    for sheet in sheets:
        if sheet.state != "visible" or _SUPPORT_TAB.search(sheet.name) or not {"DESC", "COSMETIC"} <= sheet.fields.keys():
            continue
        pn_columns = sheet.final or sheet.part or sheet.temporary
        if len(pn_columns) != 1:
            raise ValueError(f"「{sheet.name}」無法確認唯一的美律料號欄。")
        header_area = (text for row, cells in sheet.rows.items() if row < sheet.header
                       for text in cells.values() if re.search(r"test\s*plan|測試計畫|測試計劃", text, re.I))
        sheet_codes = {match.group().upper() for text in header_area for match in _PROJECT_CODE.finditer(text)}
        project_codes.update(sheet_codes)
        natural_variant = _sheet_variant(sheet.name, sheet_codes)
        other_col = next((col for col, label in sheet.rows[sheet.header].items()
                          if _key(label).split(" ", 1)[0] in ("other", "其他")), None)
        fields = sheet.fields
        for row, values in sheet.rows.items():
            check()
            if row <= sheet.header or row in sheet.hidden_rows or _key(values.get(fields["COSMETIC"], "")) not in _COSMETIC:
                continue
            name = values.get(fields["DESC"], "")
            pn = values.get(pn_columns[0], "")
            if not name and not pn:
                continue
            variant_match = _VARIANT.search(values.get(other_col, ""))
            variant = variant_match.group(1).strip() if variant_match else natural_variant
            supplier = values.get(fields.get("SUPPLIER"), "")
            color = values.get(fields.get("COLOR"), "")
            finish, process = _split_finish_and_process(values.get(fields.get("FINISH"), ""))
            valid_pn = _usable_pn(pn) and not _reference(pn)
            specifications = [name, color, *(values.get(fields.get(key), "") for key in ("DRAWING", "MAT", "FINISH"))]
            identity = tuple(map(_key, (pn, variant, supplier, *specifications)))
            if valid_pn and identity in seen:
                duplicates += 1
                continue
            if valid_pn:
                seen.add(identity)
            part = CriticalPart(sheet.name, row, variant, pn, name, color, supplier, finish, process,
                                "PIC" in fields, not valid_pn, _key(supplier) in _UNSPECIFIED)
            groups.setdefault(_key(variant), []).append(part)
    if len(project_codes) == 1:
        project = next(iter(project_codes))
    else:
        match = re.match(r"^([A-Za-z0-9]+)", Path(source).name)
        project = match.group(1).upper() if match else ""
    return CriticalParts(signature, project,
                         [part for group in groups.values() for part in group], duplicates)
