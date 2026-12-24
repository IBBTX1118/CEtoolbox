"""唯讀辨識 BOM 的料號、來源分頁與色版對應。"""

import os
import re
import unicodedata
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
from zipfile import ZipFile

from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

from ce_config import EXCLUDE_SHEET_KEYWORDS
from ce_excel import _WORKBOOK_XML, _XML_NS, _related_path, _relationships

try:
    from lxml import etree as _fast_xml
except ImportError:
    _fast_xml = None


REVIEW_SHEET = "BOM 待確認"
PLAN_FIELDS = {"DESC": "C", "PN": "D", "DRAWING": "E", "MAT": "F", "FINISH": "G",
               "COLOR": "H", "COSMETIC": "I", "SUPPLIER": "L"}
_XML = "{" + _XML_NS["s"] + "}"
_ROW, _COLUMN, _MERGE, _CELL, _VALUE, _INLINE = (_XML + tag for tag in ("row", "col", "mergeCell", "c", "v", "is"))
_PN_LABEL = re.compile(r"(?<![a-z])(?:part\s*(?:number|no\.?)(?![a-z])|p\.?\s*n\.?(?![a-z])|plm(?![a-z]))|料号|料號")
_MISSING = {"", "-", "/", "—", "n/a", "na", "none", "tbd", "tbc", "無", "无", "待定", "#n/a"}
_LEVEL_SHEET = re.compile(r"階層|层级|階級|阶层|階層表")
_FIELD_LABELS = {
    "DESC": ("description", "part name", "描述", "名稱", "名称", "品名"),
    "DRAWING": ("drawing no", "drawing number", "圖號", "图号"),
    "MAT": ("material spec", "material", "材質", "材质", "材料規格", "網布材質"),
    "FINISH": ("finish", "surface treatment", "表面處理", "表面处理"),
    "COLOR": ("color", "colour", "顏色", "颜色", "網布顏色"),
    "COSMETIC": ("cosmetic part", "外觀件", "外观件", "cosmetic"),
    "PIC": ("picture", "photo", "part diagram", "圖片", "图片", "料件圖示", "零件圖示"),
    "SUPPLIER": ("vendor", "supplier", "供應商", "供应商"),
}


def _label(text):
    return " ".join(unicodedata.normalize("NFKC", text or "").casefold().split())


def _color_key(text):
    name = _label(text)
    return "smoke white" if name == "white smoke" else name


def _present(text):
    return _label(text) not in _MISSING


def _usable_pn(text):
    return _present(text) and bool(re.search(r"[0-9]", text)) and not _reference(text)


def _reference(text):
    return bool(re.match(r"\s*(?:same\s+as\b|refer\s+to\b|參考|参考|請.+提供|请.+提供|同上)", text, re.I))


def _pn_role(text):
    label = _label(text)
    match = _PN_LABEL.search(label)
    if not match:
        return "", ""
    if any(word in label for word in ("customer", "客戶", "客户", "替代", "alternative", "參考", "参考", "價格", "价格", "rfq")):
        return "", ""
    if any(word in label for word in ("final", "正式", "merry", "美律")):
        return "final", ""
    if any(word in label for word in ("暫編", "暂编", "temporary", "provisional")):
        return "temporary", ""
    # NFKC 與空白整理用於比對，顯示仍採來源表頭的拼法與大小寫。
    normalized = " ".join(unicodedata.normalize("NFKC", text).split())
    prefix = normalized[:match.start()].strip(" :-_()")
    if prefix and not any(word in prefix.casefold() for word in ("internal", "supplier", "vendor", "零件", "部品", "機構", "机构")):
        return "variant", prefix
    return "part", ""


def _fields(values):
    result = {}
    for field, labels in _FIELD_LABELS.items():
        best = 0
        for col, text in values.items():
            label = _label(text)
            score = next((2 if label == word else 1 for word in labels if label == word or label.startswith(word + " ") or label.startswith(word + "/") or label == word + "."), 0)
            if score > best:
                result[field], best = col, score
    return result


def _strike(properties):
    item = properties.find(_XML + "strike") if properties is not None else None
    return item is not None and item.get("val", "1") not in ("0", "false", "off")


def _string(element):
    if element is None:
        return "", ""
    direct = element.findtext(_XML + "t", "")
    runs = [(run.findtext(_XML + "t", ""), _strike(run.find(_XML + "rPr"))) for run in element.findall(_XML + "r")]
    return (direct + "".join(text for text, _ in runs), direct + "".join(text for text, strike in runs if not strike))


def _styles(archive, path):
    if not path:
        return set()
    tree = ET.fromstring(archive.read(path))
    fonts_el = tree.find(_XML + "fonts")
    fonts = {i for i, font in enumerate(fonts_el if fonts_el is not None else ()) if _strike(font)}
    xfs_el = tree.find(_XML + "cellXfs")
    return {i for i, xf in enumerate(xfs_el if xfs_el is not None else ()) if int(xf.get("fontId", 0)) in fonts}


def _record_value(cell, element, strings, strikes, values, raw):
    text = element.text
    if element.tag == _INLINE:
        original, clean = _string(element)
    elif not text:
        return
    elif cell.get("t") == "s":
        original, clean = strings[int(text)]
    else:
        original = clean = text
    col = column_index_from_string(cell.get("r").rstrip("0123456789"))
    if int(cell.get("s", 0)) in strikes:
        clean = ""
    values[col] = clean.strip()
    if original.strip() != values[col]:
        raw[col] = original.strip()


@dataclass
class SourceSheet:
    name: str
    state: str
    rows: dict
    raw: dict
    hidden_rows: set
    hidden_cols: set
    merges: list
    header: int
    fields: dict
    variants: dict
    final: list
    temporary: list
    part: list
    role: str

    @property
    def manual_columns(self):
        return sorted({col for group in (self.final, self.temporary, self.part, *self.variants.values())
                       if len(group) > 1 for col in group})


def _read_sheet(stream, name, state, strings, strikes):
    rows, raw = {}, {}
    hidden_rows, hidden_cols = set(), set()
    merges = []
    values, changed = {}, {}
    events = (_fast_xml.iterparse(stream, events=("end",), tag=(_ROW, _COLUMN, _MERGE, _VALUE, _INLINE),
                                  resolve_entities=False)
              if _fast_xml is not None else ET.iterparse(stream, events=("end",)))
    for _, node in events:
        if _fast_xml is not None and node.tag in (_VALUE, _INLINE):
            cell = node.getparent()
            if cell.tag == _CELL:
                _record_value(cell, node, strings, strikes, values, changed)
        elif node.tag == _ROW:
            number = int(node.get("r"))
            if node.get("hidden") in ("1", "true"):
                hidden_rows.add(number)
            if _fast_xml is None:
                for cell in node:
                    if cell.tag == _CELL:
                        element = cell.find(_INLINE if cell.get("t") == "inlineStr" else _VALUE)
                        if element is not None:
                            _record_value(cell, element, strings, strikes, values, changed)
            if values:
                rows[number] = values
            if changed:
                raw[number] = changed
            values, changed = {}, {}
            node.clear()
            if _fast_xml is not None:
                while node.getprevious() is not None:
                    del node.getparent()[0]
        elif node.tag == _COLUMN and node.get("hidden") in ("1", "true"):
            hidden_cols.update(range(int(node.get("min")), int(node.get("max")) + 1))
        elif node.tag == _MERGE:
            merges.append(range_boundaries(node.get("ref")))
    header, fields, roles = 0, {}, {}
    for number, values in rows.items():
        if number > 39:
            break
        if number in hidden_rows:
            continue
        candidate = {col: role for col, value in values.items() if (role := _pn_role(value))[0]}
        mapping = _fields(values)
        if candidate and "DESC" in mapping and len(mapping) >= 3:
            header, fields, roles = number, mapping, candidate
            break
    occupied = {col for number, row in rows.items() if number > header and number not in hidden_rows
                for col in roles if _present(row.get(col, ""))}
    groups = defaultdict(list)
    labels = {}
    for col, (role, color) in roles.items():
        group = (role, _color_key(color))
        groups[group].append(col)
        labels.setdefault(group, color)

    def ranked(group):
        return ([col for col in group if col not in hidden_cols and col in occupied]
                or [col for col in group if col in occupied]
                or [col for col in group if col not in hidden_cols] or group)

    variants = {labels[group]: ranked(cols) for group, cols in groups.items() if group[0] == "variant"
                and any(col in occupied for col in cols)}
    if not variants:
        variants = {labels[group]: ranked(cols) for group, cols in groups.items() if group[0] == "variant"}
    final, temporary, part = (ranked(groups[(kind, "")]) for kind in ("final", "temporary", "part"))
    if any(col in occupied and col not in hidden_cols for col in part) and not any(col not in hidden_cols for col in final):
        final = []
    role = "主要 BOM"
    has_parts = occupied or any(
        number > header and number not in hidden_rows and
        (row.get(fields.get("DESC")) or row.get(fields.get("DRAWING")))
        for number, row in rows.items()
    )
    if not header or not has_parts:
        role = "無可辨識的料件表"
    elif _LEVEL_SHEET.search(name) and len(variants) == 1:
        role = "階層佐證"
    elif len(part) > 1 or not any(key in fields for key in ("DRAWING", "PIC", "FINISH", "SUPPLIER")):
        role = "輔助資料"
    return SourceSheet(name, state, rows, raw, hidden_rows, hidden_cols, merges, header, fields,
                       variants, final, temporary, part, role)


def source_signature(path):
    info = os.stat(path)
    return f"{info.st_mtime_ns}:{info.st_size}"


def read_part_sheets(path):
    path = os.path.abspath(path)
    signature = source_signature(path)
    return signature, _read_source(path, signature)


@lru_cache(maxsize=1)
def _read_source(path, signature):
    with ZipFile(path) as archive:
        members = set(archive.namelist())
        rels = list(_relationships(archive, _WORKBOOK_XML, members))
        parts = {rel.get("Id"): _related_path(_WORKBOOK_XML, rel.get("Target")) for rel in rels
                 if rel.get("Target") and rel.get("TargetMode") != "External"}
        ancillary = {rel.get("Type", "").rsplit("/", 1)[-1]: parts[rel.get("Id")] for rel in rels if rel.get("Id") in parts}
        strings = []
        if shared := ancillary.get("sharedStrings"):
            with archive.open(shared) as stream:
                for _, node in ET.iterparse(stream, events=("end",)):
                    if node.tag == _XML + "si":
                        strings.append(_string(node))
                        node.clear()
        strikes = _styles(archive, ancillary.get("styles"))
        workbook = ET.fromstring(archive.read(_WORKBOOK_XML))
        sheets = []
        for item in workbook.findall("s:sheets/s:sheet", _XML_NS):
            name = item.get("name")
            if any(key.upper() in name.upper() for key in EXCLUDE_SHEET_KEYWORDS):
                continue
            part = parts[item.get("{" + _XML_NS["r"] + "}id")]
            if part not in members:
                continue
            with archive.open(part) as stream:
                sheet = _read_sheet(stream, name, item.get("state", "visible"), strings, strikes)
            if sheet.header:
                sheets.append(sheet)
    if signature != source_signature(path):
        raise ValueError("BOM 在讀取期間有變動，請重新分析。")
    return sheets


@dataclass
class ExportRow:
    source: SourceSheet
    row: int
    part_number: str
    details: dict
    colors: tuple = ()
    review_column: str = ""
    review_note: str = ""

    @property
    def highlighted_columns(self):
        missing = {column for field, column in PLAN_FIELDS.items()
                   if not (self.part_number if field == "PN" else self.details.get(field))}
        if self.review_column:
            missing.add(self.review_column)
        return missing


@dataclass
class BomPlan:
    signature: str
    sources: list
    rows: list
    fallback_count: int
    errors: list

    def preview(self):
        counts = defaultdict(int)
        for item in self.rows:
            counts[item.source.name] += 1
        return {
            "signature": self.signature, "sources": self.sources,
            "row_count": len(self.rows),
            "source_counts": [{"sheet": name, "count": count} for name, count in counts.items()],
            "highlighted_count": sum(bool(item.highlighted_columns) for item in self.rows),
            "fallback_count": self.fallback_count, "errors": self.errors,
        }


def _merged_lookup(sheet, columns):
    result = {}
    for c1, r1, c2, r2 in sheet.merges:
        if r1 <= sheet.header or c1 not in columns:
            continue
        for row in range(r1, r2 + 1):
            result[row, c1] = (c1, r1, c2, r2)
    return result


def _details(sheet, row, vertical):
    values = sheet.rows[row]
    return {name: values[col] if col in values else vertical.get((row, col), "")
            for name, col in sheet.fields.items()}


def _vertical_values(sheet):
    values = {}
    fields = set(sheet.fields.values())
    for c1, r1, c2, r2 in sheet.merges:
        if c1 == c2 and c1 in fields and r1 > sheet.header:
            original = sheet.rows.get(r1, {}).get(c1, "")
            for row in range(r1 + 1, r2 + 1):
                values[row, c1] = original
    return values


def _memberships(sheets):
    evidence = defaultdict(lambda: defaultdict(set))
    for sheet in sheets:
        if sheet.state != "visible" or sheet.role != "階層佐證":
            continue
        color, candidates = next(iter(sheet.variants.items()))
        if len(candidates) != 1 or not (drawing := sheet.fields.get("DRAWING")):
            continue
        pn_col = candidates[0]
        vertical = _vertical_values(sheet)
        for row, values in sheet.rows.items():
            if row <= sheet.header or row in sheet.hidden_rows:
                continue
            pn = values.get(pn_col, "")
            drawing_no = values.get(drawing, vertical.get((row, drawing), ""))
            if _usable_pn(pn) and _present(drawing_no):
                evidence[(_label(pn), _label(drawing_no))][_color_key(color)].add(sheet.name)
    return evidence


def _plan_rows(sheet, chosen, evidence, output, errors, check):
    variants = sheet.variants
    groups = list(variants.values()) if variants else [sheet.final, sheet.temporary, sheet.part]
    for cols in groups:
        if len(cols) > 1 and chosen not in cols:
            errors.append(f"{sheet.name}：請指定料號欄。")
            return 0
    if chosen is not None and chosen not in sheet.manual_columns:
        errors.append(f"{sheet.name}：選取的料號欄已變動，請重新選擇。")
        return 0
    plan_cols = {color: chosen if chosen in cols else cols[0] for color, cols in variants.items()}
    regular = [chosen if chosen in cols else cols[0] for cols in groups if cols] if not variants else []
    if not plan_cols and not regular:
        return 0
    variant_by_col = {col: color for color, col in plan_cols.items()}
    merge_index = _merged_lookup(sheet, set(variant_by_col))
    vertical = _vertical_values(sheet)
    fallback_count = 0
    for row, values in sheet.rows.items():
        check()
        if row <= sheet.header or row in sheet.hidden_rows:
            continue
        details = _details(sheet, row, vertical)
        desc, drawing = details.get("DESC", ""), details.get("DRAWING", "")
        if not desc and not values.get(sheet.fields.get("DRAWING")) and not any(
                values.get(col) for col in (*regular, *variant_by_col)):
            continue

        def add_review(col, reason, colors=(), end_col=None, destination="D"):
            ref = f"{get_column_letter(col)}{row}"
            if end_col is not None:
                ref += f":{get_column_letter(end_col)}{row}"
            pn = values.get(col, "")
            note = f"{reason}（{ref}）"
            if not pn:
                original = sheet.raw.get(row, {}).get(col, values.get(col, ""))
                if original:
                    note += f"\n原值：{original}"
            output.append(ExportRow(sheet, row, pn, details, tuple(colors), destination, note))

        if not variants:
            col = next((c for c in regular if _present(values.get(c, ""))), regular[0])
            pn = values.get(col, "")
            if _usable_pn(pn):
                output.append(ExportRow(sheet, row, pn, details))
                fallback_count += bool(sheet.final and col not in sheet.final)
            else:
                add_review(col, "引用料號，需人工核對" if _reference(pn) else "缺少有效料號")
            continue

        any_value = False
        for color, col in plan_cols.items():
            pn = values.get(col, "")
            if not _present(pn):
                continue
            any_value = True
            merge = merge_index.get((row, col))
            if merge and merge[0] < merge[2]:
                scope = [name for name, c in plan_cols.items() if merge[0] <= c <= merge[2]]
                confirmed = evidence.get((_label(pn), _label(drawing)), {}) if _usable_pn(pn) else {}
                pending = [name for name in scope if _color_key(name) not in confirmed]
                for name in scope:
                    if _color_key(name) in confirmed:
                        output.append(ExportRow(sheet, row, pn, details, (name,)))
                if pending:
                    add_review(col, "合併料號的色版待核對", pending, end_col=merge[2],
                               destination="K" if _usable_pn(pn) else "D")
            elif _usable_pn(pn):
                output.append(ExportRow(sheet, row, pn, details, (color,)))
            else:
                add_review(col, "引用料號，需人工核對" if _reference(pn) else "缺少有效料號", [color])
        if not any_value:
            colors = tuple(plan_cols) if len(plan_cols) == 1 else ()
            add_review(next(iter(plan_cols.values())), "缺少有效料號", colors)
    return fallback_count


def analyze_bom(path, selection=None, check=lambda: None):
    signature, sheets = read_part_sheets(path)
    validation = []
    if selection is not None:
        missing = set(selection) - {sheet.name for sheet in sheets}
        if missing:
            validation.append("分頁名稱已變動，請重新選擇來源。")
    selected = []
    sources = []
    for sheet in sheets:
        check()
        eligible = sheet.role != "無可辨識的料件表"
        default = sheet.state == "visible" and sheet.role == "主要 BOM"
        active = eligible and (default if selection is None else sheet.name in selection)
        manual = selection.get(sheet.name) if selection is not None else None
        if active:
            selected.append((sheet, manual))
        sources.append({
            "name": sheet.name, "state": sheet.state, "role": sheet.role, "selected": active, "eligible": eligible,
            "columns": [{"index": col, "label": f"{get_column_letter(col)} · {sheet.rows[sheet.header][col].replace(chr(10), ' ')}"}
                        for col in sheet.manual_columns], "column": manual,
            "part_columns": [get_column_letter(col) for col in sorted(set(
                [col for cols in sheet.variants.values() for col in cols]
                if sheet.variants else sheet.final + sheet.temporary + sheet.part))],
        })
    if not selected:
        validation.append("請選取至少一張可轉換的 BOM 分頁。")
    parents = [sheet for sheet in sheets if sheet.state == "visible" and len(sheet.variants) > 1 and sheet.role == "主要 BOM"]
    evidence = _memberships(sheets) if len(parents) == 1 else {}
    rows = []
    parent = parents[0] if len(parents) == 1 else None
    fallback = sum(_plan_rows(sheet, col, evidence if sheet is parent else {}, rows, validation, check)
                   for sheet, col in selected)
    if selected and not rows and not validation:
        validation.append("所選分頁沒有可轉換的料件。")
    return BomPlan(signature, sources, rows, fallback, validation)
