"""Read-only streaming XML parser for ME BOM and Part-Level Rel. Test Plan workbooks."""

from __future__ import annotations

import io
import posixpath
import re
import unicodedata
from collections import defaultdict
from pathlib import Path
from typing import Any
from zipfile import ZipFile

from openpyxl.utils.cell import column_index_from_string, range_boundaries
from PIL import Image

try:
    from lxml import etree as _fast_xml
except ImportError:  # pragma: no cover
    _fast_xml = None
import xml.etree.ElementTree as ET


class UnsupportedWorkbookError(ValueError):
    """Raised when an Excel workbook is neither a recognizable ME BOM nor a Rel. Test Plan."""


_NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_DRAWING_NS = {"s": _NS_S, "r": _NS_R, "xdr": _NS_XDR, "a": _NS_A}
_XML = "{" + _NS_S + "}"
_TAG_ROW = _XML + "row"
_TAG_COL = _XML + "col"
_TAG_MERGE = _XML + "mergeCell"
_TAG_CELL = _XML + "c"
_TAG_VAL = _XML + "v"
_TAG_INLINE = _XML + "is"
_TAG_SI = _XML + "si"
_TAG_T = _XML + "t"
_TAG_R = _XML + "r"
_TAG_RPR = _XML + "rPr"
_TAG_STRIKE = _XML + "strike"

EXCLUDE_SHEET_KEYWORDS = (
    "原則",
    "變更",
    "CHANGE",
    "LIST",
    "履歷",
    "HISTORY",
    "COVER",
    "INDEX",
)

NO_TEST_KEYWORDS = {"", "x", "-", "/", "—", "n/a", "na", "無", "无", "none", "n", "no"}
_MISSING_VALS = {"", "-", "/", "—", "n/a", "na", "none", "tbd", "tbc", "無", "无", "待定", "#n/a"}

_PN_LABEL_RE = re.compile(
    r"(?<![a-z])(?:part\s*(?:number|no\.?)(?![a-z])|p\.?\s*n\.?(?![a-z])|plm(?![a-z]))|料号|料號"
)
_EMPTY_CELL_RE = re.compile(rb"<c\b[^<>]*/>")
_FOOTER_RE = re.compile(r"^\s*(?:備註|备注|approved|checked|qa2-)", re.I)
_TRAILING_ADMIN_HEADERS = {"測試時間", "测试时间", "備註", "备注", "remark", "remarks", "note", "notes"}
_COSTING_HEADER_TOKENS = (
    "unit price",
    "tooling cost",
    "jig cost",
    "moq",
    "mpq",
    "incoterms",
    "curr.",
    "allocate %",
    "target price",
    "目標單價",
    "目標模具費",
)
_TEST_HEADER_TOKENS = (
    "測試",
    "测试",
    "試驗",
    "试验",
    "test",
    "quv",
    "rca",
    "鹽霧",
    "盐雾",
    "百格",
    "耐磨",
    "衝擊",
    "冲击",
    "高溫",
    "高温",
    "低溫",
    "低温",
    "濕度",
    "湿度",
    "汗液",
    "化學",
    "化学",
    "硬度",
    "磁通",
    "退磁",
    "附著",
    "附着",
)

_FIELD_LABELS: dict[str, tuple[str, ...]] = {
    "DESC": ("description", "part name", "品名", "料件名稱", "料件名称", "名稱", "名称", "part description"),
    "DRAWING": ("drawing no", "drawing number", "圖號", "图号"),
    "MAT": ("material spec", "material", "材料規格", "材料规格", "網布材質", "网布材质", "材質", "材质"),
    "MAT_EXTRA": ("背膠材質", "背胶材质"),
    "FINISH": ("finish/surface treatment", "surface treatment", "finish", "表面處理", "表面处理"),
    "COLOR": ("color", "colour", "顏色", "颜色", "網布顏色", "网布颜色"),
    "COSMETIC": ("cosmetic part", "外觀件", "外观件", "cosmetic"),
    "NEW_PART": ("new part", "新部件"),
    "TYPE": ("type", "類型", "类型"),
    "SUPPLIER": ("vendor name", "vendor", "supplier", "供應商", "供应商"),
    "SOURCE": ("source", "採購", "采购"),
    "GROUP": ("測項分組", "测项分组"),
    "ITEM": ("item", "項目", "项目", "編號", "编号"),
}


def _xml_fromstring(data: bytes):
    return _fast_xml.fromstring(data) if _fast_xml is not None else ET.fromstring(data)


def _normalize_color_key(text: str) -> str:
    """Color normalization borrowed from Partvera/ce_bom.py."""
    name = _norm(text)
    name = re.sub(r"\s*\(\s*", "(", name)
    name = re.sub(r"\s*\)\s*", ")", name)
    return "smoke white" if name == "white smoke" else name


def _sheet_row_heights_emu(zf: ZipFile, sheet_part: str, members: set[str]) -> dict[int, float]:
    """Read explicit row heights in EMU (1 pt = 12,700 EMU) using lxml fast streaming when available."""
    if sheet_part not in members:
        return {}
    heights: dict[int, float] = {}
    parser_mod = _fast_xml if _fast_xml is not None else ET
    try:
        with zf.open(sheet_part, "r") as fp:
            if _fast_xml is not None:
                for _ev, elem in _fast_xml.iterparse(fp, events=("end",), tag=_TAG_ROW):
                    r_attr = elem.get("r")
                    ht_attr = elem.get("ht")
                    if r_attr and ht_attr:
                        try:
                            heights[int(r_attr)] = float(ht_attr) * 12700.0
                        except ValueError:
                            pass
                    elem.clear()
            else:
                for _ev, elem in parser_mod.iterparse(fp, events=("end",)):
                    if elem.tag == _TAG_ROW:
                        r_attr = elem.get("r")
                        ht_attr = elem.get("ht")
                        if r_attr and ht_attr:
                            try:
                                heights[int(r_attr)] = float(ht_attr) * 12700.0
                            except ValueError:
                                pass
                        elem.clear()
    except Exception:
        return {}
    return heights


def _is_cancelled_zero_alloc_row(
    rvals: dict[int, str],
    change_cols: list[int],
    alloc_cols: list[int],
) -> bool:
    """Return True when row has explicit cancellation note AND all present allocation/qty cols sum to 0."""
    if not change_cols or not alloc_cols:
        return False
    note = " ".join(rvals.get(c, "") for c in change_cols if rvals.get(c, "")).strip()
    if not note:
        return False
    if not re.search(r"(?:取消使用|取消評估|取消评估|已取消|(?<!不)取消|\bcancel(?:led|ed)?\b)", note, re.I):
        return False
    numeric_vals: list[float] = []
    for ac in alloc_cols:
        raw = rvals.get(ac, "").strip().replace("%", "").replace(",", "")
        if not raw or _norm(raw) in _MISSING_VALS:
            continue
        try:
            numeric_vals.append(float(raw))
        except ValueError:
            return False
    if not numeric_vals:
        return False
    return sum(abs(v) for v in numeric_vals) == 0.0


def _rels_map(zf: ZipFile, part: str, members: set[str]) -> dict[str, tuple[str, str]]:
    directory, name = posixpath.split(part)
    rels_path = posixpath.join(directory, "_rels", name + ".rels")
    if rels_path not in members:
        return {}
    root = _xml_fromstring(zf.read(rels_path))
    mapping: dict[str, tuple[str, str]] = {}
    for rel in root:
        rid = rel.get("Id")
        target = rel.get("Target")
        rtype = rel.get("Type") or ""
        if rid and target:
            mapping[rid] = (target, rtype)
    return mapping


def index_sheet_images(
    xlsx_path: str | Path,
    sheet_names: list[str] | set[str] | None = None,
    row_heights_by_sheet: dict[str, dict[int, float]] | None = None,
) -> dict[str, dict[int, list[str]]]:
    """Read-only OpenXML image index: {sheet_name: {excel_row_1based: [zip_media_path, ...]}}.

    Borrowed from Partvera/ce_excel.py extract_sheet_images_by_row, but lazy (does NOT
    decompress any image bytes), making it safe and instant even on 25MB+ BOMs.
    """
    path = Path(xlsx_path)
    if not path.is_file():
        return {}
    selected = set(sheet_names) if sheet_names is not None else None
    result: dict[str, dict[int, list[str]]] = {}
    try:
        with ZipFile(path, "r") as zf:
            members = set(zf.namelist())
            if "xl/workbook.xml" not in members:
                return {}
            if not any(m.startswith("xl/media/") for m in members):
                return {}
            wb_rels = _rels_map(zf, "xl/workbook.xml", members)
            wb_root = _xml_fromstring(zf.read("xl/workbook.xml"))
            for sheet in wb_root.findall(".//s:sheet", _DRAWING_NS):
                sname = sheet.get("name") or ""
                if not sname or (selected is not None and sname not in selected):
                    continue
                rid = sheet.get(f"{{{_NS_R}}}id") or ""
                rel_entry = wb_rels.get(rid)
                if not rel_entry:
                    continue
                sheet_part = _related_path("xl/workbook.xml", rel_entry[0])
                sheet_rels = _rels_map(zf, sheet_part, members)
                row_heights: dict[int, float] | None = (
                    row_heights_by_sheet.get(sname) if row_heights_by_sheet is not None else None
                )
                raw_candidates: dict[int, list[tuple[int, str]]] = {}
                for _drid, (target, rtype) in sheet_rels.items():
                    if not rtype.endswith("/drawing"):
                        continue
                    drawing_part = _related_path(sheet_part, target)
                    if drawing_part not in members:
                        continue
                    drawing_rels = _rels_map(zf, drawing_part, members)
                    media_lookup = {
                        k: _related_path(drawing_part, t)
                        for k, (t, _rt) in drawing_rels.items()
                    }
                    d_root = _xml_fromstring(zf.read(drawing_part))
                    for anchor in d_root:
                        row_txt = anchor.findtext(".//xdr:from/xdr:row", namespaces=_DRAWING_NS)
                        row_off_txt = anchor.findtext(".//xdr:from/xdr:rowOff", namespaces=_DRAWING_NS)
                        col_txt = anchor.findtext(".//xdr:from/xdr:col", namespaces=_DRAWING_NS)
                        to_row_txt = anchor.findtext(".//xdr:to/xdr:row", namespaces=_DRAWING_NS)
                        blip = anchor.find(".//a:blip", _DRAWING_NS)
                        if row_txt is None or blip is None:
                            continue
                        embed_id = blip.get(f"{{{_NS_R}}}embed") or ""
                        media_path = media_lookup.get(embed_id, "")
                        if not media_path or media_path not in members:
                            continue
                        try:
                            excel_row = int(row_txt) + 1
                            col_idx = int(col_txt) + 1 if col_txt is not None else 999
                            row_off = float(row_off_txt) if row_off_txt is not None else 0.0
                            to_excel_row = int(to_row_txt) + 1 if to_row_txt is not None else excel_row
                        except ValueError:
                            continue
                        # Lazy row height lookup only when anchor spans multiple rows with large rowOff
                        if row_off > 0 and to_excel_row > excel_row:
                            if row_heights is None:
                                row_heights = _sheet_row_heights_emu(zf, sheet_part, members)
                            rh = row_heights.get(excel_row)
                            if rh is not None and rh > 0 and row_off >= rh:
                                excel_row += 1
                        # Skip non-raster formats (e.g. emf/wmf) that browsers cannot render
                        ext = posixpath.splitext(media_path)[1].lower()
                        if ext in (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"):
                            raw_candidates.setdefault(excel_row, []).append((col_idx, media_path))
                if raw_candidates:
                    # Prefer Picture column (commonly col 6 or lowest image-col <= 10) over Finish/icon cols
                    rows_map: dict[int, list[str]] = {}
                    for r_idx, items_list in raw_candidates.items():
                        items_list.sort(key=lambda pair: (0 if pair[0] == 6 else (1 if 2 <= pair[0] <= 10 else 2), pair[0]))
                        rows_map[r_idx] = [mp for _c, mp in items_list]
                    result[sname] = rows_map
    except Exception:
        return {}
    return result


def extract_row_thumbnail(
    xlsx_path: str | Path,
    sheet_name: str,
    row_number: int,
    *,
    max_side: int = 240,
    image_index: dict[str, dict[int, list[str]]] | None = None,
) -> tuple[bytes, str] | None:
    """Extract and resize a single BOM row image lazily without COM or clipboard."""
    path = Path(xlsx_path)
    if not path.is_file():
        return None
    idx = image_index if image_index is not None else index_sheet_images(path, {sheet_name})
    candidates = idx.get(sheet_name, {}).get(int(row_number), [])
    if not candidates:
        return None
    media_member = candidates[0]
    try:
        with ZipFile(path, "r") as zf:
            raw = zf.read(media_member)
        with Image.open(io.BytesIO(raw)) as im:
            im.load()
            if max(im.size) > max_side:
                im.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
            out = io.BytesIO()
            if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
                im.convert("RGBA").save(out, format="PNG", optimize=True)
                return out.getvalue(), "image/png"
            im.convert("RGB").save(out, format="JPEG", quality=82, optimize=True)
            return out.getvalue(), "image/jpeg"
    except Exception:
        return None


def _norm(text: Any) -> str:
    if text is None:
        return ""
    return " ".join(unicodedata.normalize("NFKC", str(text)).casefold().split())


def _present(text: str) -> bool:
    return _norm(text) not in _MISSING_VALS


def _is_strike(props: Any) -> bool:
    if props is None:
        return False
    item = props.find(_TAG_STRIKE)
    return item is not None and item.get("val", "1") not in ("0", "false", "off")


def _extract_rich_text(el: Any) -> tuple[str, str]:
    if el is None:
        return "", ""
    direct = el.findtext(_TAG_T, "")
    runs = []
    for run in el.findall(_TAG_R):
        t = run.findtext(_TAG_T, "")
        runs.append((t, _is_strike(run.find(_TAG_RPR))))
    original = direct + "".join(t for t, _ in runs)
    clean = direct + "".join(t for t, strike in runs if not strike)
    return original, clean


def _read_shared_strings(zf: ZipFile, path: str | None) -> list[str]:
    if not path or path not in zf.namelist():
        return []
    strings: list[str] = []
    with zf.open(path) as stream:
        if _fast_xml is not None:
            events = _fast_xml.iterparse(stream, events=("end",), tag=(_TAG_SI,), resolve_entities=False)
        else:
            events = ET.iterparse(stream, events=("end",))
        for _, node in events:
            if node.tag == _TAG_SI:
                _, clean = _extract_rich_text(node)
                strings.append(clean.strip())
                node.clear()
                if _fast_xml is not None:
                    while node.getprevious() is not None:
                        del node.getparent()[0]
    return strings


def _read_strike_styles(zf: ZipFile, path: str | None) -> set[int]:
    if not path or path not in zf.namelist():
        return set()
    data = zf.read(path)
    root = _fast_xml.fromstring(data) if _fast_xml is not None else ET.fromstring(data)
    fonts_el = root.find(_XML + "fonts")
    strike_fonts = {
        i for i, font in enumerate(fonts_el if fonts_el is not None else ()) if _is_strike(font)
    }
    xfs_el = root.find(_XML + "cellXfs")
    return {
        i
        for i, xf in enumerate(xfs_el if xfs_el is not None else ())
        if int(xf.get("fontId", 0)) in strike_fonts
    }


def _related_path(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    if base_part == "xl/workbook.xml" and target.startswith("xl/"):
        return target
    parts = (base_part.rsplit("/", 1)[0] + "/" + target.replace("\\", "/")).split("/")
    out: list[str] = []
    for p in parts:
        if p in ("", "."):
            continue
        if p == "..":
            if out:
                out.pop()
        else:
            out.append(p)
    return "/".join(out)


def _record_cell(cell: Any, element: Any, strings: list[str], strikes: set[int], values: dict[int, str]) -> None:
    if element.tag == _TAG_INLINE:
        _, clean = _extract_rich_text(element)
    else:
        text = element.text
        if not text:
            return
        if cell.get("t") == "s":
            idx = int(text)
            clean = strings[idx] if 0 <= idx < len(strings) else ""
        else:
            clean = text

    if int(cell.get("s", 0)) in strikes:
        return

    clean_s = clean.strip()
    if not clean_s:
        return
    ref = cell.get("r", "")
    col_str = ref.rstrip("0123456789")
    if not col_str:
        return
    col = column_index_from_string(col_str)
    values[col] = clean_s


def _stream_sheet(zf: ZipFile, member_path: str, member_size: int, strings: list[str], strikes: set[int]):
    """Stream rows, hidden_rows, merges, and row_heights_emu cleanly with fast empty-cell stripping on large sheets."""
    rows: dict[int, dict[int, str]] = {}
    hidden_rows: set[int] = set()
    merges: list[tuple[int, int, int, int]] = []
    row_heights: dict[int, float] = {}

    if member_size > 1_200_000 and _fast_xml is not None:
        raw = zf.read(member_path)
        cleaned = _EMPTY_CELL_RE.sub(b"", raw)
        root = _fast_xml.fromstring(cleaned, parser=_fast_xml.XMLParser(resolve_entities=False))
        for node in root.iter(_TAG_ROW, _TAG_MERGE):
            if node.tag == _TAG_ROW:
                rnum = int(node.get("r", 0))
                ht_attr = node.get("ht")
                if ht_attr:
                    try:
                        row_heights[rnum] = float(ht_attr) * 12700.0
                    except ValueError:
                        pass
                if node.get("hidden") in ("1", "true"):
                    hidden_rows.add(rnum)
                values: dict[int, str] = {}
                for cell in node:
                    if cell.tag == _TAG_CELL:
                        el = cell.find(_TAG_INLINE if cell.get("t") == "inlineStr" else _TAG_VAL)
                        if el is not None:
                            _record_cell(cell, el, strings, strikes, values)
                if values:
                    rows[rnum] = values
            else:
                ref = node.get("ref")
                if ref:
                    merges.append(range_boundaries(ref))
        return rows, hidden_rows, merges, row_heights

    stream_ctx = zf.open(member_path)
    try:
        values = {}
        if _fast_xml is not None:
            events = _fast_xml.iterparse(
                stream_ctx,
                events=("end",),
                tag=(_TAG_ROW, _TAG_MERGE, _TAG_VAL, _TAG_INLINE),
                resolve_entities=False,
            )
        else:
            events = ET.iterparse(stream_ctx, events=("end",))

        for _, node in events:
            tag = node.tag
            if _fast_xml is not None and tag in (_TAG_VAL, _TAG_INLINE):
                cell = node.getparent()
                if cell is not None and cell.tag == _TAG_CELL:
                    _record_cell(cell, node, strings, strikes, values)
            elif tag == _TAG_ROW:
                rnum = int(node.get("r", 0))
                ht_attr = node.get("ht")
                if ht_attr:
                    try:
                        row_heights[rnum] = float(ht_attr) * 12700.0
                    except ValueError:
                        pass
                if node.get("hidden") in ("1", "true"):
                    hidden_rows.add(rnum)
                if _fast_xml is None:
                    for cell in node:
                        if cell.tag == _TAG_CELL:
                            el = cell.find(_TAG_INLINE if cell.get("t") == "inlineStr" else _TAG_VAL)
                            if el is not None:
                                _record_cell(cell, el, strings, strikes, values)
                if values:
                    rows[rnum] = values
                    values = {}
                node.clear()
                if _fast_xml is not None:
                    while node.getprevious() is not None:
                        del node.getparent()[0]
            elif tag == _TAG_MERGE:
                ref = node.get("ref")
                if ref:
                    merges.append(range_boundaries(ref))
                node.clear()
    finally:
        stream_ctx.close()

    return rows, hidden_rows, merges, row_heights


def _match_field_columns(header_row: dict[int, str]) -> dict[str, list[int]]:
    matched: dict[str, tuple[int, int]] = {}
    multi: dict[str, list[int]] = defaultdict(list)

    for col in sorted(header_row):
        raw_text = header_row[col]
        label = _norm(raw_text)
        if not label:
            continue
        for field, keywords in _FIELD_LABELS.items():
            best_score = 0
            for kw in keywords:
                if label == kw or label == kw + ".":
                    best_score = max(best_score, 4)
                elif label.startswith(kw + " ") or label.startswith(kw + "/") or label.startswith(kw + "\n"):
                    best_score = max(best_score, 3)
                elif kw in label:
                    # Penalize RFQ Drawing No. vs Drawing No., Part Description vs Description
                    if field == "DRAWING" and "rfq" in label:
                        best_score = max(best_score, 1)
                    elif field == "DESC" and label == "part description":
                        best_score = max(best_score, 1)
                    else:
                        best_score = max(best_score, 2)
            if best_score > 0:
                multi[field].append(col)
                prev = matched.get(field)
                if prev is None or best_score > prev[0]:
                    matched[field] = (best_score, col)

    out: dict[str, list[int]] = {}
    for field, (_, best_col) in matched.items():
        if field in ("MAT", "MAT_EXTRA"):
            out[field] = multi[field]
        else:
            out[field] = [best_col]
    return out


def _classify_pn_columns(header_row: dict[int, str]) -> tuple[list[int], list[int], list[int], dict[int, str]]:
    """Return (final_cols, merry_cols, part_cols, variant_col_to_label)."""
    final_cols: list[int] = []
    merry_cols: list[int] = []
    part_cols: list[int] = []
    variant_cols: dict[int, str] = {}

    for col in sorted(header_row):
        raw = header_row[col]
        label = _norm(raw)
        if not _PN_LABEL_RE.search(label):
            continue
        if any(bad in label for bad in ("customer", "客戶", "客户", "替代", "alternative", "參考", "参考", "價格", "价格", "rfq", "流程")):
            continue
        if any(k in label for k in ("final", "正式")):
            final_cols.append(col)
        elif any(k in label for k in ("merry", "美律")):
            merry_cols.append(col)
        elif any(k in label for k in ("暫編", "暂编", "temporary", "provisional")):
            part_cols.append(col)
        else:
            norm_raw = " ".join(unicodedata.normalize("NFKC", raw).split())
            m = _PN_LABEL_RE.search(label)
            prefix = norm_raw[: m.start()].strip(" :-_()") if m else ""
            if prefix and not any(w in prefix.casefold() for w in ("internal", "supplier", "vendor", "零件", "部品", "機構", "机构")):
                variant_cols[col] = prefix
            else:
                part_cols.append(col)

    return final_cols, merry_cols, part_cols, variant_cols


def normalize_part_numbers(raw_pn: str) -> list[str]:
    """Split multi-line/annotated part numbers into clean canonical PN tokens."""
    if not raw_pn:
        return []
    text = unicodedata.normalize("NFKC", raw_pn)
    # Remove parenthetical annotations like (修模後), (星海丰), (德洋)
    text = re.sub(r"\([^)]*\)", " ", text)
    # Remove trailing '--note' like '--加logo', '--修R角', '--logo'
    lines = []
    for line in re.split(r"[\n\r|;,]+", text):
        line = re.sub(r"--.*$", "", line).strip()
        # Also remove trailing Chinese supplier tags like '-星海丰', '-德洋', '-AbleOn'
        line = re.sub(r"\s*-[\u4e00-\u9fffA-Za-z]{2,}$", "", line).strip()
        if line:
            lines.append(line)

    tokens: list[str] = []
    seen: set[str] = set()
    for line in lines:
        for tok in re.split(r"[\s/]+", line):
            tok = tok.strip()
            if not tok or _norm(tok) in _MISSING_VALS:
                continue
            if re.match(r"^(?:same|refer|參考|参考|請|请|同上|下階|共用)", tok, re.I):
                continue
            # Must contain at least one digit and look like a part number (len >= 5)
            if len(tok) >= 5 and re.search(r"\d", tok) and re.match(r"^[A-Za-z0-9][A-Za-z0-9_-]+$", tok):
                up = tok.upper()
                if up not in seen:
                    seen.add(up)
                    tokens.append(up)
    return tokens


def _find_test_columns(
    rows: dict[int, dict[int, str]],
    merges: list[tuple[int, int, int, int]],
    header_row_num: int,
    fields: dict[str, list[int]],
) -> list[tuple[int, str]]:
    """Detect bounded Reliability Test Item columns (col_idx, test_name)."""
    header_vals = rows.get(header_row_num, {})

    # 1. Check Row 2 (or rows above header) for merged "Reliability Test Items" / "可靠性測試項目"
    for c1, r1, c2, r2 in merges:
        if r1 < header_row_num and r2 < header_row_num:
            top_txt = _norm(rows.get(r1, {}).get(c1, ""))
            if "reliability test" in top_txt or "可靠性測試" in top_txt or "可靠性测试" in top_txt:
                cols: list[tuple[int, str]] = []
                for c in range(c1, c2 + 1):
                    name = header_vals.get(c, "").strip()
                    if not name or _norm(name) in _TRAILING_ADMIN_HEADERS:
                        continue
                    cols.append((c, " ".join(name.split())))
                if cols:
                    return cols

    # Never misclassify an ME BOM with costing columns as a Rel. Test Plan
    all_headers_norm = " | ".join(_norm(v) for v in header_vals.values())
    if any(tok in all_headers_norm for tok in _COSTING_HEADER_TOKENS):
        return []

    # 2. Fallback: look for columns after GROUP/SOURCE/SUPPLIER before trailing admin columns
    anchor_candidates = []
    for k in ("GROUP", "SOURCE", "SUPPLIER", "NEW_PART", "COSMETIC"):
        if k in fields:
            anchor_candidates.extend(fields[k])
    if not anchor_candidates:
        return []
    start_after = max(anchor_candidates)

    for r_above in range(max(1, header_row_num - 3), header_row_num):
        for c, val in rows.get(r_above, {}).items():
            nv = _norm(val)
            if "reliability test" in nv or "可靠性測試" in nv or "可靠性测试" in nv:
                start_after = min(start_after, c - 1)

    cols = []
    for c in sorted(header_vals):
        if c <= start_after:
            continue
        name = header_vals[c].strip()
        n_name = _norm(name)
        if n_name in _TRAILING_ADMIN_HEADERS:
            break
        if name:
            cols.append((c, " ".join(name.split())))

    # Require at least 3 explicit test-like column headers in fallback mode
    test_like_count = sum(1 for _, cname in cols if any(tok in _norm(cname) for tok in _TEST_HEADER_TOKENS))
    if test_like_count < 3:
        return []
    return cols


def _is_project_test_list_sheet(rows: dict[int, dict[int, str]]) -> tuple[int, dict[str, int]] | None:
    """Detect 測試項目列表 sheet format (Build X / MP)."""
    for rnum in sorted(rows):
        if rnum > 15:
            break
        vals = rows[rnum]
        item_col = None
        build_cols: list[int] = []
        for c, txt in vals.items():
            nt = _norm(txt)
            if "測項" in nt or "test item" in nt:
                item_col = c
            elif nt.startswith("build") or nt == "mp":
                build_cols.append(c)
        if item_col is not None and build_cols:
            return rnum, {"item": item_col, "builds": build_cols}
    return None


def _parse_project_test_list(rows: dict[int, dict[int, str]], header_r: int, cols_info: dict[str, Any]) -> list[str]:
    item_col = cols_info["item"]
    build_cols = cols_info["builds"]
    tests: list[str] = []
    seen: set[str] = set()
    for rnum in sorted(rows):
        if rnum <= header_r:
            continue
        row = rows[rnum]
        tname = row.get(item_col, "").strip()
        if not tname:
            continue
        marked = any(
            row.get(bc, "").strip() and _norm(row.get(bc, "")) not in NO_TEST_KEYWORDS
            for bc in build_cols
        )
        if marked:
            clean_name = " ".join(tname.split())
            if clean_name not in seen:
                seen.add(clean_name)
                tests.append(clean_name)
    return tests


def parse_workbook(path: str | Path, sheet_names: list[str] | None = None) -> dict[str, Any]:
    """Read-only streaming parse of a ME BOM or Part-Level Rel. Test Plan workbook."""
    wb_path = Path(path)
    if not wb_path.is_file():
        raise FileNotFoundError(f"找不到工作簿檔案：{wb_path}")

    requested = set(sheet_names) if sheet_names is not None else None

    with ZipFile(wb_path, "r") as zf:
        members = {info.filename: info.file_size for info in zf.infolist()}
        if "xl/workbook.xml" not in members:
            raise UnsupportedWorkbookError(f"無效的 Excel 工作簿結構：{wb_path.name}")

        rels_data = zf.read("xl/_rels/workbook.xml.rels")
        rels_root = _fast_xml.fromstring(rels_data) if _fast_xml is not None else ET.fromstring(rels_data)
        rel_targets: dict[str, str] = {}
        ancillary: dict[str, str] = {}
        for rel in rels_root:
            rid = rel.get("Id", "")
            target = rel.get("Target", "")
            if not rid or not target or rel.get("TargetMode") == "External":
                continue
            resolved = _related_path("xl/workbook.xml", target)
            rel_targets[rid] = resolved
            rtype = rel.get("Type", "").rsplit("/", 1)[-1]
            ancillary[rtype] = resolved

        strings = _read_shared_strings(zf, ancillary.get("sharedStrings"))
        strikes = _read_strike_styles(zf, ancillary.get("styles"))

        wb_data = zf.read("xl/workbook.xml")
        wb_root = _fast_xml.fromstring(wb_data) if _fast_xml is not None else ET.fromstring(wb_data)

        candidate_sheets: list[tuple[str, str, str]] = []
        for sh in wb_root.findall(f".//{{{_NS_S}}}sheet"):
            sname = sh.get("name", "")
            state = sh.get("state", "visible")
            rid = sh.get(f"{{{_NS_R}}}id", "")
            target = rel_targets.get(rid, "")
            if not sname or target not in members:
                continue
            if requested is not None:
                if sname not in requested:
                    continue
            else:
                if state != "visible":
                    continue
                upper_name = sname.upper()
                if any(kw.upper() in upper_name for kw in EXCLUDE_SHEET_KEYWORDS):
                    continue
            candidate_sheets.append((sname, state, target))

        parts: list[dict[str, Any]] = []
        excluded_cancelled_all: list[dict[str, Any]] = []
        row_heights_by_sheet: dict[str, dict[int, float]] = {}
        sheets_parsed: list[str] = []
        project_planned_tests: list[str] = []
        all_test_columns: list[str] = []
        seen_test_cols: set[str] = set()
        detected_kind: str | None = None

        for sname, _state, target in candidate_sheets:
            rows, hidden_rows, merges, sheet_rh = _stream_sheet(zf, target, members[target], strings, strikes)
            if not rows:
                continue
            row_heights_by_sheet[sname] = sheet_rh

            # Check if project-level 測試項目列表 sheet
            proj_list_info = _is_project_test_list_sheet(rows)
            if proj_list_info is not None:
                p_tests = _parse_project_test_list(rows, proj_list_info[0], proj_list_info[1])
                for pt in p_tests:
                    if pt not in project_planned_tests:
                        project_planned_tests.append(pt)
                if p_tests:
                    sheets_parsed.append(sname)
                    if detected_kind is None:
                        detected_kind = "test_plan"
                continue

            # Find header row in 1..39
            header_row_num = 0
            fields: dict[str, list[int]] = {}
            pn_info: tuple[list[int], list[int], list[int], dict[int, str]] = ([], [], [], {})
            test_cols: list[tuple[int, str]] = []

            for rnum in sorted(rows):
                if rnum > 39:
                    break
                if rnum in hidden_rows:
                    continue
                rvals = rows[rnum]
                f_cand = _match_field_columns(rvals)
                p_cand = _classify_pn_columns(rvals)
                has_pn = bool(p_cand[0] or p_cand[1] or p_cand[2] or p_cand[3])
                if not ("DESC" in f_cand and has_pn):
                    continue

                t_cand = _find_test_columns(rows, merges, rnum, f_cand)
                has_eng_attrs = any(k in f_cand for k in ("MAT", "FINISH", "DRAWING", "TYPE"))

                # Test plan sheet OR valid ME BOM sheet (with engineering attributes)
                if len(t_cand) >= 3:
                    header_row_num = rnum
                    fields = f_cand
                    pn_info = p_cand
                    test_cols = t_cand
                    break
                if has_eng_attrs:
                    header_row_num = rnum
                    fields = f_cand
                    pn_info = p_cand
                    test_cols = []
                    break

            if not header_row_num:
                continue

            is_test_plan_sheet = len(test_cols) >= 3
            if is_test_plan_sheet:
                if detected_kind is None:
                    detected_kind = "test_plan"
                for _, tname in test_cols:
                    if tname not in seen_test_cols:
                        seen_test_cols.add(tname)
                        all_test_columns.append(tname)
            elif detected_kind is None:
                detected_kind = "bom"

            # Vertical merge propagation on key attribute columns
            key_cols: set[int] = set()
            for cols_list in fields.values():
                key_cols.update(cols_list)
            vertical: dict[tuple[int, int], str] = {}
            for c1, r1, c2, r2 in merges:
                if c1 == c2 and r1 > header_row_num and c1 in key_cols:
                    top_val = rows.get(r1, {}).get(c1, "")
                    if top_val:
                        for rr in range(r1 + 1, r2 + 1):
                            vertical[(rr, c1)] = top_val

            def cell_val(rnum: int, col: int) -> str:
                rdict = rows.get(rnum, {})
                return rdict[col] if col in rdict else vertical.get((rnum, col), "")

            final_cols, merry_cols, part_cols, variant_cols = pn_info
            ordered_pn_cols = final_cols + merry_cols + part_cols + list(variant_cols.keys())

            # Detect ChangeList note column and Allocate/SKU qty columns for cancelled-row exclusion
            hdr_vals = rows.get(header_row_num, {})
            prev_hdr_vals = rows.get(header_row_num - 1, {}) if header_row_num > 1 else {}
            change_cols: list[int] = []
            alloc_cols: list[int] = []
            for c_idx, h_txt in hdr_vals.items():
                hl = _norm(h_txt)
                if any(k in hl for k in ("changelist", "change list", "變更紀錄", "變更說明", "修改說明")):
                    change_cols.append(c_idx)
                elif "allocate" in hl:
                    alloc_cols.append(c_idx)
            # Also handle horizontally merged "Allocate %" / "SKU" band on header_row_num - 1
            for c1, r1, c2, r2 in merges:
                if r1 <= header_row_num <= r2 or r1 == header_row_num - 1:
                    banner_txt = _norm(prev_hdr_vals.get(c1, "") or hdr_vals.get(c1, ""))
                    if "allocate" in banner_txt or "分配比例" in banner_txt:
                        for cc in range(c1, c2 + 1):
                            if cc not in alloc_cols:
                                alloc_cols.append(cc)
            # Fallback: if a single header col is labeled "Allocate %" and adjacent cols have SKU-like 0/1 numeric values
            if len(alloc_cols) == 1:
                base_c = alloc_cols[0]
                for cc in range(base_c, base_c + 16):
                    if cc in alloc_cols:
                        continue
                    hv = _norm(hdr_vals.get(cc, ""))
                    if not hv:
                        continue
                    if any(stop in hv for stop in ("unit price", "tooling", "cost", "vendor", "supplier", "moq", "mpq", "changelist", "remark")):
                        break
                    if any(k in hv for k in ("sku", "allocate", "qty", "stereo", "mono", "uc", "teams", "2nd", "main", "std")):
                        alloc_cols.append(cc)
            # If header uses explicit "Change" or col AN with SKU columns around U..AG, check sample values
            if not alloc_cols and not is_test_plan_sheet:
                sample_rows = [rows[rr] for rr in sorted(rows) if rr > header_row_num][:25]
                for c_idx in sorted(hdr_vals):
                    hv = _norm(hdr_vals[c_idx])
                    if hv in ("u", "v") or any(k in hv for k in ("price", "cost", "moq", "mpq", "weight", "g)")):
                        continue
                    vals_seen = []
                    for sr in sample_rows:
                        sv = sr.get(c_idx, "").strip().replace("%", "")
                        if sv:
                            vals_seen.append(sv)
                    if vals_seen and all(re.fullmatch(r"0(?:\.0+)?|1(?:\.0+)?|0\.\d+", v) for v in vals_seen):
                        # Exclude columns outside typical SKU usage block if header contains PN/row/no
                        if not re.search(r"(?:no\.?|item|seq|level|階層|項次)", hv):
                            alloc_cols.append(c_idx)
            excluded_cancelled: list[dict[str, Any]] = []

            sheet_parts_added = 0
            for rnum in sorted(rows):
                if rnum <= header_row_num or rnum in hidden_rows:
                    continue
                rvals = rows[rnum]

                # Skip footer rows (備註 / APPROVED / CHECKED / QA2-)
                first_col_val = rvals.get(1, "")
                if _FOOTER_RE.match(first_col_val):
                    continue

                # Exclude cancelled rows (explicit cancellation note AND all allocation cols == 0)
                if not is_test_plan_sheet and _is_cancelled_zero_alloc_row(rvals, change_cols, alloc_cols):
                    excluded_cancelled_all.append({
                        "sheet": sname,
                        "row": rnum,
                        "drawing_no": cell_val(rnum, fields["DRAWING"][0]) if "DRAWING" in fields else "",
                        "part_name": cell_val(rnum, fields["DESC"][0]) if "DESC" in fields else "",
                        "note": " ".join(rvals.get(c, "") for c in change_cols if rvals.get(c, "")).strip(),
                    })
                    continue

                desc = cell_val(rnum, fields["DESC"][0]) if "DESC" in fields else ""
                drawing_no = cell_val(rnum, fields["DRAWING"][0]) if "DRAWING" in fields else ""
                finish = cell_val(rnum, fields["FINISH"][0]) if "FINISH" in fields else ""
                color = cell_val(rnum, fields["COLOR"][0]) if "COLOR" in fields else ""
                cosmetic = cell_val(rnum, fields["COSMETIC"][0]) if "COSMETIC" in fields else ""
                new_part = cell_val(rnum, fields["NEW_PART"][0]) if "NEW_PART" in fields else ""
                part_type = cell_val(rnum, fields["TYPE"][0]) if "TYPE" in fields else ""
                supplier = cell_val(rnum, fields["SUPPLIER"][0]) if "SUPPLIER" in fields else ""

                mat_parts: list[str] = []
                for mc in fields.get("MAT", []):
                    mv = cell_val(rnum, mc)
                    if mv and mv not in mat_parts:
                        mat_parts.append(mv)
                for mc in fields.get("MAT_EXTRA", []):
                    mv = cell_val(rnum, mc)
                    if mv and mv not in mat_parts:
                        mat_parts.append(f"背膠: {mv}")
                material_spec = " / ".join(mat_parts)

                # Collect PNs across primary / variant columns
                raw_pns: list[str] = []
                active_variants: list[str] = []
                for pc in ordered_pn_cols:
                    pv = rvals.get(pc, "").strip()
                    if pv and _present(pv):
                        if pv not in raw_pns:
                            raw_pns.append(pv)
                        if pc in variant_cols and variant_cols[pc] not in active_variants:
                            active_variants.append(variant_cols[pc])

                part_number = "\n".join(raw_pns)
                normalized_pns = normalize_part_numbers(part_number)

                # Filter out category divider rows (e.g. '塑膠類') & empty rows
                if not any((desc, material_spec, finish, part_number)):
                    continue
                # If row has NO desc, NO material, NO finish, NO PN (or only drawing/level), skip
                if not desc and not material_spec and not finish and not normalized_pns:
                    continue

                planned_tests: list[str] = []
                if is_test_plan_sheet:
                    for tc, tname in test_cols:
                        mark = rvals.get(tc, "").strip()
                        if mark and _norm(mark) not in NO_TEST_KEYWORDS:
                            planned_tests.append(tname)

                # Normalize Y/N cosmetic & new_part flags
                cosm_clean = cosmetic.strip().upper()[:1] if cosmetic.strip().upper() in ("Y", "N") else cosmetic.strip()
                newp_clean = new_part.strip().upper()[:1] if new_part.strip().upper() in ("Y", "N") else new_part.strip()

                parts.append(
                    {
                        "sheet": sname,
                        "row": rnum,
                        "part_number": part_number,
                        "normalized_pns": normalized_pns,
                        "drawing_no": drawing_no.strip(),
                        "part_name": desc.strip(),
                        "material_spec": material_spec.strip(),
                        "finish_process": finish.strip(),
                        "color": color.strip(),
                        "cosmetic_part": cosm_clean,
                        "new_part": newp_clean,
                        "part_type": part_type.strip(),
                        "supplier": supplier.strip(),
                        "source_variant": ", ".join(active_variants),
                        "color_key": _normalize_color_key(color),
                        "planned_tests": planned_tests,
                    }
                )
                sheet_parts_added += 1

            if sheet_parts_added > 0:
                sheets_parsed.append(sname)

    if detected_kind is None or (not parts and not project_planned_tests):
        raise UnsupportedWorkbookError(
            f"不支援的工作簿格式（{wb_path.name}）：未偵測到標準 ME BOM"
            "（需包含品名、料號與材質／表面處理／圖號欄位）或 Rel. Test Plan（可靠性測試項目矩陣）。"
            "例如「關鍵零件清單／良率清單」非 BOM 或測試計畫格式。"
        )

    # Lazy OpenXML image index (reuses row heights collected during parse — zero second XML pass!)
    img_idx = index_sheet_images(wb_path, set(sheets_parsed), row_heights_by_sheet=row_heights_by_sheet)
    for p in parts:
        p["has_image"] = int(p["row"]) in img_idx.get(p["sheet"], {})

    has_per_part_marks = any(bool(p["planned_tests"]) for p in parts)
    return {
        "kind": detected_kind,
        "file_name": wb_path.name,
        "sheets_parsed": sheets_parsed,
        "parts": parts,
        "project_planned_tests": project_planned_tests,
        "has_per_part_marks": has_per_part_marks,
        "test_columns": all_test_columns,
        "image_count_rows": sum(1 for p in parts if p["has_image"]),
        "image_count_indexed_rows": sum(len(v) for v in img_idx.values()),
        "excluded_cancelled_rows": excluded_cancelled_all,
    }
