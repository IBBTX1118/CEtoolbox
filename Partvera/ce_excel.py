import glob
import os
import posixpath
import zipfile
import logging
import tempfile
import xml.etree.ElementTree as ET
import xlwings as xw

try:
    from lxml import etree as _fast_xml
except ImportError:
    _fast_xml = None


def _xml_fromstring(data: bytes):
    return _fast_xml.fromstring(data) if _fast_xml is not None else ET.fromstring(data)


def excel_files(directory, *, macro_enabled=True):
    """列出目錄中的 Excel 檔案，維持 XLSX 優先及原始掃描順序。"""
    extensions = ("*.xlsx", "*.xlsm") if macro_enabled else ("*.xlsx",)
    return [
        path for extension in extensions
        for path in glob.glob(os.path.join(directory, extension))
        if not os.path.basename(path).startswith("~$")
    ]


def set_excel_alerts(app, enabled):
    try:
        app.display_alerts = enabled
        app.api.DisplayAlerts = enabled
    except Exception:
        pass


def close_excel(app, *books, restore=()):
    """先在仍有活頁簿開啟時還原計算模式，再逐一關閉活頁簿、還原其餘設定並結束 Excel。"""
    defaults = {"screen_updating": True, "calculation": "automatic", "display_alerts": True}
    if app is not None and "calculation" in restore and any(book is not None for book in books):
        try:
            app.calculation = defaults["calculation"]
        except Exception:
            pass
    for book in books:
        try:
            if book is not None:
                book.close()
        except Exception:
            pass
    if app is None:
        return
    for setting in restore:
        if setting == "calculation":
            continue
        if setting == "alerts":
            set_excel_alerts(app, True)
        else:
            try:
                setattr(app, setting, defaults[setting])
            except Exception:
                pass
    try:
        app.quit()
    except Exception:
        pass


class SafeExcelContext:
    """提供可單獨使用的 Excel 工作階段。"""

    def __init__(self, visible=False):
        self.visible = visible
        self.app = None

    def __enter__(self):
        self.app = xw.App(visible=self.visible, add_book=False)
        set_excel_alerts(self.app, False)
        return self.app

    def __exit__(self, exc_type, exc_val, exc_tb):
        close_excel(self.app, restore=("alerts",))


def last_used_row(sheet, columns):
    bottom = sheet.cells.last_cell.row
    return max(sheet.range(bottom, column).end("up").row for column in columns)


def read_column(sheet, column, start, end):
    return sheet.range((start, column), (end, column)).options(ndim=1).value


def batch_delete_rows(ws, rows_to_delete: list) -> list[int]:
    """批次刪除指定列號，透過連續區間整併與 240 字元分割，避免 Excel COM 溢位並回傳實際刪除列號"""
    if not rows_to_delete:
        return []

    rows = sorted(list(set(int(r) for r in rows_to_delete)))
    ranges = []
    start_r = rows[0]
    prev_r = rows[0]

    for r in rows[1:]:
        if r == prev_r + 1:
            prev_r = r
        else:
            ranges.append((f"{start_r}:{prev_r}", list(range(start_r, prev_r + 1))))
            start_r = r
            prev_r = r
    ranges.append((f"{start_r}:{prev_r}", list(range(start_r, prev_r + 1))))

    chunks = []
    chunk_addrs = []
    chunk_rows = []
    length = 0
    for address, span_rows in ranges:
        if length + len(address) + 1 > 240:
            chunks.append((",".join(chunk_addrs), chunk_rows))
            chunk_addrs = []
            chunk_rows = []
            length = 0
        chunk_addrs.append(address)
        chunk_rows.extend(span_rows)
        length += len(address) + 1
    if chunk_addrs:
        chunks.append((",".join(chunk_addrs), chunk_rows))

    # 先刪底部區塊，讓上方區塊的 Excel 列號保持有效。
    deleted = []
    for address, span_rows in reversed(chunks):
        try:
            ws.range(address).api.EntireRow.Delete()
            deleted.extend(span_rows)
        except Exception as error:
            logging.warning(f"批次刪除失敗 ({address}): {error}")
    return sorted(deleted)


_CONFLICT_EXACT_NAMES = frozenset({
    r"\a",
    "_Key",
    "_Table1",
    "Criteria",
    "Database",
    "Extract",
    "_Dist",
    "_Fill",
    "_xlnm.Criteria",
    "_xlnm.Database",
    "_xlnm.Extract",
})


def _is_conflict_defined_name(name_str: str) -> bool:
    """判斷是否為 Excel 複製分頁時常見的衝突／遺留定義名稱，避免誤刪使用者自訂名稱。"""
    base_name = name_str.rsplit("!", 1)[-1]
    return base_name in _CONFLICT_EXACT_NAMES or base_name.startswith(r"\a")


def clean_defined_names(wb, verbose: bool = False) -> int:
    """清理活頁簿中損壞參照與衝突的定義名稱"""
    deleted_count = 0
    names_collection = wb.api.Names
    if names_collection.Count > 0:
        logging.info(f"開始清理活頁簿 {wb.name} 的衝突定義名稱")
        for name in list(names_collection):
            try:
                name_str = str(name.Name or "")
                refers_to = str(name.RefersTo or "")
                is_invalid = "#REF!" in refers_to
                if is_invalid or _is_conflict_defined_name(name_str):
                    name.Delete()
                    deleted_count += 1
            except Exception as ne:
                logging.debug(f"刪除單個定義名稱失敗: {ne}")
    return deleted_count


def resize_and_center_picture(pic, target_rng, placement=1) -> None:
    """等比例縮放並將圖片置中於目標儲存格"""
    try:
        _ = pic.name
    except Exception:
        return

    try:
        pad = 4
        width, height = target_rng.width, target_rng.height
        cell_w = max(width - pad, 1)
        cell_h = max(height - pad, 1)

        pic_w = max(pic.width, 1)
        pic_h = max(pic.height, 1)

        try:
            if hasattr(pic, "lock_aspect_ratio"):
                pic.lock_aspect_ratio = False
            elif hasattr(pic.api, "ShapeRange"):
                pic.api.ShapeRange.LockAspectRatio = 0
            else:
                pic.api.LockAspectRatio = 0
        except Exception:
            pass

        ratio = min(cell_w / pic_w, cell_h / pic_h)
        new_w = pic_w * ratio
        new_h = pic_h * ratio

        pic.width = new_w
        pic.height = new_h
        pic.top = target_rng.top + (height - new_h) / 2
        pic.left = target_rng.left + (width - new_w) / 2

        try:
            pic.api.Placement = placement
        except Exception:
            pass
    except Exception as e:
        logging.warning(f"圖片縮放失敗 ({getattr(pic, 'name', 'Unknown')}): {e}")


_WORKBOOK_XML = "xl/workbook.xml"
_XML_NS = {
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def _extract_media(archive, output_dir, extracted, only_names=None):
    for member in archive.infolist():
        if member.filename.startswith("xl/media/") and not member.is_dir():
            name = posixpath.basename(member.filename)
            if only_names is not None and name not in only_names:
                continue
            path = os.path.join(output_dir, name)
            with archive.open(member) as source, open(path, "wb") as target:
                target.write(source.read())
            extracted[name] = path


def extract_xlsx_media_images(xlsx_path: str, output_dir: str) -> dict:
    """將 XLSX 的 xl/media 圖片提取至指定目錄。"""
    files = {}
    if os.path.exists(xlsx_path):
        os.makedirs(output_dir, exist_ok=True)
        try:
            with zipfile.ZipFile(xlsx_path) as archive:
                _extract_media(archive, output_dir, files)
        except Exception as error:
            logging.warning(f"Zip 提取圖片失敗 ({xlsx_path}): {error}")
    return files


def _relationships(archive, part, members):
    directory, name = posixpath.split(part)
    filename = posixpath.join(directory, "_rels", name + ".rels")
    return _xml_fromstring(archive.read(filename)) if filename in members else ()


def _related_path(part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    if part == _WORKBOOK_XML and target.startswith("xl/"):
        return target
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target.replace("\\", "/")))


def _drawing_anchors(archive, drawing, members):
    images = {
        rel.get("Id"): posixpath.basename(rel.get("Target", ""))
        for rel in _relationships(archive, drawing, members)
        if rel.get("Id") and rel.get("Target")
    }
    for anchor in _xml_fromstring(archive.read(drawing)):
        row = anchor.findtext(".//xdr:from/xdr:row", namespaces=_XML_NS)
        if row is None:
            continue
        try:
            excel_row = int(row) + 1  # OpenXML 列號由 0 開始。
        except ValueError:
            continue
        for blip in anchor.findall(".//a:blip", _XML_NS):
            media_name = images.get(blip.get(f"{{{_XML_NS['r']}}}embed"))
            if media_name:
                yield excel_row, media_name


def extract_sheet_images_by_row(xlsx_path: str, target_dir: str = None, *, sheet_names=None) -> tuple[dict, str]:
    """回傳 ({工作表名稱: {Excel 列號: [圖片路徑]}}, 暫存目錄)。指定 sheet_names 時僅解壓該工作表所需圖片。"""
    if not xlsx_path or not os.path.exists(xlsx_path) or not zipfile.is_zipfile(xlsx_path):
        return {}, None
    temp_dir = target_dir or tempfile.mkdtemp(prefix="ce_images_")
    result = {}
    selected = set(sheet_names) if sheet_names is not None else None
    try:
        with zipfile.ZipFile(xlsx_path) as archive:
            members = set(archive.namelist())
            if _WORKBOOK_XML not in members:
                return result, temp_dir
            has_media = any(name.startswith("xl/media/") for name in members)
            if not has_media:
                return result, temp_dir
            worksheets = {
                rel.get("Id"): rel.get("Target")
                for rel in _relationships(archive, _WORKBOOK_XML, members)
            }
            workbook = _xml_fromstring(archive.read(_WORKBOOK_XML))
            raw_rows_by_sheet = {}
            needed_media = set()
            for sheet in workbook.findall(".//s:sheet", _XML_NS):
                name = sheet.get("name")
                if selected is not None and name not in selected:
                    continue
                target = worksheets.get(sheet.get(f"{{{_XML_NS['r']}}}id"))
                if not name or not target:
                    continue
                part = _related_path(_WORKBOOK_XML, target)
                rows = {}
                for rel in _relationships(archive, part, members):
                    if not rel.get("Type", "").endswith("/drawing") or not rel.get("Target"):
                        continue
                    drawing = _related_path(part, rel.get("Target"))
                    if drawing in members:
                        for row, media_name in _drawing_anchors(archive, drawing, members):
                            rows.setdefault(row, []).append(media_name)
                            needed_media.add(media_name)
                if rows:
                    raw_rows_by_sheet[name] = rows
            if not needed_media:
                return result, temp_dir
            media = {}
            _extract_media(archive, temp_dir, media, only_names=needed_media)
            for name, rows in raw_rows_by_sheet.items():
                mapped = {
                    row: [media[m] for m in media_list if m in media]
                    for row, media_list in rows.items()
                }
                mapped = {row: paths for row, paths in mapped.items() if paths}
                if mapped:
                    result[name] = mapped
    except Exception as error:
        logging.warning(f"解析 OpenXML 圖片失敗 ({xlsx_path}): {error}")
    return result, temp_dir


def add_sheet_hyperlink(cell, target_sheet_name: str, target_cell: str = "A1", text_to_display: str = None) -> None:
    """在儲存格寫入連往指定工作表的內部超連結，若 COM 呼叫失敗則自動降級為 Excel HYPERLINK 公式"""
    display = str(text_to_display if text_to_display is not None else (cell.value or target_sheet_name))
    escaped_sheet = str(target_sheet_name).replace("'", "''")
    sub_address = f"'{escaped_sheet}'!{target_cell}"
    try:
        cell.api.Hyperlinks.Add(
            Anchor=cell.api,
            Address="",
            SubAddress=sub_address,
            TextToDisplay=display
        )
    except Exception:
        try:
            escaped_addr = sub_address.replace('"', '""')
            escaped_display = display.replace('"', '""')
            cell.formula = f'=HYPERLINK("#{escaped_addr}", "{escaped_display}")'
        except Exception as fe:
            logging.warning(f"寫入超連結失敗 ({sub_address}): {fe}")


def clear_openpyxl_tab_selection(wb) -> None:
    """清除 openpyxl 活頁簿中多工作表的 tabSelected 屬性，防止 Excel 開啟時進入群組模式導致 COM AddPicture 報 1004"""
    sheets = list(wb.worksheets)
    for idx, ws in enumerate(sheets):
        try:
            if ws.views and ws.views.sheetView:
                ws.views.sheetView[0].tabSelected = (idx == 0)
        except Exception as e:
            logging.debug(f"重設工作表 {getattr(ws, 'title', '')} tabSelected 失敗: {e}")


def expand_template_rows_if_needed(sht, start_row: int, needed_count: int) -> int:
    """
    若資料筆數超過樣板預留列數（例如 200 列），在最後一筆預留編號列下方批次插入整列，
    保留底部「備註 / 核准」合併區塊與格式，並補齊 A 欄流水編號。
    回傳實際插入的新增列數。
    """
    if needed_count <= 0:
        return 0

    scan_limit = max(start_row + 400, start_row + needed_count + 20)
    try:
        col_a_vals = sht.range(f"A{start_row}:A{scan_limit}").value
    except Exception as e:
        logging.warning(f"掃描樣板 A 欄預留列數失敗: {e}")
        return 0

    if not isinstance(col_a_vals, list):
        col_a_vals = [col_a_vals]

    last_item_row = None
    footer_keywords = ("備註", "APPROVED", "CHECKED", "QA2-")

    for offset, val in enumerate(col_a_vals):
        r = start_row + offset
        if val is None:
            continue
        if isinstance(val, (int, float)) and not isinstance(val, bool) and float(val).is_integer():
            last_item_row = r
        else:
            s_val = str(val).strip()
            if s_val.isdigit():
                last_item_row = r
            elif any(k in s_val.upper() for k in footer_keywords):
                break

    if last_item_row is None:
        return 0

    capacity = last_item_row - start_row + 1
    if needed_count <= capacity:
        return 0

    extra_rows = needed_count - capacity
    insert_at = last_item_row + 1

    # xlShiftDown = -4121, xlFormatFromLeftOrAbove = 0（純原生 COM 插入，不依賴剪貼簿）
    sht.api.Rows(f"{insert_at}:{insert_at + extra_rows - 1}").Insert(Shift=-4121, CopyOrigin=0)

    # 補齊 A 欄流水編號
    new_numbers = [[n] for n in range(capacity + 1, needed_count + 1)]
    sht.range(f"A{insert_at}:A{insert_at + extra_rows - 1}").value = new_numbers
    return extra_rows

