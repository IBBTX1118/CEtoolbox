import os
import sys
from bisect import bisect_left
from contextlib import closing, suppress
from datetime import datetime
import re
import time
import shutil
import traceback
import logging
import threading
from tempfile import TemporaryDirectory
# 確保 Windows cp950 環境下 print emoji 不會崩潰
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
# 匯入專案共用模組
import xlwings as xw

from ce_bom import REVIEW_SHEET, analyze_bom, source_signature
from ce_critical import analyze_critical, output_path as critical_output_path, resolve_template as resolve_critical_template
from ce_config import APP_NAME, APP_VERSION, BASE_PATH, BOM_HEADER_KEYWORDS, EXCLUDE_SHEET_KEYWORDS, LOG_DIRECTORY, NO_TEST_KEYWORDS
from ce_excel import (
    add_sheet_hyperlink,
    batch_delete_rows,
    clean_defined_names,
    clear_openpyxl_tab_selection,
    close_excel,
    excel_files,
    expand_template_rows_if_needed,
    extract_sheet_images_by_row,
    last_used_row,
    read_column,
    resize_and_center_picture,
    set_excel_alerts,
)
from ce_matcher import TestItemMatcher

# 將診斷日誌留在目前使用者的資料夾。
try:
    os.makedirs(LOG_DIRECTORY, exist_ok=True)
    logging.basicConfig(
        filename=os.path.join(LOG_DIRECTORY, "debug.log"),
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
        encoding="utf-8",
    )
except OSError:
    logging.basicConfig(level=logging.INFO)

try:
    import msvcrt
except ImportError:
    msvcrt = None  # 預留跨平台相容性

STOP_FLAG = threading.Event()
CURRENT_UI_CALLBACK = None  # 格式為 def callback(percent_float_or_None, log_msg_str)


def report_log(msg: str, level: str = "INFO") -> None:
    """統一回報日誌資訊：輸出至控制台、日誌檔，若 GUI 存在則同步回傳"""
    prefix = "[錯誤] " if level == "ERROR" else "[警告] " if level == "WARNING" else ""
    full_msg = f"{prefix}{msg}"
    print(full_msg)

    if level == "ERROR":
        logging.error(msg)
    elif level == "WARNING":
        logging.warning(msg)
    else:
        logging.info(msg)

    global CURRENT_UI_CALLBACK
    if CURRENT_UI_CALLBACK:
        CURRENT_UI_CALLBACK(None, full_msg)


def log_error(msg: str) -> None:
    """輸出錯誤到終端、日誌檔與 GUI，包含 Traceback"""
    report_log(msg, level="ERROR")
    tb = traceback.format_exc()
    logging.error(tb)
    global CURRENT_UI_CALLBACK
    if CURRENT_UI_CALLBACK:
        CURRENT_UI_CALLBACK(None, tb)


def check_interrupt():
    """全域中斷監聽機制：若按下 ESC 或 GUI 設定了中斷旗標，立刻觸發中斷"""
    global STOP_FLAG
    if STOP_FLAG.is_set():
        STOP_FLAG.clear()  # 被捕獲前清除旗標
        raise KeyboardInterrupt

    global CURRENT_UI_CALLBACK
    if CURRENT_UI_CALLBACK:
        return # GUI 模式下不讀取 msvcrt 鍵盤輸入

    if msvcrt:
        while msvcrt.kbhit():
            if msvcrt.getch() == b"\x1b":
                raise KeyboardInterrupt


def print_progress(iteration, total, prefix="", suffix="", length=30, fill="█"):
    """終端機動態進度條"""
    if total == 0:
        return
    global CURRENT_UI_CALLBACK
    if CURRENT_UI_CALLBACK:
        # GUI 模式下進度已由 CURRENT_UI_CALLBACK 更新到狀態列與進度條，日誌抽屜不重複輸出覆蓋式 ASCII 進度條
        return
    percent = ("{0:.1f}").format(100 * (iteration / float(total)))
    filled_length = int(length * iteration // total)
    bar = fill * filled_length + "-" * (length - filled_length)
    print(f"\r{prefix} |{bar}| {percent}% {suffix}", end="\r")
    if iteration == total:
        print()


def report_progress(iteration, total, prefix="", suffix=""):
    """統一回報進度：在控制台畫進度條，在 GUI 則調用 callback 更新進度條與日誌"""
    if total == 0:
        return
    # 控制台渲染
    print_progress(iteration, total, prefix=prefix, suffix=suffix)

    # GUI 渲染
    global CURRENT_UI_CALLBACK
    if CURRENT_UI_CALLBACK:
        percent = 100.0 * (iteration / float(total))
        msg = f"{prefix} {percent:.1f}% {suffix}".strip()
        CURRENT_UI_CALLBACK(percent, msg)


def select_target_file(files_list, keyword, description):
    """互動式檔案選擇選單：支援方向鍵與 ESC 取消"""
    matched_files = [
        f
        for f in files_list
        if keyword.upper() in os.path.basename(f).upper()
        and not os.path.basename(f).startswith("~$")
    ]

    if not matched_files:
        return None

    if len(matched_files) == 1:
        print(f"✅ 自動選定 {description}: {os.path.basename(matched_files[0])}")
        return matched_files[0]

    idx = 0
    display_menu_for_files(matched_files, idx, description)
    while True:
        if msvcrt:
            key = msvcrt.getch()
            if key == b"\xe0":
                k = msvcrt.getch()
                if k == b"H":
                    idx = (idx - 1) % len(matched_files)
                    display_menu_for_files(matched_files, idx, description)
                elif k == b"P":
                    idx = (idx + 1) % len(matched_files)
                    display_menu_for_files(matched_files, idx, description)
            elif key == b"\r":
                print(f"\n✅ 已選擇: {os.path.basename(matched_files[idx])}")
                return matched_files[idx]
            elif key == b"\x1b":
                print(f"\n↩️ 已取消選擇 {description}，即將返回。")
                return "CANCEL"
        else:
            for i, f in enumerate(matched_files):
                print(f"[{i+1}] {os.path.basename(f)}")
            ans = input("請輸入數字選擇 (輸入 0 取消): ")
            if ans == "0":
                return "CANCEL"
            try:
                v = int(ans) - 1
                if 0 <= v < len(matched_files):
                    return matched_files[v]
            except ValueError:
                pass


def display_menu_for_files(matched_files, idx, description):
    os.system("cls" if os.name == "nt" else "clear")
    print("=" * 60)
    print(f"  📂 發現多份 {description}，請選擇：")
    print("  使用 [↑/↓] 方向鍵移動，[Enter] 確認，[ESC] 返回")
    print("-" * 60)
    for i, f in enumerate(matched_files):
        if i == idx:
            print(f"  👉 \033[1;36m[{os.path.basename(f)}]\033[0m")
        else:
            print(f"      {os.path.basename(f)}")
    print("=" * 60)


_UNREAD = object()


def get_clean_text(cell, *, value=_UNREAD):
    """文字淨化引擎：深度識別字元級刪除線（含快速短路優化）"""
    if cell is None:
        return ""
    try:
        try:
            api = cell.api
        except AttributeError:
            return str(cell).strip()

        if value is _UNREAD:
            value = cell.value
        if value is None or not (text := str(value)):
            return ""
        strike = None
        try:
            strike = api.Font.Strikethrough
        except Exception:
            pass
        if strike in (True, -1, 1):
            return ""
        if strike is False or strike == 0:
            return text.strip()

        chars = []
        for index, char in enumerate(text, 1):
            try:
                if api.Characters(index, 1).Font.Strikethrough in (True, -1, 1):
                    continue
            except Exception:
                pass
            chars.append(char)
        return "\n".join(line for raw in "".join(chars).splitlines() if (line := raw.strip()))
    except Exception as error:
        logging.warning(f"文字淨化失敗 ({cell.address}): {error}")
        return str(cell.value).strip() if cell.value else ""


def write_to_textbox(sht, content: str) -> bool:
    """寫入文字到工作表中的 TextBox 1，如果找不到則嘗試寫入任何文字方塊"""
    def write(shape):
        try:
            shape.api.TextFrame2.TextRange.Text = content
        except Exception:
            try:
                shape.api.TextFrame.Characters().Text = content
            except Exception:
                return False
        else:
            try:
                shape.api.TextFrame2.AutoSize = 1
            except Exception:
                pass
        return True

    def shape_type(shape):
        try:
            return shape.api.Type
        except Exception:
            return None

    try:
        for shape in sht.shapes:
            if any(label in shape.name for label in ("TextBox 1", "文字方塊 1")) and write(shape):
                return True
        for shape in sht.shapes:
            if shape_type(shape) == 17 or any(label in shape.name for label in ("TextBox", "文字方塊")):
                if write(shape):
                    return True
        for shape in sht.shapes:
            if shape_type(shape) not in (13, 11) and write(shape):
                return True
    except Exception as e:
        logging.warning(f"寫入 TextBox 失敗: {e}")
    return False


def _header_columns(values, keywords):
    labels = [str(val).replace("\n", " ").strip().upper() if val else "" for val in values]
    columns = {}
    for field, names in keywords.items():
        for column, label in enumerate(labels, 1):
            if field == "PN" and "CUSTOMER" in label:
                continue
            if any(name in label for name in names):
                columns[field] = column
                break
    return columns


def _row_geometry(sheet, start, end):
    heights = {}
    bounds = []
    for row in range(start, end + 1):
        check_interrupt()
        try:
            cell = sheet.range(f"A{row}")
            heights[row] = height = cell.height
            bounds.append((row, cell.top, height))
        except Exception:
            pass
    return heights, bounds


def _shape_rows(sheet, bounds, include_type, *, start=None, end=None):
    by_row = {}
    for shape in sheet.shapes:
        check_interrupt()
        try:
            if not include_type(shape.api.Type):
                continue
        except Exception:
            pass
        try:
            top = shape.top
            bottom = top + shape.height
            best_row = None
            best_overlap = 0
            for row, row_top, height in bounds:
                if height == 0:
                    continue
                overlap = min(bottom, row_top + height) - max(top, row_top)
                if overlap > best_overlap:
                    best_row, best_overlap = row, overlap
            if best_row is None:
                best_row = shape.api.TopLeftCell.Row
            if best_row and (start is None or start <= best_row <= end):
                by_row.setdefault(best_row, []).append(shape)
        except Exception as e:
            logging.debug(f"建立圖片映射失敗: {e}")
    return by_row


def _find_template(names, preferred, predicate):
    if preferred in names:
        return preferred
    return next((name for name in names if predicate(name)), None)


def _bom_template_name(name):
    return "測試項目" in name or "test plan" in name.lower()


def _test_item_sheet_name(name):
    return "測試項目列表" in name or "TEST ITEM" in name.upper()


def _index_test_items(sheet, row_count):
    matcher = TestItemMatcher()
    columns = [read_column(sheet, column, 1, row_count) for column in (2, 3, 4)]
    matcher.build_index_from_template(*columns, max_r=row_count)
    return matcher


def _copy_test_group(workbook, template, index, template_rows, selected_rows):
    template.api.Copy(After=workbook.sheets[-1].api)
    group = workbook.sheets[-1]
    try:
        group.name = f"Group {index}"
    except Exception:
        group.name = f"Group_{index}"
    batch_delete_rows(group, [row for row in template_rows if row not in selected_rows])
    return group


def _remove_partial_output(path):
    if path and os.path.exists(path):
        name = os.path.basename(path)
        try:
            os.remove(path)
            report_log(f"🧹 已自動刪除未完成的半成品檔案: {name}")
        except Exception as error:
            report_log(f"無法刪除未完成的半成品檔案 ({name}): {error}", level="WARNING")


def clean_defined_names_logic(test_plan_path=None) -> None:
    """功能 2: 清除 Excel 檔案中損壞與衝突的定義名稱"""
    target_file = test_plan_path or select_target_file(excel_files(BASE_PATH), "", "Excel 檔案")
    if target_file == "CANCEL" or not target_file:
        return

    print("\n" + "=" * 60)
    print(f"💡 提示：正在清理 [{os.path.basename(target_file)}] 的無效定義名稱...")
    print("=" * 60 + "\n")

    app = None
    wb = None
    try:
        app = xw.App(visible=False, add_book=False)
        set_excel_alerts(app, False)
        wb = app.books.open(target_file, update_links=False)
        check_interrupt()
        deleted_count = clean_defined_names(wb, verbose=True)
        check_interrupt()
        if deleted_count > 0:
            wb.save()
            print(f"\n🎉 清理完成！共刪除了 {deleted_count} 個損壞或衝突的定義名稱。")
        else:
            print("\n✅ 檢查完成！未發現損壞或衝突的定義名稱（未修改原檔案）。")
        return target_file
    except KeyboardInterrupt:
        print("\n🛑 偵測到中斷指令，已取消清理並關閉檔案（原檔未更動）。")
        raise
    except Exception as e:
        log_error(f"清理檔案定義名稱失敗: {e}")
        if CURRENT_UI_CALLBACK:
            raise
    finally:
        close_excel(app, wb, restore=("alerts",))


def _preclone_bom_sheets(path, sheet_names):
    import openpyxl

    with closing(openpyxl.load_workbook(path)) as workbook:
        name = _find_template(workbook.sheetnames, None, _bom_template_name)
        if not name:
            return []
        template = workbook[name]
        names = set(workbook.sheetnames)
        copies = []
        for desired in sheet_names:
            check_interrupt()
            sheet = workbook.copy_worksheet(template)
            sheet.title = desired[:26] + "_Copy" if desired in names else desired
            names.add(sheet.title)
            copies.append(sheet.title)
        workbook.remove(template)
        # 避免 Excel 將複製的分頁視為同一個選取群組。
        clear_openpyxl_tab_selection(workbook)
        workbook.save(path)
        return copies


def _copy_bom_sheet(workbook, template, name):
    try:
        old_names = {sheet.name for sheet in workbook.sheets}
        template.copy(after=workbook.sheets[-1])
        sheet = next(sheet for sheet in workbook.sheets if sheet.name not in old_names)
        try:
            sheet.name = name
        except Exception:
            sheet.name = name[:26] + "_Copy"
        return sheet
    except Exception as error:
        logging.warning(f"COM Copy 失敗 ({error})，使用 Sheet.Add 備用建立...")
    sheet = workbook.sheets.add(name, after=workbook.sheets[-1])
    source = template.used_range
    sheet.range("A1").value = source.value
    for column in range(1, min(source.shape[1] + 1, 50)):
        with suppress(Exception):
            sheet.range((1, column)).column_width = template.range((1, column)).column_width
    return sheet


def _bom_plan_values(item):
    details = item.details
    material, finish = details.get("MAT", ""), details.get("FINISH", "")
    annotations = [f"來源：{item.source.name}"]
    if item.colors:
        annotations.insert(0, f"色版：{'、'.join(item.colors)}")
    if item.review_note:
        annotations.append(item.review_note)
    return [
        details.get("DESC", ""), item.part_number, details.get("DRAWING", ""),
        f"1. 材質：{material}\n2. 品牌：\n3. 型號：",
        f"Texture紋路：{finish}\nPanting/Coating噴塗/塗層：\nPrint印刷：\nProcess製程：",
        details.get("COLOR", ""), details.get("COSMETIC", ""), "", "\n".join(annotations),
        details.get("SUPPLIER", ""),
    ]


def _excel_text_rows(rows):
    return [[("'" + value) if isinstance(value, str) and value.startswith(("=", "+", "-", "@", "'")) else value
             for value in row] for row in rows]


def _highlight_row_runs(sheet, by_column, color=0xD6E4FC):
    """以區間合併的方式批次標示多個欄位的多列底色，大幅減少 COM IPC 往返。"""
    for column, row_nums in by_column.items():
        if not row_nums:
            continue
        runs = []
        for number in sorted(set(row_nums)):
            if runs and runs[-1][1] == number - 1:
                runs[-1][1] = number
            else:
                runs.append([number, number])
        addresses = [f"{column}{start}:{column}{end}" for start, end in runs]
        for offset in range(0, len(addresses), 10):
            check_interrupt()
            sheet.api.Range(",".join(addresses[offset:offset + 10])).Interior.Color = color


def _highlight_bom_cells(sheet, first_row, rows):
    by_column = {}
    for number, item in enumerate(rows, first_row):
        for column in item.highlighted_columns:
            by_column.setdefault(column, []).append(number)
    _highlight_row_runs(sheet, by_column)


def _copy_bom_picture(app, picture, destination, target):
    import ctypes

    for attempt in range(3):
        check_interrupt()
        try:
            with suppress(Exception):
                clipboard = ctypes.windll.user32
                if clipboard.OpenClipboard(0):
                    try:
                        clipboard.EmptyClipboard()
                    finally:
                        clipboard.CloseClipboard()
            with suppress(Exception):
                app.api.CutCopyMode = False
            try:
                picture.api.CopyPicture(1, -4147)
            except Exception:
                picture.api.Copy()

            time.sleep(0.08)
            previous = {shape.name for shape in destination.shapes}
            destination.api.Paste(Destination=target.api)
            time.sleep(0.08)
            pasted = list(destination.shapes)
            if pasted:
                shape = next((item for item in pasted if item.name not in previous), pasted[-1])
                resize_and_center_picture(shape, target, placement=1)
            return True
        except Exception as error:
            logging.warning(f"圖片複製/貼上重試 ({attempt + 1}/3): {error}")
            time.sleep(0.1 * (2 ** attempt))
    return False


def _write_bom_row_images(app, sheet, target, source_row, paths, shapes):
    success = failures = 0
    for path in paths.get(source_row, ()):
        check_interrupt()
        if not os.path.exists(path):
            failures += 1
            report_log(f"圖片暫存檔遺失 ({sheet.name} row {source_row}): {os.path.basename(path)}", level="WARNING")
            continue
        try:
            picture = sheet.pictures.add(path, top=target.top, left=target.left)
            resize_and_center_picture(picture, target, placement=1)
            success += 1
        except Exception as error:
            failures += 1
            report_log(f"零剪貼簿圖片寫入異常 ({sheet.name} row {source_row}): {error}", level="WARNING")

    if source_row not in paths:
        for picture in shapes.get(source_row, ()):
            check_interrupt()
            if _copy_bom_picture(app, picture, sheet, target):
                success += 1
            else:
                failures += 1
                report_log(f"列 {source_row} 圖片搬運完全失敗 ({sheet.name})", level="WARNING")
    return success, failures


def _fit_rows_batch(sheet, first_row: int, last_row: int, min_height: float = 110) -> None:
    """批次執行 AutoFit 並將不足最低列高之資料列補齊，兼顧圖片高度與 COM 效能。"""
    if last_row < first_row:
        return
    try:
        sheet.range(f"{first_row}:{last_row}").api.EntireRow.AutoFit()
    except Exception as error:
        logging.debug(f"批次調整行高失敗: {error}")
    for row in range(first_row, last_row + 1):
        try:
            target = sheet.range(f"{row}:{row}")
            if target.height < min_height:
                target.row_height = min_height
        except Exception as error:
            logging.debug(f"補齊第 {row} 列最低行高失敗: {error}")


def _fit_bom_row(sheet, row):
    _fit_rows_batch(sheet, row, row)


_BOM_TEMPLATE = "HDT xxx Rel. Part Test Plan.xlsx"


def resolve_bom_template(source=None, explicit=None):
    if explicit:
        if not os.path.isfile(explicit):
            raise FileNotFoundError(f"找不到指定的公版檔案：{explicit}")
        return explicit
    source_dir = os.path.dirname(source) if source else None
    for directory in dict.fromkeys(filter(None, (source_dir, os.path.join(BASE_PATH, "templates"), BASE_PATH))):
        exact = os.path.join(directory, _BOM_TEMPLATE)
        if os.path.isfile(exact):
            return exact
        latest = max(
            (path for path in excel_files(directory, macro_enabled=False)
             if "REL. PART TEST PLAN" in os.path.basename(path).upper()),
            key=os.path.getmtime,
            default=None,
        )
        if latest:
            return latest
    return None


def default_bom_project(source):
    match = re.match(r"^([A-Za-z0-9]+)", os.path.basename(source or ""))
    return match.group(1).upper() if match else "HDT"


def planned_output(task, source, project_code=None):
    """GUI 預覽和 Excel 儲存使用同一套輸出規則。"""
    directory, filename = os.path.split(source or "")
    stem, ext = os.path.splitext(filename)
    if task == "bom":
        project_code = project_code or default_bom_project(source)
        stamp = datetime.now().strftime("%Y%m%d")
        return os.path.join(directory if source else BASE_PATH, f"{project_code} part level Rel. test plan {stamp}.xlsx")
    if task == "split":
        return os.path.join(directory, f"{stem}_供應商拆分後test plan")
    if task == "group":
        return os.path.join(directory, f"{stem}_分組後{ext}")
    if task == "dws":
        return os.path.join(directory, f"{stem}_DWS分組後{ext}")
    if task == "clean":
        return source
    raise ValueError(f"未知的工作流程 {task}")


def bom_to_test_plan_logic(bom_path=None, test_plan_path=None, project_code=None, start_row=None,
                           sheet_selection=None, inspected_signature=None):
    """功能 1: BOM 轉 Test Plan"""
    all_xlsx = excel_files(BASE_PATH, macro_enabled=False)

    bom_candidates = [
        f
        for f in all_xlsx
        if "REL PLAN" not in os.path.basename(f).upper()
        and "HDT XXX" not in os.path.basename(f).upper()
    ]
    bom_file = bom_path or select_target_file(bom_candidates, "BOM", "BOM 表")
    if bom_file == "CANCEL":
        return

    plan_file = resolve_bom_template(bom_file, test_plan_path)
    if not plan_file:
        message = f"找不到公版檔案！請將「{_BOM_TEMPLATE}」放入 templates 或 BOM 所在資料夾"
        if CURRENT_UI_CALLBACK:
            log_error(message + "，或手動指定公版檔案。")
        else:
            print(f"❌ {message}。")
        return

    if not project_code:
        default_pcode = default_bom_project(bom_file)
        if CURRENT_UI_CALLBACK:
            project_code = default_pcode
        else:
            p_in = input(f"請輸入專案代碼 (預設: {default_pcode}): ").strip()
            project_code = p_in.upper() if p_in else default_pcode

    plan_start_row = start_row if start_row else 5

    out_path = planned_output("bom", bom_file, project_code)

    app = None
    wb_bom = None
    wb_plan = None
    temp_img_dir = None
    staging = None
    total_img_ok = 0
    total_img_fail = 0

    try:
        check_interrupt()
        plan = analyze_bom(bom_file, sheet_selection, check_interrupt)
        if inspected_signature and inspected_signature != plan.signature:
            raise ValueError("BOM 已更新，請重新檢查轉換預覽後再執行。")
        if plan.errors:
            raise ValueError(" ".join(plan.errors))
        staging = TemporaryDirectory(prefix=".partvera-", dir=os.path.dirname(os.path.abspath(out_path)))
        staged_file = os.path.join(staging.name, "plan.xlsx")
        # 零剪貼簿：預先僅針對含圖片欄之來源工作表解析實體圖片
        sheet_row_images = {}
        pic_sheets = {item.source.name for item in plan.rows if "PIC" in item.source.fields}
        try:
            if pic_sheets:
                sheet_row_images, temp_img_dir = extract_sheet_images_by_row(bom_file, sheet_names=pic_sheets)
            if sheet_row_images:
                logging.info(f"成功透過 OpenXML 解析 BOM 圖片映射，暫存於: {temp_img_dir}")
        except Exception as e_img:
            logging.warning(f"OpenXML 圖片預解析失敗，將退回 COM 圖片模式: {e_img}")

        check_interrupt()
        app = xw.App(visible=False, add_book=False)
        set_excel_alerts(app, False)

        safe_project = re.sub(r"[\\/*?:\[\]]", "_", project_code).strip("'")
        desired_name = f"{safe_project[:21]}_Test Plan"

        shutil.copyfile(plan_file, staged_file)
        wb_plan = app.books.open(staged_file, update_links=False)
        clean_defined_names(wb_plan)

        app.screen_updating = False
        app.calculation = "manual"
        set_excel_alerts(app, False)

        preferred = "xxx專案部品可靠性測試項目"
        template_name = _find_template([s.name for s in wb_plan.sheets], preferred, _bom_template_name)
        if not template_name:
            raise ValueError(f"找不到樣板分頁「{preferred}」！請確認公版檔案內是否包含該分頁。")
        template = wb_plan.sheets[template_name]

        sht_new = _copy_bom_sheet(wb_plan, template, desired_name)
        with suppress(Exception):
            sht_new.api.Select(Replace=True)
        sht_new.range("A1").value = f"{project_code} part level Rel. test plan"
        rows = _excel_text_rows(_bom_plan_values(item) for item in plan.rows)
        check_interrupt()
        inserted = expand_template_rows_if_needed(sht_new, plan_start_row, len(rows))
        if inserted:
            report_log(f"已插入 {inserted} 列並保留公版底部備註區塊。")
        last_row = plan_start_row + len(rows) - 1
        sht_new.range(f"D{plan_start_row}:E{last_row}").number_format = "@"
        sht_new.range(f"K{plan_start_row}:K{last_row}").api.WrapText = True
        sht_new.range(f"C{plan_start_row}:L{last_row}").value = rows
        _highlight_bom_cells(sht_new, plan_start_row, plan.rows)
        _fit_rows_batch(sht_new, plan_start_row, last_row)

        picture_sources = {}
        photo_last_rows = {}
        for item in plan.rows:
            if "PIC" in item.source.fields:
                photo_last_rows[item.source.name] = max(item.row, photo_last_rows.get(item.source.name, 0))
        for step, item in enumerate(plan.rows, 1):
            check_interrupt()
            target_row = plan_start_row + step - 1
            name = item.source.name
            if name in photo_last_rows:
                if name not in picture_sources:
                    paths = sheet_row_images.get(name, {})
                    shapes = {}
                    if not paths:
                        if wb_bom is None:
                            wb_bom = app.books.open(bom_file, update_links=False, read_only=True)
                        source = wb_bom.sheets[name]
                        _, bounds = _row_geometry(source, item.source.header + 1, photo_last_rows[name])
                        shapes = _shape_rows(source, bounds, lambda kind: kind in (13, 11, 6, 1))
                    picture_sources[name] = paths, shapes
                paths, shapes = picture_sources[name]
                added, missing = _write_bom_row_images(app, sht_new, sht_new.range(f"B{target_row}"),
                                                       item.row, paths, shapes)
                total_img_ok += added
                total_img_fail += missing
            if step % 5 == 0 or step == len(rows):
                report_progress(int(950 * step / len(rows)), 1000,
                                prefix=f"  寫入 [{sht_new.name}] ({step}/{len(rows)}):", suffix="完成")

        highlighted = sum(bool(item.highlighted_columns) for item in plan.rows)
        if highlighted:
            report_log(f"已在「{sht_new.name}」以淡橘底標示 {highlighted} 筆含缺漏或待核對欄位的料件。")
        if template is not None:
            try:
                template.delete()
            except Exception as error:
                logging.warning(f"刪除原始樣板分頁 {template_name} 失敗: {error}")

        check_interrupt()
        try:
            app.calculation = "automatic"
        except Exception:
            pass
        wb_plan.save()
        wb_plan.close()
        wb_plan = None
        check_interrupt()
        if source_signature(bom_file) != plan.signature:
            raise ValueError("BOM 在轉換期間有變動，請重新分析。")
        os.replace(staged_file, out_path)
        if total_img_ok > 0 or total_img_fail > 0:
            lvl = "WARNING" if total_img_fail > 0 else "INFO"
            report_log(f"📊 圖片寫入總計：成功 {total_img_ok} 張，失敗 {total_img_fail} 張", level=lvl)
        print(f"\n🎉 任務完成！已將 {len(rows)} 筆料件寫入同一張 Test Plan。")
        return out_path

    except KeyboardInterrupt:
        print("\n🛑 偵測到中斷指令，已強制終止作業！")
        raise
    except Exception as e:
        log_error(f"BOM 轉換失敗: {e}")
        if CURRENT_UI_CALLBACK:
            raise
    finally:
        close_excel(app, wb_bom, wb_plan, restore=("screen_updating", "calculation", "alerts"))
        if staging is not None:
            with suppress(OSError):
                staging.cleanup()
        if temp_img_dir and os.path.exists(temp_img_dir):
            try:
                shutil.rmtree(temp_img_dir, ignore_errors=True)
            except Exception as e_rm:
                logging.debug(f"清理圖片暫存目錄失敗: {e_rm}")


def _row_hidden(sheet, row, *, include_text=False):
    hidden_values = (True, 1, -1, "True", "1", "-1") if include_text else (True, 1, -1)
    try:
        return sheet.range(f"{row}:{row}").api.EntireRow.Hidden in hidden_values
    except Exception:
        return False


def critical_parts_logic(test_plan_path, template_path=None, project_code=None, selected=None,
                         inspected_signature=None):
    """將所選外觀件匯入新版 SQE 良率追蹤公版。"""
    check_interrupt()
    analysis = analyze_critical(test_plan_path, check_interrupt)
    if inspected_signature and inspected_signature != analysis.signature:
        raise ValueError("Test Plan 已更新，請重新選取檔案並確認料件。")
    parts = analysis.select(selected)
    if not parts:
        raise ValueError("請至少選取一筆外觀件。")
    project = (project_code or analysis.project).strip().upper()
    destination = critical_output_path(test_plan_path, project)
    template = resolve_critical_template(template_path, source=test_plan_path)
    if not template:
        raise ValueError("找不到關鍵零件清單公版，請在 templates 放入 NPI 公版或手動指定。")

    app = book = wb_tp = image_directory = None
    total_img_ok = total_img_fail = 0
    with TemporaryDirectory(prefix=".partvera-critical-", dir=destination.parent) as stage:
        staged_file = os.path.join(stage, "SQE.xlsx")
        try:
            shutil.copyfile(template, staged_file)
            pic_sheets = {part.sheet for part in parts if part.has_picture_column}
            pictures, image_directory = (
                extract_sheet_images_by_row(test_plan_path, sheet_names=pic_sheets)
                if pic_sheets else ({}, None)
            )
            check_interrupt()
            app = xw.App(visible=False, add_book=False)
            app.screen_updating = False
            set_excel_alerts(app, False)
            book = app.books.open(staged_file, update_links=False)
            if len(book.sheets) != 1:
                raise ValueError("請使用只有一張資料頁的新版關鍵零件清單公版。")
            sheet = book.sheets[0]
            labels = {"B3": "美律料號", "D3": "零件描述", "I3": "關鍵物料類別", "AB4": "Action"}
            if any(label not in str(sheet.range(address).value) for address, label in labels.items()):
                raise ValueError("公版欄位與新版關鍵零件清單不符。")
            first = 6
            numbered = sheet.range(f"A{first}:A400").value
            if not isinstance(numbered, list):
                numbered = [numbered]
            capacity = 0
            for value in numbered:
                if value != capacity + 1:
                    break
                capacity += 1
            if capacity < 2:
                raise ValueError("公版沒有可辨識的料件資料區。")
            extra = len(parts) - capacity
            if extra > 0:
                # 在最後一個公版資料列前插入，讓 Excel 一併延伸驗證及格式範圍。
                insertion = first + capacity - 1
                sheet.api.Rows(f"{insertion}:{insertion + extra - 1}").Insert(Shift=-4121, CopyOrigin=0)
            last = first + len(parts) - 1
            sheet.name = re.sub(r"[\\/*?:\[\]]", "_", project).strip("'")[:31].rstrip("'")
            sheet.range("A1").value = f"關鍵零件清單\n{project}  Critical Parts List & Issues Status"
            sheet.range(f"B{first}:B{last}").number_format = "@"
            sheet.range(f"D{first}:F{last}").api.WrapText = True
            sheet.range(f"A{first}:I{last}").value = _excel_text_rows(
                [index, part.number or None, None, part.name or None,
                 part.finish or None, part.process or None,
                 part.color or None, part.supplier or None, None]
                for index, part in enumerate(parts, 1)
            )
            _highlight_row_runs(
                sheet,
                {
                    "B": [index for index, part in enumerate(parts, first) if part.pending_number],
                    "H": [index for index, part in enumerate(parts, first) if part.pending_supplier],
                },
                color=0xD6E4FC,
            )
            _fit_rows_batch(sheet, first, last)
            photo_bounds = {}
            for part in parts:
                if part.has_picture_column:
                    lo, hi = photo_bounds.get(part.sheet, (part.row, part.row))
                    photo_bounds[part.sheet] = (min(lo, part.row), max(hi, part.row))
            picture_sources = {}
            for index, part in enumerate(parts, first):
                check_interrupt()
                if part.has_picture_column:
                    if part.sheet not in picture_sources:
                        paths = pictures.get(part.sheet, {})
                        shapes = {}
                        if not paths:
                            if wb_tp is None:
                                wb_tp = app.books.open(test_plan_path, update_links=False, read_only=True)
                            lo, hi = photo_bounds[part.sheet]
                            source_sht = wb_tp.sheets[part.sheet]
                            _, bounds = _row_geometry(source_sht, lo, hi)
                            shapes = _shape_rows(source_sht, bounds, lambda kind: kind in (13, 11, 6, 1), start=lo, end=hi)
                        picture_sources[part.sheet] = (paths, shapes)
                    paths, shapes = picture_sources[part.sheet]
                    if part.row in paths or part.row in shapes:
                        added, missing = _write_bom_row_images(app, sheet, sheet.range(f"C{index}"), part.row, paths, shapes)
                        total_img_ok += added
                        total_img_fail += missing
                step = index - first + 1
                if step % 5 == 0 or step == len(parts):
                    report_progress(step, len(parts) + 1, prefix="寫入關鍵零件清單", suffix="完成")
            check_interrupt()
            book.save()
            book.close()
            book = None
            if source_signature(test_plan_path) != analysis.signature:
                raise ValueError("Test Plan 在匯出期間有變動，請重新分析。")
            check_interrupt()
            while True:
                try:
                    os.rename(staged_file, destination)
                    break
                except FileExistsError:
                    destination = critical_output_path(test_plan_path, project)
        finally:
            close_excel(app, wb_tp, book, restore=("screen_updating", "alerts"))
            if image_directory:
                shutil.rmtree(image_directory, ignore_errors=True)
    if total_img_ok > 0 or total_img_fail > 0:
        lvl = "WARNING" if total_img_fail > 0 else "INFO"
        report_log(f"📊 圖片寫入總計：成功 {total_img_ok} 張，失敗 {total_img_fail} 張", level=lvl)
    report_log(f"已匯出 {len(parts)} 筆外觀件。")
    return str(destination)


def split_by_supplier_logic(test_plan_path=None):
    all_xlsx = excel_files(BASE_PATH, macro_enabled=False)

    split_candidates = [
        f
        for f in all_xlsx
        if "XXX" not in os.path.basename(f).upper()
        and "公版" not in os.path.basename(f)
    ]

    target_file = test_plan_path or select_target_file(split_candidates, "TEST PLAN", "Test Plan 檔案")
    if target_file == "CANCEL":
        return

    if not target_file:
        print(
            "\n❌ 找不到指定的 Test Plan 檔案！(請確認檔名含有 'Test Plan' 且不是公版)"
        )
        return

    print("\n" + "=" * 60)
    print(
        "⚠️ 提醒：拆分過程中，僅保留檔名開頭為「#」的共用分頁，以及該供應商有資料的分頁。"
    )
    print("⚠️ 其餘無關分頁 (包含 履歷、ChangeList 等) 將會被【全數刪除】。")
    print("💡 提示：作業期間隨時按下 [ESC] 鍵可強制中斷。")
    print("=" * 60 + "\n")
    if not CURRENT_UI_CALLBACK:
        time.sleep(1.5)

    app = xw.App(visible=False, add_book=False)

    set_excel_alerts(app, False)

    wb_source = None
    new_wb = None
    current_new_filepath = None
    aborted = False

    try:
        check_interrupt()
        # 第一階段：掃描結構與供應商清單
        wb_source = app.books.open(target_file, update_links=False)
        app.screen_updating = False
        app.calculation = "manual"

        data_sheets = [
            s
            for s in wb_source.sheets
            if not s.name.startswith("#")
            and s.name.casefold() != REVIEW_SHEET.casefold()
            and not any(k.upper() in s.name.upper() for k in EXCLUDE_SHEET_KEYWORDS)
        ]
        fixed_sheet_names = [s.name for s in wb_source.sheets if s.name.startswith("#")]

        if not data_sheets:
            raise ValueError("找不到有效的資料分頁。")

        sheet_meta = {}
        all_vendors = set()

        for ds in data_sheets:
            check_interrupt()
            for row, values in enumerate(ds.range("A1:BZ14").value, 1):
                vendor_col = next((
                    column for column, value in enumerate(values, 1)
                    if value and len(label := str(value).strip().upper()) <= 30
                    and any(key in label for key in ("VENDOR", "SUPPLIER", "供應商", "厂商"))
                ), None)
                if vendor_col:
                    break
            else:
                continue

            start = row + 1
            last = last_used_row(ds, (vendor_col, 3, 4, 5, 6, 7))
            sheet_meta[ds.name] = vendor_col, start, last
            if last >= start:
                for row, value in enumerate(read_column(ds, vendor_col, start, last), start):
                    if value and (vendor := str(value).strip()) and not _row_hidden(ds, row, include_text=True):
                        all_vendors.add(vendor)

        try:
            wb_source.close()
            wb_source = None
        except Exception:
            pass

        if not all_vendors:
            raise ValueError("找不到供應商。可能資料全被隱藏了。")

        sorted_vendors = sorted(all_vendors)
        src_filename = os.path.splitext(os.path.basename(target_file))[0]
        output_dir = planned_output("split", target_file)
        os.makedirs(output_dir, exist_ok=True)

        print(f"\n📊 總計發現 {len(sorted_vendors)} 個供應商，準備開始拆分...")

        # 第二階段：透過實體檔案複製後進行篩除
        used_filenames = set()
        succeeded_vendors = []
        failed_vendors = []
        for v_idx, vendor in enumerate(sorted_vendors):
            check_interrupt()
            print(f"\n🚀 ({v_idx+1}/{len(sorted_vendors)}) 處理供應商檔案: [{vendor}]")

            vendor_safe = re.sub(r'[\\/*?:"<>|\r\n\t]', "_", str(vendor))
            vendor_safe = re.sub(r'_+', "_", vendor_safe).strip("_ ")
            if not vendor_safe:
                vendor_safe = "Unnamed_Vendor"

            # 避免路徑過長或不同供應商清理後撞名覆蓋，保證檔名唯一
            if len(vendor_safe) > 30:
                vendor_safe = f"{vendor_safe[:30]}_{v_idx}"
            candidate_key = vendor_safe.casefold()
            if candidate_key in used_filenames:
                vendor_safe = f"{vendor_safe[:26]}_{v_idx}"
                candidate_key = vendor_safe.casefold()
            used_filenames.add(candidate_key)

            new_filepath = os.path.join(
                output_dir,
                f"{src_filename}_{vendor_safe}.xlsx",
            )

            try:
                check_interrupt()
                shutil.copy(target_file, new_filepath)
                current_new_filepath = new_filepath
                new_wb = app.books.open(new_filepath, update_links=False)
                # Excel COM 禁止在沒有任何開啟活頁簿時設定 Application.Calculation
                app.calculation = "manual"

                sheets_to_keep = list(fixed_sheet_names)

                for sheet_name, meta in sheet_meta.items():
                    check_interrupt()
                    try:
                        ws_new = new_wb.sheets[sheet_name]
                    except Exception:
                        continue

                    vendor_col, data_start_row, last_r = meta

                    has_vendor_data = False
                    if last_r >= data_start_row:
                        # ── Step 1：預掃描，分類列 (效能優化：批次讀取與延遲判斷)
                        vendor_rows = set()
                        rows_to_delete = set()

                        cv_values = read_column(ws_new, vendor_col, data_start_row, last_r)

                        for idx, cv in enumerate(cv_values):
                            check_interrupt()
                            r_scan = data_start_row + idx
                            cv_str = str(cv).strip() if cv else ""

                            if cv_str == vendor and not _row_hidden(ws_new, r_scan, include_text=True):
                                vendor_rows.add(r_scan)
                                has_vendor_data = True
                            else:
                                rows_to_delete.add(r_scan)

                        # ── Step 2：掃描所有 shapes，建立對照表 (效能優化：預先批次讀取 row_bounds)
                        _, bounds = _row_geometry(ws_new, data_start_row, last_r)
                        row_to_shapes = _shape_rows(
                            ws_new, bounds, lambda kind: kind != 17, start=data_start_row, end=last_r
                        )

                        # ── Step 3：設所有 tracked shapes 為 Placement=3
                        for shp_list in row_to_shapes.values():
                            for shp_obj in shp_list:
                                try:
                                    shp_obj.api.Placement = 3  # xlFreeFloating
                                except Exception:
                                    pass

                        # ── Step 4：手動刪除「刪除列」的 shapes
                        for matched_row, shp_list in row_to_shapes.items():
                            if matched_row in rows_to_delete:
                                for shp_obj in shp_list:
                                    try:
                                        shp_obj.delete()
                                    except Exception as de:
                                        logging.debug(f"刪除列 {matched_row} 圖片失敗: {de}")

                        # ── Step 5：刪除非供應商列並保留實際成功刪除的列號
                        check_interrupt()
                        deleted_rows = batch_delete_rows(ws_new, sorted(rows_to_delete))
                        if len(deleted_rows) != len(rows_to_delete):
                            raise RuntimeError(
                                f"分頁 [{ws_new.name}] 刪除列不完整（預計 {len(rows_to_delete)} 列，實際 {len(deleted_rows)} 列）"
                            )

                        overall_progress = (v_idx + 1) / len(sorted_vendors)
                        report_progress(int(overall_progress * 1000), 1000, prefix=f"  整體進度 [{ws_new.name}]:", suffix="完成")

                        # ── Step 6：預快取 1..29 欄水平座標後精確重定位存活圖片
                        col_bounds = []
                        if any(orig_row in row_to_shapes for orig_row in vendor_rows):
                            for col_check in range(1, 30):
                                cell_chk = ws_new.cells(1, col_check)
                                c_l = cell_chk.left
                                col_bounds.append((col_check, c_l, c_l + cell_chk.width))

                        for orig_row in sorted(vendor_rows):
                            check_interrupt()
                            if orig_row not in row_to_shapes:
                                continue
                            new_row = orig_row - bisect_left(deleted_rows, orig_row)

                            for shp_obj in row_to_shapes[orig_row]:
                                try:
                                    shp_left_mid = shp_obj.left + shp_obj.width / 2
                                    target_col = next(
                                        (col_idx for col_idx, c_l, c_r in col_bounds if c_l <= shp_left_mid < c_r),
                                        2,
                                    )
                                    target_cell = ws_new.cells(new_row, target_col)
                                    resize_and_center_picture(shp_obj, target_cell, placement=1)
                                except Exception as re_e:
                                    logging.warning(f"[{vendor}] 圖片重定位失敗 (row{orig_row}→{new_row}): {re_e}")

                    if has_vendor_data:
                        sheets_to_keep.append(ws_new.name)

                # 刪除其他不相干的 sheet
                sheet_names_to_delete = [s.name for s in new_wb.sheets if s.name not in sheets_to_keep]
                for s_keep in sheets_to_keep:
                    try: new_wb.sheets[s_keep].api.Visible = -1
                    except Exception: pass

                for s_name in sheet_names_to_delete:
                    try:
                        new_wb.sheets[s_name].delete()
                    except Exception as e:
                        raise RuntimeError(f"刪除無關分頁 [{s_name}] 失敗: {e}") from e

                check_interrupt()
                app.calculation = "automatic"
                new_wb.save()
                new_wb.close()
                new_wb = None
                current_new_filepath = None
                succeeded_vendors.append(vendor)
            except KeyboardInterrupt:
                raise
            except Exception as e:
                log_error(f"處理供應商檔案 [{vendor}] 失敗: {e}")
                if new_wb is not None:
                    try:
                        new_wb.close()
                    except Exception:
                        pass
                    new_wb = None
                _remove_partial_output(current_new_filepath)
                current_new_filepath = None
                failed_vendors.append((vendor, str(e)))

        if not succeeded_vendors:
            detail = "；".join(f"{v}: {err}" for v, err in failed_vendors)
            raise RuntimeError(f"所有供應商（{len(failed_vendors)} 家）拆分均失敗：{detail}")
        if failed_vendors:
            failed_names = "、".join(v for v, _ in failed_vendors)
            raise RuntimeError(
                f"部分供應商拆分失敗（成功 {len(succeeded_vendors)} 家，失敗 {len(failed_vendors)} 家：{failed_names}）；"
                f"已產出的檔案位於：{output_dir}"
            )

        print(f"\n\n🎉 拆分全數成功！檔案已儲存至: {output_dir}")
        return output_dir

    except KeyboardInterrupt:
        aborted = True
        print("\n🛑 偵測到中斷指令，已強制終止作業！")
        raise
    except Exception as e:
        log_error(f"拆分過程中發生未預期錯誤: {e}")
        if CURRENT_UI_CALLBACK:
            raise
    finally:
        close_excel(app, new_wb, wb_source, restore=("screen_updating", "calculation", "alerts"))
        if aborted:
            _remove_partial_output(current_new_filepath)


def generate_test_grouping_logic(test_plan_path=None):
    """功能 3: Test plan零件測項自動分組"""
    all_xlsx = excel_files(BASE_PATH)

    candidates = [
        f
        for f in all_xlsx
        if "TEST PLAN" in os.path.basename(f).upper()
        and "HDT XXX" not in os.path.basename(f).upper()
        and "公版" not in os.path.basename(f)
    ]
    target_file = test_plan_path or select_target_file(candidates, "TEST PLAN", "Test Plan 檔案")
    if target_file == "CANCEL":
        return

    if not target_file:
        raise ValueError("找不到指定的 Test Plan 檔案！(請確認檔名含有 'Test Plan' 且非公版)")

    print("\n" + "=" * 60)
    print("💡 提示：正在分析測項分組中。作業期間隨時按下 [ESC] 鍵可強制中斷。")
    print("=" * 60 + "\n")
    if not CURRENT_UI_CALLBACK:
        time.sleep(1.0)

    app = xw.App(visible=False, add_book=False)
    set_excel_alerts(app, False)
    wb = None

    try:
        wb = app.books.open(target_file, update_links=False)

        # 清理定義名稱，防止複製分頁時彈窗
        clean_defined_names(wb)

        app.screen_updating = False
        app.calculation = "manual"

        # 1. 識別樣板工作表
        preferred = "測試項目列表 (all items)"
        template_sheet_name = _find_template(
            [sheet.name for sheet in wb.sheets], preferred,
            lambda name: _test_item_sheet_name(name) or "all items" in name.lower(),
        )
        if not template_sheet_name:
            raise ValueError(f"找不到樣板分頁「{preferred}」！")
        sht_template = wb.sheets[template_sheet_name]

        # 2. 定位資料工作表 (多工作表支援)
        exclude_keywords = EXCLUDE_SHEET_KEYWORDS + ["測試項目列表", "歷史", "GROUP", "分組", "PATTERN"]
        data_sheets = []
        for sht in wb.sheets:
            if sht.name.startswith("#"):
                continue
            # 排除隱藏與極度隱藏的輔存分頁
            try:
                if sht.api.Visible != -1:  # -1 表示 xlSheetVisible
                    continue
            except Exception as e:
                logging.debug(f"讀取工作表 {sht.name} 可見度失敗: {e}")
            if sht.name.casefold() == REVIEW_SHEET.casefold() or any(k.upper() in sht.name.upper() for k in exclude_keywords):
                continue
            data_sheets.append(sht)

        if not data_sheets:
            raise ValueError("找不到任何有效的資料工作表。")

        # 3. 讀取樣板的測項列並透過 TestItemMatcher 建立索引
        matcher = _index_test_items(sht_template, max(last_used_row(sht_template, (2, 3, 4)), 300))
        all_valid_template_rows = matcher.all_valid_rows

        # 4. 掃描每個工作表的標頭結構與欄位對應關係
        sheet_configs = {}
        group_columns = {
            "PN": BOM_HEADER_KEYWORDS["PN"],
            "DRAWING": BOM_HEADER_KEYWORDS["DRAWING"],
            "GROUP": ("分組", "GROUP", "分類", "測項分組"),
        }
        for ds in data_sheets:
            check_interrupt()
            header_rows = ds.range("A1:BZ39").value
            for header_row, values in enumerate(header_rows, 1):
                columns = _header_columns(values, group_columns)
                if "PN" in columns:
                    break
            else:
                continue

            col_pn = columns["PN"]
            col_drawing = columns.get("DRAWING")
            col_group = columns.get("GROUP")
            part_columns = {col_pn, col_drawing, col_group}
            max_scan_header = min(max(ds.used_range.last_cell.column, 80), 300)
            raw_header_scan = ds.range((header_row, 1), (header_row, max_scan_header)).value
            last_non_empty_col = 1
            for _ci, _cv in enumerate(raw_header_scan):
                if _cv is not None:
                    last_non_empty_col = _ci + 1
            max_c = max(last_non_empty_col, 80)
            header_vals = raw_header_scan[:max_c]

            raw_header_code_scan = []
            if header_row > 1:
                raw_header_code_scan = ds.range((header_row - 1, 1), (header_row - 1, max_c)).value

            col_to_template_row = {}

            # [Update] 只允許「code_above 有值」的欄位才能被對應到測試樣板
            # 這樣可以避免零件資訊欄 (如 Color、Drawing No.) 被誤判為測試項目
            cols_with_code_above = {i for i, code in enumerate(raw_header_code_scan, 1) if code and str(code).strip()}

            for idx, val in enumerate(header_vals):
                if not val:
                    continue
                col_idx = idx + 1
                if col_idx in part_columns:
                    continue

                # [Update] 若 code_above 列有值，則只允許有明確代碼的欄位進入映射
                # 若整份表格完全沒有 code_above (罕見格式)，則改為只允許 col_pn 之後的欄位
                if cols_with_code_above:
                    if col_idx not in cols_with_code_above:
                        continue
                elif col_pn and col_idx <= col_pn:
                    # 退化模式：排除零件資訊區左側的所有欄位
                    continue

                val_str = str(val).lstrip('*').strip()
                code_val = ""
                if raw_header_code_scan and len(raw_header_code_scan) > idx:
                    c_tmp = raw_header_code_scan[idx]
                    if c_tmp:
                        code_val = str(c_tmp).strip()

                matched_row = matcher.match_item(test_str=val_str, id_str=code_val)

                if matched_row is not None:
                    col_to_template_row[col_idx] = matched_row
                    logging.debug(f"測項欄 {col_idx} [{val_str}] => 樣板 row {matched_row}")
                else:
                    logging.warning(f"測項欄 {col_idx} [{val_str}] => 無法比對到樣板，將被忽略")

            sheet_configs[ds.name] = {
                "header_row": header_row,
                "col_pn": col_pn,
                "col_drawing": col_drawing,
                "col_group": col_group,
                "col_to_template_row": col_to_template_row
            }

        if not sheet_configs:
            raise ValueError("找不到任何包含料號標頭的資料工作表，已取消分組並保留原檔案。")

        groups = {}
        for s_name, config in sheet_configs.items():
            ds = wb.sheets[s_name]
            col_pn, col_drawing, col_group = (config[key] for key in ("col_pn", "col_drawing", "col_group"))
            last_row = last_used_row(ds, [column for column in (col_pn, col_drawing, col_group) if column])

            h_row = config["header_row"]
            num_data_rows = last_row - h_row
            if num_data_rows <= 0:
                continue
            if not config["col_to_template_row"]:
                continue

            # 效能極限優化：先一次性以 2D Array 讀入整片資料，在記憶體中快速剪枝空值
            max_scan_col = max(col_pn, col_drawing or 1, *config["col_to_template_row"])
            data_block = ds.range((h_row + 1, 1), (last_row, max_scan_col)).value
            if num_data_rows == 1:
                data_block = [data_block]
            elif not isinstance(data_block, list):
                data_block = [[data_block]]

            for offset, r_data in enumerate(data_block):
                check_interrupt()
                r = h_row + 1 + offset
                if not isinstance(r_data, list):
                    r_data = [r_data]

                active_template_rows = set()
                for col_idx, template_row_num in config["col_to_template_row"].items():
                    c_0 = col_idx - 1
                    raw_v = r_data[c_0] if c_0 < len(r_data) else None
                    if raw_v is None:
                        continue
                    v_str = str(raw_v).strip()
                    if not v_str or v_str.upper() in NO_TEST_KEYWORDS:
                        continue

                    # 僅對真正有文字或標記的儲存格，呼叫 get_clean_text 檢查是否有刪除線
                    val = get_clean_text(ds.cells(r, col_idx), value=raw_v)
                    if val and val.upper().strip() not in NO_TEST_KEYWORDS:
                        active_template_rows.add(template_row_num)

                if active_template_rows:
                    pattern_key = tuple(sorted(active_template_rows))
                    groups.setdefault(pattern_key, []).append({
                        "sheet_name": s_name,
                        "row_idx": r,
                        "pn": get_clean_text(ds.cells(r, col_pn), value=r_data[col_pn - 1]),
                        "drawing": get_clean_text(ds.cells(r, col_drawing), value=r_data[col_drawing - 1]) if col_drawing else "",
                    })

        if not groups:
            raise ValueError("未比對到任何有效的零件測項分組，已取消分組並未產出分組檔案。")

        # 產出新分組前，清除舊的 Group 分頁以避免重複
        for sht in [sheet for sheet in wb.sheets if re.match(r'^Group[_ ]\d+$', sheet.name, re.IGNORECASE)]:
            try:
                sht.delete()
            except Exception:
                pass

        group_idx = 1
        # 改以料件在表單中出現的先後順序 (row_idx) 來決定 Group 的排序，而非測項代碼
        for pattern in sorted(groups.keys(), key=lambda x: min(item["row_idx"] for item in groups[x])):
            items = groups[pattern]
            check_interrupt()

            group_name = f"Group {group_idx}"

            new_sht = _copy_test_group(wb, sht_template, group_idx, all_valid_template_rows, pattern)

            # 寫入 TextBox 1：去重零件圖號 / 料號對照表
            text_lines = ["【零件圖號 / 料號對照表】"]
            seen_pairs = set()
            for it in items:
                draw = it.get("drawing", "")
                pn = it.get("pn", "")
                pair = (draw, pn)
                if pair not in seen_pairs:
                    seen_pairs.add(pair)
                    text_lines.append(f"{draw} / {pn}")
            tb_content = "\n".join(text_lines)
            write_to_textbox(new_sht, tb_content)

            # 寫回顏色分頁零件列的 M 欄 (測項分組) 並加入超連結
            for it in items:
                check_interrupt()
                try:
                    col_group = sheet_configs[it["sheet_name"]]["col_group"]
                    if not col_group:
                        continue
                    ds_member = wb.sheets[it["sheet_name"]]
                    r_idx = it["row_idx"]

                    col_letter = xw.utils.col_name(col_group)
                    cell = ds_member.range(f"{col_letter}{r_idx}")

                    cell.value = group_name
                    add_sheet_hyperlink(cell, group_name)
                except Exception as we:
                    logging.warning(f"寫回分組標籤失敗 (Sheet: {it['sheet_name']}, Row: {it['row_idx']}): {we}")

            group_idx += 1
            report_progress(group_idx - 1, len(groups), prefix="  分組進度:", suffix="完成")

        app.calculation = "automatic"

        new_file_path = planned_output("group", target_file)

        wb.save(new_file_path)
        print(f"\n🎉 任務完成！共生成 {group_idx - 1} 個零件測項分組分頁。")
        print(f"📂 檔案已另存至: {new_file_path}")
        return new_file_path

    except KeyboardInterrupt:
        print("\n🛑 偵測到 ESC 鍵，已強制中斷作業並返回主選單！")
        raise
    except Exception as e:
        log_error(f"零件測項自動分組失敗: {e}")
        if CURRENT_UI_CALLBACK:
            raise
    finally:
        close_excel(app, wb, restore=("screen_updating", "calculation", "alerts"))


def dws_to_test_plan_logic(dws_file_path=None, tp_file_path=None):
    """新功能：DWS轉Test Plan，解析DWS產出Group分頁並寫入超連結 [New]"""
    xlsx_files = excel_files(BASE_PATH)

    dws_path = dws_file_path or select_target_file(xlsx_files, "DWS", "DWS檔案")
    if not dws_path or dws_path == "CANCEL":
        return
    tp_path = tp_file_path or select_target_file(xlsx_files, "Test Plan", "接收寫入的Test Plan檔案")
    if not tp_path or tp_path == "CANCEL":
        return

    report_log(f"選取的 DWS 檔案: {dws_path}")
    report_log(f"選取的 Test Plan 檔案: {tp_path}")

    app = None
    wb_dws = None
    wb_tp = None

    try:
        report_log("正在啟動 Excel 應用程式...")
        report_progress(5, 100, prefix="啟動 Excel")
        app = xw.App(visible=False, add_book=False)
        set_excel_alerts(app, False)
        app.screen_updating = False

        check_interrupt()

        report_log("正在開啟檔案...")
        wb_dws = app.books.open(dws_path, update_links=False)
        wb_tp = app.books.open(tp_path, update_links=False)

        # 1. 解析 Test Plan 的測試項目列表
        template_sheet = None
        for sht in wb_tp.sheets:
            if "測試項目列表" in sht.name or "TEST ITEM" in sht.name.upper():
                template_sheet = sht
                break

        if not template_sheet:
            raise ValueError("找不到「測試項目列表」分頁，請確認 Test Plan 格式！")

        report_progress(10, 100, prefix="解析 Test Plan 測試項目列表")
        max_r = template_sheet.used_range.last_cell.row
        MAX_ROWS_LIMIT = 2000
        if max_r > MAX_ROWS_LIMIT:
            report_log(f"⚠️ [警告] 樣板資料列數 ({max_r}) 超過安全上限 {MAX_ROWS_LIMIT}，將截斷處理。")
            max_r = MAX_ROWS_LIMIT

        matcher = _index_test_items(template_sheet, max_r)
        all_valid_template_rows = matcher.all_valid_rows

        check_interrupt()

        # 2. 掃描 DWS 分頁
        report_progress(20, 100, prefix="掃描 DWS 檔案提取測項")
        dws_part_tests = {} # { part_name: set(row_nums) }

        for sht in wb_dws.sheets:
            check_interrupt()
            # 視視屬於特定專案、封面、历史分頁的視此選項的選項
            if any(ex in sht.name.lower() for ex in ["cover", "index", "履歷", "history", "version", "callout", "cosmetic", "limit sample", "design spec", "background"]):
                continue

            # 尋找標題列 - 分別找 Part name 與 Test Item，允許不在同一列 [Update]
            raw_data = sht.range("A1:Z10").value
            col_part = -1
            col_test = -1
            col_id = -1
            row_part = -1  # 找到 Part name 的列號 [New]
            row_test = -1  # 找到 Test Item 的列號 [New]

            if not raw_data: continue

            for r_idx, row_vals in enumerate(raw_data):
                if not row_vals: continue
                for c_idx, val in enumerate(row_vals):
                    if val is None: continue
                    s_val = str(val).lower().strip()
                    if "part name" in s_val and not s_val.endswith(":"):
                        col_part = c_idx
                        row_part = r_idx
                    if "test item" in s_val:
                        col_test = c_idx
                        row_test = r_idx
                    if "test id" in s_val or "測試碼id" in s_val:
                        col_id = c_idx

            if col_part == -1 or col_test == -1:
                continue

            # 資料起始列：從兩個標題行中較大者 + 1 + 剩餘可能有空白分隔列中找到第一個有資料的列 [New]
            header_last_row = max(row_part, row_test)
            data_start_row = header_last_row + 2  # 1-indexed row in Excel

            report_log(f"  > 掃描 DWS 分頁: {sht.name} (Part在C{col_part+1}, Test Item在C{col_test+1}, 資料從第{data_start_row}列開始)")

            # 從標題下一列開始往下掃
            max_dws_row = sht.used_range.last_cell.row
            MAX_DWS_LIMIT = 2000
            if max_dws_row > MAX_DWS_LIMIT:
                report_log(f"⚠️ [警告] DWS 資料列數 ({max_dws_row}) 超過安全上限 {MAX_DWS_LIMIT}，將截斷處理。")
                max_dws_row = MAX_DWS_LIMIT
            if data_start_row > max_dws_row: continue

            part_vals = read_column(sht, col_part + 1, data_start_row, max_dws_row)
            test_vals = read_column(sht, col_test + 1, data_start_row, max_dws_row)
            id_vals = read_column(sht, col_id + 1, data_start_row, max_dws_row) if col_id != -1 else []

            current_part = None
            for idx in range(len(part_vals)):
                p_val = part_vals[idx]
                if p_val and str(p_val).strip():
                    current_part = str(p_val).strip()
                    dws_part_tests.setdefault(current_part, set())

                t_val = test_vals[idx]
                i_val = id_vals[idx] if idx < len(id_vals) else None

                if current_part and (t_val or i_val):
                    t_str = str(t_val).strip() if t_val else ""
                    i_str = str(i_val).strip() if i_val else ""
                    if not t_str and not i_str:
                        continue

                    # 透過 TestItemMatcher 多階演算法比對
                    matched_row = matcher.match_item(test_str=t_str, id_str=i_str)
                    if matched_row and matcher.last_match_info.get("type") == "EN_FUZZY":
                        ratio = matcher.last_match_info.get("ratio", 0.0)
                        report_log(f"    [英文模糊] {t_str!r} => row {matched_row} (ratio={ratio:.2f})")

                    if matched_row:
                        dws_part_tests[current_part].add(matched_row)
                    else:
                        report_log(f"    [未匹配] Part={current_part!r}, Test Item={t_str!r}")

            check_interrupt()

        report_log(f"成功提取 {len(dws_part_tests)} 個零件的測項")

        # 3. 測項群組化
        report_progress(50, 100, prefix="測項群組化處理")
        groups = {} # { frozenset(rows): [part1, part2] }
        for part, tests in dws_part_tests.items():
            if not tests: continue
            groups.setdefault(frozenset(tests), []).append(part)

        if not groups:
            raise ValueError("未在 DWS 檔案中比對到任何有效的零件測項，已取消產出並保留原檔案。")

        # 4. 生成 Group 分頁
        report_progress(60, 100, prefix="產出 Test Plan Group 分頁")

        # 先刪除既有的 Group 分頁（使用快照避免邊迭代邊刪漏刪）
        for sht in [s for s in wb_tp.sheets if re.match(r'^Group[_ ]\d+$', s.name, re.I)]:
            try: sht.delete()
            except Exception: pass

        group_mapping = {} # { part_name: "Group 1" }
        group_idx = 1
        for k_tests, parts in groups.items():
            check_interrupt()
            group_name = f"Group {group_idx}"
            report_log(f"  > 建立 {group_name}，包含零件: {', '.join(parts)}")
            for p in parts:
                group_mapping[p.lower()] = group_name

            new_sht = _copy_test_group(wb_tp, template_sheet, group_idx, all_valid_template_rows, k_tests)
            tb_lines = ["【零件名稱對照表】", *parts]
            write_to_textbox(new_sht, "\n".join(tb_lines))
            group_idx += 1

        # 5. 寫回超連結
        report_progress(80, 100, prefix="寫入超連結至 BOM")
        sorted_parts = sorted(group_mapping, key=len, reverse=True)
        dws_exclude = EXCLUDE_SHEET_KEYWORDS + ["Group", "測試項目列表", "歷史", "變更"]
        for sht in wb_tp.sheets:
            check_interrupt()
            try:
                if sht.api.Visible != -1:
                    continue
            except Exception:
                pass
            if sht.name.startswith("#") or sht.name.casefold() == REVIEW_SHEET.casefold() or any(ex.upper() in sht.name.upper() for ex in dws_exclude):
                continue

            # 尋找 Part Name 和 測項分頁
            raw_data = sht.range("A1:Z20").value
            if not raw_data: continue

            col_part = -1
            col_link = -1
            header_row = -1

            for r, row_vals in enumerate(raw_data):
                col_part = -1
                col_link = -1
                if not row_vals: continue
                for c, val in enumerate(row_vals):
                    s_val = str(val).lower().strip() if val else ""
                    if "part name" in s_val or "料件名稱" in s_val:
                        col_part = c
                    elif "測項分頁" in s_val or "測試分頁" in s_val or "表面測試對照" in s_val:
                        col_link = c
                if col_part != -1 and col_link != -1:
                    header_row = r
                    break

            if col_part != -1 and col_link != -1:
                max_r = sht.used_range.last_cell.row
                if max_r < header_row + 2:
                    continue
                part_vals = read_column(sht, col_part + 1, header_row + 2, max_r)

                for idx, p_val in enumerate(part_vals):
                    check_interrupt()
                    if not p_val: continue
                    p_str = str(p_val).strip().lower()

                    matched_group = None
                    # 第一優先：精確相等比對
                    if p_str in group_mapping:
                        matched_group = group_mapping[p_str]
                    elif len(p_str) >= 2:
                        # 第二優先：按零件名稱長度由長到短排序進行包含比對，避免短字串搶先誤配
                        for g_part in sorted_parts:
                            if len(g_part) >= 2 and (g_part in p_str or p_str in g_part):
                                matched_group = group_mapping[g_part]
                                break

                    if matched_group:
                        cell = sht.range((header_row+2+idx, col_link+1))
                        cell.value = matched_group
                        add_sheet_hyperlink(cell, matched_group)

        report_progress(90, 100, prefix="儲存檔案")
        dir_name = os.path.dirname(tp_path)
        ext = os.path.splitext(tp_path)[1]
        new_filepath = planned_output("dws", tp_path)

        try:
            wb_tp.save(new_filepath)
        except Exception as e:
            report_log(f"儲存失敗，請確認檔案是否被佔用: {e}")
            new_filepath = os.path.join(dir_name, f"轉換結果_{int(time.time())}{ext}")
            wb_tp.save(new_filepath)
            report_log(f"已改存為: {new_filepath}")

        report_progress(100, 100, prefix="處理完成")
        report_log(f"\n✅ DWS 轉換 Test Plan 完成！\n檔案已儲存至: {new_filepath}")
        return new_filepath

    except KeyboardInterrupt:
        print("\n🛑 偵測到中斷指令，已強制終止作業（未產生半成品檔案）！")
        raise
    except Exception as e:
        log_error(f"DWS 轉 Test Plan 發生錯誤: {e}")
        if CURRENT_UI_CALLBACK:
            raise
    finally:
        close_excel(app, wb_dws, wb_tp, restore=("display_alerts", "screen_updating", "calculation"))


def display_menu(options, idx):
    """防閃爍渲染邏輯，僅在畫面更新時重繪"""
    os.system("cls" if os.name == "nt" else "clear")
    print("=" * 60)
    print(f"      {APP_NAME} (Version {APP_VERSION})")
    print("=" * 60)
    print("  使用 [↑/↓] 方向鍵移動，[Enter] 執行，[ESC] 退出程式")
    print("-" * 60)
    for i, opt in enumerate(options):
        if i == idx:
            print(f"  👉 \033[1;36m[{opt}]\033[0m")
        else:
            print(f"      {opt}")
    print("-" * 60)


def main_menu():
    tasks = {
        "BOM 轉 Test Plan": bom_to_test_plan_logic,
        "清理 Excel 定義名稱": clean_defined_names_logic,
        "供應商自動拆分工具": split_by_supplier_logic,
        "Test plan零件測項自動分組": generate_test_grouping_logic,
        "DWS 轉 Test Plan": dws_to_test_plan_logic,
    }
    options = [*tasks, "退出程式"]
    idx = 0
    display_menu(options, idx)
    while True:
        if msvcrt:
            key = msvcrt.getch()
            if key == b"\xe0":
                offset = {b"H": -1, b"P": 1}.get(msvcrt.getch())
                if offset:
                    idx = (idx + offset) % len(options)
                    display_menu(options, idx)
                continue
            if key in (b"0", b"\x1b") or (key == b"\r" and idx == len(tasks)):
                break
            if key != b"\r":
                continue
            task = tasks[options[idx]]
        else:
            print("\n無法載入方向鍵選單，請直接輸入數字:")
            for i, option in enumerate(options, 1):
                print(f"[{i}] {option}")
            answer = input("請選擇: ")
            if answer in ("0", str(len(options))):
                break
            task = next((task for i, task in enumerate(tasks.values(), 1) if str(i) == answer), None)
            if not task:
                continue
        task()
        if msvcrt:
            print("\n按任意鍵返回選單...")
            msvcrt.getch()
        else:
            input("\n按 Enter 返回選單...")
        display_menu(options, idx)


if __name__ == "__main__":
    main_menu()
