import os
import sys
import threading
import time
import traceback
import ctypes
import ctypes.wintypes
from pathlib import Path
import winreg
import webview
from webview.dom import _dnd_state
import codecs
import json

from ce_config import APP_NAME, APP_VERSION, LOG_DIRECTORY, MUTEX_NAME

# Redirect stdout and stderr to a log file with UTF-8 encoding and broadcast to UI drawer
log_path = os.path.join(LOG_DIRECTORY, "session.log")
class UTF8Logger:
    def __init__(self, filepath):
        try:
            os.makedirs(os.path.dirname(filepath), exist_ok=True)
            self.log_file = codecs.open(filepath, 'w', encoding='utf-8', errors='replace')
        except OSError:
            self.log_file = None
        self.queue = []
        self.lock = threading.Lock()
        self.window = None

    def write(self, msg):
        with self.lock:
            if self.log_file:
                self.log_file.write(msg)
                self.log_file.flush()
            if msg:
                self.queue.append(msg)

    def flush(self):
        with self.lock:
            if self.log_file:
                self.log_file.flush()

    def isatty(self):
        return False

    def get_pending_logs(self):
        with self.lock:
            if not self.queue:
                return []
            logs = self.queue
            self.queue = []
            return logs

logger_instance = UTF8Logger(log_path)
sys.stdout = logger_instance
sys.stderr = sys.stdout

# 匯入業務邏輯與全域變數
from ce_excel import excel_files
from ce_mail import MailDataManager, OutlookService, SettingsStore
import ce_toolbox


_TASKS = {
    "run_bom_conversion": (
        "bom_to_test_plan_logic", "BOM 轉換 Test Plan 完成！產出",
        {"bom_path": "bom_path", "test_plan_path": "tpl_path", "project_code": "pcode"},
        {"bom_path": "BOM"},
    ),
    "run_supplier_split": (
        "split_by_supplier_logic", "供應商自動拆分完成！儲存至",
        {"test_plan_path": "plan_path"}, {"plan_path": "Test Plan"},
    ),
    "run_test_grouping": (
        "generate_test_grouping_logic", "測項零件自動分組完成！產出",
        {"test_plan_path": "plan_path"}, {"plan_path": "Test Plan"},
    ),
    "run_critical_parts": (
        "critical_parts_logic", "關鍵零件清單已建立。",
        {"test_plan_path": "plan_path", "template_path": "critical_tpl_path", "project_code": "pcode",
         "selected": "selected", "inspected_signature": "critical_signature"},
        {"plan_path": "Test Plan"},
    ),
    "run_name_cleaning": (
        "clean_defined_names_logic", "Excel 定義名稱清理完成！檔案",
        {"test_plan_path": "plan_path"}, {"plan_path": "Test Plan"},
    ),
    "run_dws_conversion": (
        "dws_to_test_plan_logic", "DWS 轉換 Test Plan 完成！產出",
        {"dws_file_path": "dws_path", "tp_file_path": "tp_path"},
        {"dws_path": "DWS", "tp_path": "Test Plan"},
    ),
}

_OUTPUT_RULES = {
    "run_bom_conversion": ("bom", "bom_path"),
    "run_dws_conversion": ("dws", "tp_path"),
    "run_supplier_split": ("split", "plan_path"),
    "run_test_grouping": ("group", "plan_path"),
    "run_critical_parts": ("critical", "plan_path"),
    "run_name_cleaning": ("clean", "plan_path"),
}


class Api:
    def __init__(self, window):
        self.window = window
        self._task_lock = threading.Lock()
        self._active_thread = None
        self.mail_dm = MailDataManager()
        self.settings_store = SettingsStore()
        logger_instance.window = window
        self._start_log_flusher()

    def _get_settings_store(self):
        store = getattr(self, "settings_store", None)
        if store is None:
            store = SettingsStore()
            self.settings_store = store
        return store

    def app_version(self):
        return APP_VERSION

    def settings_get(self):
        return self._get_settings_store().get()

    def settings_save(self, patch):
        return self._get_settings_store().update(patch if isinstance(patch, dict) else {})

    def _start_log_flusher(self):
        """背景定時將累積的日誌批次推播給前端抽屜 (每 60ms 節流)"""
        def flush_worker():
            while True:
                time.sleep(0.06)
                logs = logger_instance.get_pending_logs()
                if logs and self.window:
                    combined = "".join(logs)
                    try:
                        js_data = json.dumps(combined)
                        self.window.evaluate_js(f"if(window.appendLogsBatch) window.appendLogsBatch({js_data});")
                    except Exception:
                        pass
        threading.Thread(target=flush_worker, daemon=True).start()

    def _get_base_path(self):
        return ce_toolbox.BASE_PATH

    def open_output_folder(self, folder_or_file):
        """在 Windows 檔案總管中開啟或選取指定資料夾/檔案"""
        try:
            folder_or_file = folder_or_file or self._get_base_path()
            if not os.path.exists(folder_or_file):
                return False
            if os.path.isfile(folder_or_file):
                folder = os.path.dirname(folder_or_file)
            else:
                folder = folder_or_file
            os.startfile(folder)
            return True
        except Exception as e:
            print(f"開啟目錄失敗: {e}")
            return False

    def open_user_manual(self):
        """使用系統預設瀏覽器開啟單檔離線 HTML 使用說明書。"""
        filename = "Partvera_使用說明書.html"
        candidates = [
            os.path.join(self._get_base_path(), filename),
            os.path.join(getattr(sys, "_MEIPASS", self._get_base_path()), filename),
        ]
        for path in candidates:
            if path and os.path.isfile(path):
                try:
                    os.startfile(os.path.abspath(path))
                    return {"success": True, "path": os.path.abspath(path)}
                except Exception as exc:
                    return {"success": False, "message": f"無法開啟使用說明書：{exc}"}
        return {"success": False, "message": f"找不到使用說明書檔案（{filename}）。"}

    def inspect_file(self, file_path):
        """在 150ms 內極速預檢 Excel 檔案健康度 (工作表數、大小、名稱清單)"""
        if not file_path or not os.path.exists(file_path):
            return {"valid": False, "error": "檔案不存在"}
        try:
            file_size_bytes = os.path.getsize(file_path)
            size_str = f"{file_size_bytes / (1024*1024):.2f} MB" if file_size_bytes > 1024*1024 else f"{file_size_bytes / 1024:.1f} KB"
            sheets = []

            # 優先以 zipfile 讀取 xl/workbook.xml 取得 sheet 名稱 (最快且不消耗記憶體，<30ms)
            import zipfile
            import xml.etree.ElementTree as ET
            if zipfile.is_zipfile(file_path):
                try:
                    with zipfile.ZipFile(file_path, 'r') as zf:
                        if 'xl/workbook.xml' in zf.namelist():
                            tree = ET.fromstring(zf.read('xl/workbook.xml'))
                            for sheet in tree.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet'):
                                name = sheet.attrib.get('name')
                                if name:
                                    sheets.append(name)
                except Exception:
                    pass

            if not sheets:
                from openpyxl import load_workbook
                wb = load_workbook(file_path, read_only=True)
                sheets = wb.sheetnames
                wb.close()

            return {
                "valid": True,
                "file_name": os.path.basename(file_path),
                "file_size": size_str,
                "sheet_count": len(sheets),
                "sheets": sheets[:8],  # 取前 8 個避免 UI 擁擠
                "mtime": time.strftime("%Y-%m-%d %H:%M", time.localtime(os.path.getmtime(file_path)))
            }
        except Exception as e:
            return {"valid": False, "error": str(e), "file_name": os.path.basename(file_path)}

    def resolve_dropped_file(self, filename):
        """解析拖入檔案的完整實體絕對路徑 (支援跨目錄拖曳)"""
        if not filename:
            return None
        clean_name = os.path.basename(filename)
        # 等待 WebView2 的 AdditionalObjects 同步派發至原生層 (最多 300ms)
        for _ in range(15):
            for item in list(_dnd_state['paths']):
                if item[0] == clean_name or item[0] == filename:
                    try:
                        _dnd_state['paths'].remove(item)
                    except ValueError:
                        pass
                    if os.path.exists(item[1]):
                        return os.path.normpath(item[1])
            time.sleep(0.02)

        # 若未捕捉到 OLE 拖放事件，嘗試檢查是否為現存絕對路徑或 exe 同目錄檔案
        if os.path.isabs(filename) and os.path.exists(filename):
            return os.path.normpath(filename)
        local_cand = os.path.join(self._get_base_path(), clean_name)
        if os.path.exists(local_cand):
            return os.path.normpath(local_cand)
        return None

    def browse_file(self, file_desc, file_ext):
        """打開檔案選取視窗，並回傳選擇的路徑"""
        # pywebview file_types syntax is 'Description (*.ext1;*.ext2)'
        # 前端傳入的 file_desc 已經包含副檔名格式 (例如 "Excel 檔案 (*.xlsx)")
        # 直接使用即可，避免產生 "Excel 檔案 (*.xlsx) (*.xlsx)" 導致 pywebview 解析錯誤
        file_types = (file_desc, 'All files (*.*)')
        try:
            result = self.window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=False,
                file_types=file_types,
                directory=self._get_base_path()
            )
            if result and len(result) > 0:
                return os.path.normpath(result[0])
            return None
        except Exception as e:
            print(f"Error opening file dialog: {e}")
            return None

    def auto_detect_files(self):
        """自動掃描並回傳符合條件的檔案字典"""
        try:
            bom, template, plans, dws = [], [], [], []
            for path in excel_files(self._get_base_path()):
                name = os.path.basename(path)
                upper_name = name.upper()
                if "REL PLAN" not in upper_name and "HDT XXX" not in upper_name:
                    bom.append(path)
                if "REL. PART TEST PLAN" in upper_name:
                    template.append(path)
                if "TEST PLAN" in upper_name and "HDT XXX" not in upper_name and "公版" not in name:
                    plans.append(path)
                if "DWS" in upper_name:
                    dws.append(path)

            result = {}
            for key, candidates in (("bom_path", bom), ("split_path", plans), ("dws_path", dws)):
                if candidates:
                    result[key] = max(candidates, key=os.path.getmtime)
            if template:
                result["tpl_path"] = template[0]
            if plans:
                result["group_path"] = result["dws_tp_path"] = result["split_path"]
                result["critical_path"] = result["split_path"]
            return result
        except Exception as e:
            print(f"自動偵測檔案失敗: {e}")
            return {}

    def trigger_interrupt(self):
        """按下中斷按鈕時觸發"""
        print("\n[系統] 正在向背景發送中斷訊號，請稍候...")
        ce_toolbox.STOP_FLAG.set()

    def preview_task(self, task_name, args):
        """解析目前表單實際會使用的公版與預計輸出。"""
        try:
            mode, source_key = _OUTPUT_RULES[task_name]
            source = args.get(source_key)
            if mode == "critical":
                template = ce_toolbox.resolve_critical_template(args.get("critical_tpl_path"), source=source)
                output = None
                if source and os.path.isfile(source) and args.get("pcode"):
                    try:
                        output = str(ce_toolbox.critical_output_path(source, args["pcode"]))
                    except ValueError:
                        pass
                return {"template": template, "output": output, "exists": False}
            template = ce_toolbox.resolve_bom_template(source, args.get("tpl_path")) if mode == "bom" else None
            if not source or not os.path.isfile(source):
                return {"template": template, "output": None, "exists": False}
            output = os.path.abspath(ce_toolbox.planned_output(mode, source, args.get("pcode")))
            return {"template": template, "output": output, "exists": os.path.exists(output)}
        except Exception as exc:
            print(f"[警告] 預覽輸出路徑失敗: {exc}")
            return {"template": None, "output": None, "exists": False}

    def analyze_bom(self, file_path, sheet_selection=None):
        """唯讀預覽 BOM 分頁與料號來源。"""
        try:
            return ce_toolbox.analyze_bom(file_path, sheet_selection).preview()
        except Exception as error:
            return {"errors": [f"無法分析 BOM：{error}"]}

    def analyze_critical(self, file_path):
        try:
            return ce_toolbox.analyze_critical(file_path).preview()
        except Exception as error:
            return {"error": f"無法分析 Test Plan：{error}"}

    def run_task(self, task_name, args):
        """驗證輸入後，在單一背景工作執行緒呼叫 Excel 工作流。"""
        if not self._task_lock.acquire(blocking=False):
            print("\n[系統] 前一任務仍在執行中，忽略重複請求。")
            return False
        ce_toolbox.STOP_FLAG.clear()

        def progress(percent, message, outcome="", output=""):
            values = [percent, str(message)]
            if outcome:
                values.extend((True, output, outcome))
            arguments = ", ".join(json.dumps(value) for value in values)
            try:
                if self.window:
                    self.window.evaluate_js(f"updateProgress({arguments});")
            except Exception:
                pass

        def fail(message):
            print(f"[錯誤] {message}")
            progress(0, message, "error")

        def task_wrapper():
            last_update = 0.0

            def callback(percent, msg):
                nonlocal last_update
                now = time.time()
                if percent in (0, 100.0, None) or now - last_update >= 0.1:
                    last_update = now
                    progress(percent, msg)

            try:
                ce_toolbox.CURRENT_UI_CALLBACK = callback
                print(f"\n任務開始  {time.strftime('%H:%M:%S')}")
                callback(0, "正在準備工作簿…")
                handler, success_text, bindings, required = _TASKS[task_name]
                for key, label in required.items():
                    path = (args.get(key) or "").strip()
                    if path and os.path.isfile(path):
                        continue
                    if key == "dws_path":
                        message = "請先選取或拖入有效的 DWS 檔案！"
                    elif key == "tp_path":
                        message = "請先選取或拖入接收寫入的 Test Plan 檔案！"
                    elif path:
                        message = f"找不到指定的 {label} 檔案: {os.path.basename(path)}"
                    else:
                        message = f"請先選取或拖入 {label} 檔案！"
                    fail(message)
                    return

                if task_name == "run_name_cleaning" and args.get("confirm_in_place") is not True:
                    fail("請先確認要直接修改這個工作簿。")
                    return

                kwargs = {param: args.get(key) for param, key in bindings.items()}
                if task_name == "run_bom_conversion":
                    kwargs["test_plan_path"] = kwargs["test_plan_path"] or None
                    kwargs["start_row"] = max(1, int(args.get("start_row") or 5))
                    kwargs["sheet_selection"] = args.get("sheet_selection")
                    kwargs["inspected_signature"] = args.get("bom_signature")
                result = getattr(ce_toolbox, handler)(**kwargs)
                if ce_toolbox.STOP_FLAG.is_set():
                    raise KeyboardInterrupt
                if not result:
                    fail("任務未完成。請查看這次執行的日誌。")
                    return
                progress(100.0, f"{success_text} {os.path.basename(result)}", "success", os.fspath(result))
            except KeyboardInterrupt:
                progress(0, "已取消執行。", "cancelled")
                print("\n[系統] 任務已中斷")
            except Exception as error:
                fail(str(error))
                print(traceback.format_exc())
            finally:
                ce_toolbox.CURRENT_UI_CALLBACK = None
                ce_toolbox.STOP_FLAG.clear()
                self._active_thread = None
                self._task_lock.release()

        try:
            worker = threading.Thread(target=task_wrapper, daemon=False)
            self._active_thread = worker
            worker.start()
            return True
        except BaseException:
            self._active_thread = None
            self._task_lock.release()
            raise

    # --- 郵件草稿與通訊錄 API（獨立於 _task_lock，不阻塞 Excel 作業）---

    def mail_get_data(self):
        return self.mail_dm.get_data()

    def mail_create_draft(self, subject, body, to="", cc="", attachments=None, preserve_sig=True):
        success, msg = OutlookService.create_mail_draft(
            subject=subject,
            body=body,
            to_recipients=to,
            cc_recipients=cc,
            attachments=attachments or [],
            preserve_signature=bool(preserve_sig),
        )
        return {"success": success, "message": msg}

    def mail_save_template(self, template_id, name, subject, body, to="", cc=""):
        return self.mail_dm.save_template(template_id, name, subject, body, to, cc)

    def mail_delete_template(self, template_id):
        return {"success": self.mail_dm.delete_template(template_id)}

    def mail_duplicate_template(self, template_id):
        new_id = self.mail_dm.duplicate_template(template_id)
        return {"success": new_id is not None, "id": new_id}

    def mail_reorder_templates(self, ordered_ids):
        return {"success": self.mail_dm.reorder_templates(ordered_ids or [])}

    def mail_set_preset_options(self, var_name, options):
        return {"success": self.mail_dm.set_preset_options(var_name, options or [])}

    def mail_delete_preset(self, var_name):
        return {"success": self.mail_dm.delete_preset(var_name)}

    def mail_set_vendor_contact(self, vendor_name, emails):
        return {"success": self.mail_dm.set_vendor_contact(vendor_name, emails)}

    def mail_delete_vendor_contact(self, vendor_name):
        return {"success": self.mail_dm.delete_vendor_contact(vendor_name)}

    def mail_reorder_vendors(self, ordered_vendors):
        return {"success": self.mail_dm.reorder_vendors(ordered_vendors or [])}

    def mail_export_json(self):
        try:
            result = self.window.create_file_dialog(
                webview.SAVE_DIALOG,
                directory=self._get_base_path(),
                save_filename="partvera_mail_templates.json",
                file_types=("JSON 檔案 (*.json)", "All files (*.*)"),
            )
            path = result if isinstance(result, str) else (result[0] if result else "")
            if not path:
                return {"cancelled": True}
            ok = self.mail_dm.export_json(os.path.normpath(path))
            return {"success": ok, "path": os.path.normpath(path)}
        except Exception as exc:
            return {"success": False, "message": str(exc)}

    def mail_import_json(self):
        try:
            result = self.window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=False,
                directory=self._get_base_path(),
                file_types=("JSON 檔案 (*.json)", "All files (*.*)"),
            )
            path = result if isinstance(result, str) else (result[0] if result else "")
            if not path:
                return {"cancelled": True}
            ok, message = self.mail_dm.import_json(os.path.normpath(path))
            payload = {"success": ok, "message": message}
            if ok:
                payload["data"] = self.mail_dm.get_data()
            return payload
        except Exception as exc:
            return {"success": False, "message": str(exc)}

    def mail_browse_attachments(self, initial_dir=None):
        directory = initial_dir if initial_dir and os.path.isdir(initial_dir) else self._get_base_path()
        try:
            result = self.window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=True,
                directory=directory,
                file_types=("All files (*.*)", "Excel 檔案 (*.xlsx;*.xlsm)"),
            )
            if not result:
                return []
            items = [result] if isinstance(result, str) else list(result)
            return [os.path.normpath(p) for p in items if p]
        except Exception as exc:
            print(f"選擇附件失敗: {exc}")
            return []


def get_web_dir():
    """解析網頁資源路徑（考量 PyInstaller 打包的 _MEIPASS）"""
    if getattr(sys, 'frozen', False):
        # 執行檔模式：解壓縮路徑
        base_path = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
    else:
        # 開發模式：目前指令碼所在目錄
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, 'web')


def _has_webview2_runtime():
    """檢查系統是否已安裝 Microsoft Edge WebView2 Runtime。"""
    subkey = r"SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    wow_subkey = r"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    targets = (
        (winreg.HKEY_LOCAL_MACHINE, subkey),
        (winreg.HKEY_LOCAL_MACHINE, wow_subkey),
        (winreg.HKEY_CURRENT_USER, subkey),
    )
    for hive, path in targets:
        try:
            with winreg.OpenKey(hive, path) as key:
                pv, _ = winreg.QueryValueEx(key, "pv")
                if pv and str(pv).strip() not in ("", "0.0.0.0"):
                    return True
        except OSError:
            continue
    return False


def _initial_window_size():
    """依主螢幕可用工作區計算啟動視窗大小與最小尺寸。"""
    rect = ctypes.wintypes.RECT()
    try:
        ok = ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)
    except Exception:
        ok = 0
    if not ok:
        return 1240, 820, (800, 560)
    work_w = max(640, rect.right - rect.left)
    work_h = max(480, rect.bottom - rect.top)
    width = min(1240, max(640, work_w - 40))
    height = min(820, max(480, work_h - 40))
    min_size = (min(800, width), min(560, height))
    return width, height, min_size


if __name__ == '__main__':
    # 單一執行個體檢查 (Single Instance Mutex) 防止重複開啟
    mutex_name = MUTEX_NAME
    mutex = ctypes.windll.kernel32.CreateMutexW(None, False, mutex_name)
    last_error = ctypes.windll.kernel32.GetLastError()
    ERROR_ALREADY_EXISTS = 183

    if last_error == ERROR_ALREADY_EXISTS:
        # 尋找已存在的視窗並拉至最上層
        hwnd = ctypes.windll.user32.FindWindowW(None, APP_NAME) or ctypes.windll.user32.FindWindowW(None, "CE 自動化工具箱")
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            ctypes.windll.user32.SetForegroundWindow(hwnd)
        sys.exit(0)

    if not _has_webview2_runtime():
        ctypes.windll.user32.MessageBoxW(
            0,
            "找不到 Microsoft Edge WebView2 Runtime。\n\n"
            "Partvera 需要 WebView2 Runtime 才能啟動圖形介面，請安裝 Microsoft Edge WebView2 Runtime 後再試一次。",
            APP_NAME,
            0x10,
        )
        sys.exit(1)

    # 建立視窗
    web_dir = get_web_dir()
    index_html = os.path.join(web_dir, 'index.html')

    # 確保檔案存在，否則退回 fallback 模式
    if not os.path.exists(index_html):
        print(f"Error: 找不到前端資源 {index_html}")
        # fallback to console menu
        ce_toolbox.main_menu()
        sys.exit(0)

    win_width, win_height, win_min_size = _initial_window_size()
    window = webview.create_window(
        title=APP_NAME,
        url=Path(index_html).as_uri(),
        width=win_width,
        height=win_height,
        min_size=win_min_size,
        background_color='#F5F7FB'
    )

    api = Api(window)

    def on_window_closing():
        worker = getattr(api, "_active_thread", None)
        if worker and worker.is_alive():
            ce_toolbox.STOP_FLAG.set()
            worker.join(timeout=5.0)
            if worker.is_alive():
                print("[警告] 背景 Excel 作業尚未結束，程式將等待目前存檔或中斷流程完成後再關閉。", flush=True)

    window.events.closing += on_window_closing

    # 將 API 綁定至視窗
    window.expose(
        api.app_version,
        api.browse_file,
        api.resolve_dropped_file,
        api.auto_detect_files,
        api.preview_task,
        api.analyze_bom,
        api.analyze_critical,
        api.trigger_interrupt,
        api.run_task,
        api.inspect_file,
        api.open_output_folder,
        api.open_user_manual,
        api.settings_get,
        api.settings_save,
        api.mail_get_data,
        api.mail_create_draft,
        api.mail_save_template,
        api.mail_delete_template,
        api.mail_duplicate_template,
        api.mail_reorder_templates,
        api.mail_set_preset_options,
        api.mail_delete_preset,
        api.mail_set_vendor_contact,
        api.mail_delete_vendor_contact,
        api.mail_reorder_vendors,
        api.mail_export_json,
        api.mail_import_json,
        api.mail_browse_attachments,
    )

    # 啟用原生 WebView2 拖放事件攔截機制 (捕獲 CoreWebView2File.Path 完整絕對路徑)
    _dnd_state['num_listeners'] = 1

    # 啟動 pywebview
    profile = os.path.join(os.environ.get("LOCALAPPDATA") or str(Path.home()), APP_NAME, "WebView")
    webview.start(private_mode=False, storage_path=profile, icon=os.path.join(web_dir, "partvera.ico"))
