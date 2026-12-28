"""郵件範本、供應商通訊錄、使用者設定持久化與 Outlook COM 草稿建立模組。"""

import copy
import html
import json
import logging
import os
import re
import shutil
import threading
import time
import uuid
from typing import Any

from ce_config import BASE_PATH, MAIL_DATA_PATH, SETTINGS_DATA_PATH

VENDOR_PRESET_KEY = "供應商"
SCHEMA_VERSION = 1

DEFAULT_MAIL_DATA: dict[str, Any] = {
    "schema_version": SCHEMA_VERSION,
    "templates": [
        {
            "id": "tpl_default_test_plan",
            "name": "Rel. part level test plan",
            "subject": "{專案名稱} {NPI階段} Rel. part level test - {供應商}",
            "to": "",
            "cc": "",
            "body": (
                "Hi {供應商} team,\n\n"
                "附件為 {專案名稱} {NPI階段} 階段零件信賴性測試計畫與測試規範，\n"
                "請相關工程人員詳閱並確認測試條件與樣品數量後安排投測。\n\n"
                "請於本週前先回覆預計投測排程，並於 {日期} 前提供完整測試報告。\n"
                "如有任何問題再請隨時聯繫討論，謝謝！"
            ),
        },
        {
            "id": "tpl_default_critical_yield",
            "name": "關鍵物料良率蒐集",
            "subject": "{專案名稱} 關鍵物料良率蒐集 - {供應商}",
            "to": "",
            "cc": "",
            "body": (
                "Hi All,\n\n"
                "附件為 {專案名稱} 關鍵零件清單，請協助填寫各料件良率與品質管理資訊，\n"
                "並於 {日期} 前回覆更新後的檔案，謝謝！"
            ),
        },
        {
            "id": "tpl_default_blank",
            "name": "空白範本",
            "subject": "{專案名稱} - {供應商}",
            "to": "",
            "cc": "",
            "body": "Hi {供應商},\n\n內文說明...\n\nBest Regards,",
        },
    ],
    "presets": {
        "NPI階段": ["EVT", "DVT", "PVT", "C1", "DV", "PV"],
        VENDOR_PRESET_KEY: [],
    },
    "contacts": {},
}


def normalize_recipients(raw: str) -> str:
    """正規化收件人清單：切分半／全形分號、逗號、頓號與換行，去除空白並大小寫無關去重。"""
    if not raw:
        return ""
    seen: set[str] = set()
    cleaned: list[str] = []
    for part in re.split(r"[;；,，、\r\n]+", str(raw)):
        addr = part.strip()
        if not addr:
            continue
        key = addr.casefold()
        if key not in seen:
            seen.add(key)
            cleaned.append(addr)
    return "; ".join(cleaned)


def _dedupe_strings(items: list[Any]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for item in items:
        text = str(item).strip()
        if text and text not in seen:
            seen.add(text)
            result.append(text)
    return result


def _atomic_write_json(filepath: str, payload: dict[str, Any]) -> bool:
    """使用執行緒安全且唯一的暫存檔名寫入 JSON 並原子替換目標檔。"""
    directory = os.path.dirname(filepath)
    tmp_path = f"{filepath}.{os.getpid()}.{threading.get_ident()}.{uuid.uuid4().hex[:8]}.tmp"
    try:
        os.makedirs(directory, exist_ok=True)
        with open(tmp_path, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2)
        os.replace(tmp_path, filepath)
        return True
    except OSError as exc:
        logging.warning(f"寫入設定檔失敗 ({filepath}): {exc}")
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        return False


def _backup_corrupt_file(filepath: str) -> None:
    """將無法解析的損毀設定檔另存為 .corrupt.<ts>，避免靜默覆蓋遺失資料。"""
    if not os.path.isfile(filepath):
        return
    backup = f"{filepath}.corrupt.{int(time.time())}"
    try:
        shutil.copy2(filepath, backup)
        logging.warning(f"設定檔格式毀損，已備份至: {backup}")
    except OSError as exc:
        logging.warning(f"備份損毀設定檔失敗 ({filepath}): {exc}")


class SettingsStore:
    """持久化儲存介面偏好與草稿狀態，避免綁定 file:// localStorage。"""

    def __init__(self, filepath: str = SETTINGS_DATA_PATH):
        self.filepath = os.path.abspath(filepath)
        self._lock = threading.RLock()
        self.data: dict[str, Any] = {"schema_version": SCHEMA_VERSION}
        self.load()

    def load(self) -> None:
        with self._lock:
            if not os.path.exists(self.filepath):
                self.data = {"schema_version": SCHEMA_VERSION}
                return
            try:
                with open(self.filepath, "r", encoding="utf-8") as handle:
                    loaded = json.load(handle)
                if not isinstance(loaded, dict):
                    raise ValueError("settings 根節點必須為物件")
                self.data = {"schema_version": SCHEMA_VERSION, **loaded}
            except Exception as exc:
                logging.warning(f"讀取使用者設定失敗 ({self.filepath}): {exc}")
                _backup_corrupt_file(self.filepath)
                self.data = {"schema_version": SCHEMA_VERSION}

    def get(self) -> dict[str, Any]:
        with self._lock:
            return copy.deepcopy(self.data)

    def update(self, patch: dict[str, Any]) -> dict[str, Any]:
        with self._lock:
            if not isinstance(patch, dict):
                return {"success": False, "message": "設定格式錯誤"}
            next_data = copy.deepcopy(self.data)
            for key, value in patch.items():
                if key == "schema_version":
                    continue
                if value is None:
                    next_data.pop(key, None)
                else:
                    next_data[key] = copy.deepcopy(value)
            next_data["schema_version"] = SCHEMA_VERSION
            ok = _atomic_write_json(self.filepath, next_data)
            if ok:
                self.data = next_data
            return {"success": ok, "data": copy.deepcopy(self.data)}


class MailDataManager:
    """管理郵件範本、常用變數清單與供應商通訊錄的 JSON 持久化與排序同步。"""

    def __init__(self, filepath: str = MAIL_DATA_PATH, legacy_path: str | None = None):
        self.filepath = os.path.abspath(filepath)
        self.legacy_path = (
            os.path.abspath(legacy_path)
            if legacy_path is not None
            else os.path.join(BASE_PATH, "templates.json")
        )
        self._lock = threading.RLock()
        self.data: dict[str, Any] = {}
        self.load()

    def _normalize_data(self, raw: dict[str, Any]) -> dict[str, Any]:
        templates = []
        for item in raw.get("templates") or []:
            if isinstance(item, dict):
                templates.append({
                    "id": str(item.get("id") or f"tpl_{int(time.time() * 1000)}_{len(templates)}"),
                    "name": str(item.get("name") or "未命名範本").strip() or "未命名範本",
                    "subject": str(item.get("subject") or ""),
                    "to": str(item.get("to") or ""),
                    "cc": str(item.get("cc") or ""),
                    "body": str(item.get("body") or ""),
                })

        presets: dict[str, list[str]] = {}
        raw_presets = raw.get("presets")
        if isinstance(raw_presets, dict):
            for key, vals in raw_presets.items():
                clean_key = str(key).strip()
                if clean_key and isinstance(vals, list):
                    presets[clean_key] = _dedupe_strings(vals)
        if VENDOR_PRESET_KEY not in presets:
            presets[VENDOR_PRESET_KEY] = []

        contacts: dict[str, str] = {}
        raw_contacts = raw.get("contacts")
        if isinstance(raw_contacts, dict):
            for vendor, emails in raw_contacts.items():
                clean_vendor = str(vendor).strip()
                if clean_vendor:
                    contacts[clean_vendor] = str(emails or "").strip()

        normalized = {
            "schema_version": SCHEMA_VERSION,
            "templates": templates,
            "presets": presets,
            "contacts": contacts,
        }
        self._sync_vendors_dict(normalized)
        return normalized

    @staticmethod
    def _sync_vendors_dict(data: dict[str, Any], *, prune_removed_contacts: bool = False) -> None:
        """同步 presets['供應商'] 與 contacts；刪除供應商時可依清單修剪通訊錄避免復活。"""
        vendors = _dedupe_strings(data["presets"].get(VENDOR_PRESET_KEY, []))
        contacts: dict[str, str] = data.get("contacts", {})
        if not prune_removed_contacts:
            for vendor in contacts:
                if vendor not in vendors:
                    vendors.append(vendor)
        data["presets"][VENDOR_PRESET_KEY] = vendors
        data["contacts"] = {vendor: contacts[vendor] for vendor in vendors if vendor in contacts}

    def load(self) -> None:
        """載入本機郵件設定；若尚未建立且程式旁存在舊版 templates.json 則自動遷移。"""
        with self._lock:
            if not os.path.exists(self.filepath) and self.legacy_path and os.path.isfile(self.legacy_path):
                try:
                    os.makedirs(os.path.dirname(self.filepath), exist_ok=True)
                    shutil.copy2(self.legacy_path, self.filepath)
                except OSError:
                    pass

            if not os.path.exists(self.filepath):
                self.data = copy.deepcopy(DEFAULT_MAIL_DATA)
                return

            try:
                with open(self.filepath, "r", encoding="utf-8") as handle:
                    loaded = json.load(handle)
                if not isinstance(loaded, dict):
                    raise ValueError("JSON 根節點必須為物件")
                self.data = self._normalize_data(loaded)
            except Exception as exc:
                logging.warning(f"讀取郵件設定失敗 ({self.filepath}): {exc}")
                _backup_corrupt_file(self.filepath)
                self.data = copy.deepcopy(DEFAULT_MAIL_DATA)

    def _commit(self, next_data: dict[str, Any]) -> bool:
        """先原子寫入磁碟，成功後才更新記憶體狀態。"""
        next_data["schema_version"] = SCHEMA_VERSION
        if _atomic_write_json(self.filepath, next_data):
            self.data = next_data
            return True
        return False

    def save(self) -> bool:
        """以唯一暫存檔原子寫入郵件設定檔。"""
        with self._lock:
            self.data["schema_version"] = SCHEMA_VERSION
            return _atomic_write_json(self.filepath, self.data)

    def get_data(self) -> dict[str, Any]:
        with self._lock:
            return {
                "templates": copy.deepcopy(self.data.get("templates", [])),
                "presets": copy.deepcopy(self.data.get("presets", {})),
                "contacts": copy.deepcopy(self.data.get("contacts", {})),
                "data_path": self.filepath,
            }

    def save_template(
        self,
        template_id: str | None,
        name: str,
        subject: str,
        body: str,
        to: str = "",
        cc: str = "",
    ) -> dict[str, Any]:
        with self._lock:
            clean_name = (name or "").strip() or "未命名範本"
            payload = {
                "name": clean_name,
                "subject": subject or "",
                "to": to or "",
                "cc": cc or "",
                "body": body or "",
            }
            next_data = copy.deepcopy(self.data)
            if template_id:
                for item in next_data["templates"]:
                    if item.get("id") == template_id:
                        item.update(payload)
                        saved = self._commit(next_data)
                        return {"success": saved, "id": template_id, **({} if saved else {"message": "無法寫入設定檔。"})}
            new_id = f"tpl_{int(time.time() * 1000)}"
            while any(item.get("id") == new_id for item in next_data["templates"]):
                new_id += "_1"
            next_data["templates"].append({"id": new_id, **payload})
            saved = self._commit(next_data)
            return {"success": saved, "id": new_id, **({} if saved else {"message": "無法寫入設定檔。"})}

    def delete_template(self, template_id: str) -> bool:
        with self._lock:
            next_data = copy.deepcopy(self.data)
            before = len(next_data["templates"])
            next_data["templates"] = [t for t in next_data["templates"] if t.get("id") != template_id]
            if len(next_data["templates"]) < before:
                return self._commit(next_data)
            return False

    def duplicate_template(self, template_id: str) -> str | None:
        with self._lock:
            source = next((t for t in self.data["templates"] if t.get("id") == template_id), None)
            if not source:
                return None
            result = self.save_template(
                None,
                f"{source.get('name', '範本')} (副本)",
                source.get("subject", ""),
                source.get("body", ""),
                source.get("to", ""),
                source.get("cc", ""),
            )
            return result["id"] if result.get("success") else None

    def reorder_templates(self, ordered_ids: list[str]) -> bool:
        with self._lock:
            next_data = copy.deepcopy(self.data)
            by_id = {t["id"]: t for t in next_data["templates"]}
            reordered = [by_id.pop(tid) for tid in ordered_ids if tid in by_id]
            reordered.extend(t for t in next_data["templates"] if t["id"] in by_id)
            next_data["templates"] = reordered
            return self._commit(next_data)

    def set_preset_options(self, var_name: str, options: list[str]) -> bool:
        with self._lock:
            clean_var = (var_name or "").strip()
            if not clean_var:
                return False
            next_data = copy.deepcopy(self.data)
            next_data["presets"][clean_var] = _dedupe_strings(options or [])
            if clean_var == VENDOR_PRESET_KEY:
                self._sync_vendors_dict(next_data, prune_removed_contacts=True)
            return self._commit(next_data)

    def delete_preset(self, var_name: str) -> bool:
        with self._lock:
            if var_name == VENDOR_PRESET_KEY or var_name not in self.data["presets"]:
                return False
            next_data = copy.deepcopy(self.data)
            del next_data["presets"][var_name]
            return self._commit(next_data)

    def set_vendor_contact(self, vendor_name: str, emails: str) -> bool:
        with self._lock:
            clean_name = (vendor_name or "").strip()
            if not clean_name:
                return False
            next_data = copy.deepcopy(self.data)
            next_data["contacts"][clean_name] = (emails or "").strip()
            self._sync_vendors_dict(next_data)
            return self._commit(next_data)

    def delete_vendor_contact(self, vendor_name: str) -> bool:
        with self._lock:
            if vendor_name in self.data["contacts"]:
                next_data = copy.deepcopy(self.data)
                del next_data["contacts"][vendor_name]
                return self._commit(next_data)
            return False

    def reorder_vendors(self, ordered_vendors: list[str]) -> bool:
        with self._lock:
            next_data = copy.deepcopy(self.data)
            current = next_data["presets"].get(VENDOR_PRESET_KEY, [])
            clean_order = _dedupe_strings(ordered_vendors or [])
            merged = [v for v in clean_order if v in current or v in next_data["contacts"]]
            for v in current:
                if v not in merged:
                    merged.append(v)
            next_data["presets"][VENDOR_PRESET_KEY] = merged
            self._sync_vendors_dict(next_data)
            return self._commit(next_data)

    def export_json(self, dest_path: str) -> bool:
        with self._lock:
            return _atomic_write_json(
                dest_path,
                {
                    "schema_version": SCHEMA_VERSION,
                    "templates": self.data.get("templates", []),
                    "presets": self.data.get("presets", {}),
                    "contacts": self.data.get("contacts", {}),
                },
            )

    def import_json(self, src_path: str) -> tuple[bool, str]:
        with self._lock:
            try:
                with open(src_path, "r", encoding="utf-8") as handle:
                    loaded = json.load(handle)
            except Exception as exc:
                return False, f"無法讀取 JSON 檔案：{exc}"

            if not isinstance(loaded, dict) or not any(
                key in loaded for key in ("templates", "presets", "contacts")
            ):
                return False, "JSON 格式不符：缺少 templates、presets 或 contacts 欄位。"
            if "templates" in loaded and not isinstance(loaded["templates"], list):
                return False, "JSON 格式錯誤：templates 必須為陣列。"
            if "presets" in loaded and not isinstance(loaded["presets"], dict):
                return False, "JSON 格式錯誤：presets 必須為物件。"
            if "contacts" in loaded and not isinstance(loaded["contacts"], dict):
                return False, "JSON 格式錯誤：contacts 必須為物件。"

            next_data = self._normalize_data(loaded)
            if not self._commit(next_data):
                return False, "無法寫入設定檔，請檢查權限或磁碟空間。"
            return True, "已成功匯入郵件範本與通訊錄設定。"


def _body_to_html_fragment(body: str) -> str:
    escaped = html.escape(body or "").replace("\r\n", "\n").replace("\n", "<br>")
    return (
        '<div style="font-family:Calibri,\'Microsoft JhengHei\',sans-serif;font-size:11pt;">'
        f"{escaped}<br><br></div>"
    )


class OutlookService:
    """透過 Windows COM 介面連接傳統 Outlook 桌面版建立郵件草稿。"""

    @staticmethod
    def create_mail_draft(
        subject: str,
        body: str,
        to_recipients: str = "",
        cc_recipients: str = "",
        attachments: list[str] | None = None,
        preserve_signature: bool = True,
    ) -> tuple[bool, str]:
        import pythoncom
        import win32com.client

        resolved_attachments: list[str] = []
        for path in attachments or []:
            candidate = str(path or "").strip()
            if not candidate:
                continue
            abs_path = os.path.abspath(candidate)
            if not os.path.isfile(abs_path):
                return False, f"找不到附件檔案：{candidate}"
            resolved_attachments.append(abs_path)

        outlook_app = mail = inspector = doc = None
        coinit = False
        try:
            pythoncom.CoInitialize()
            coinit = True
            try:
                outlook_app = win32com.client.GetActiveObject("Outlook.Application")
            except Exception:
                outlook_app = win32com.client.Dispatch("Outlook.Application")

            if not outlook_app:
                return False, "無法連接至 Outlook 應用程式，請確認已安裝傳統 Outlook 桌面版。"

            mail = outlook_app.CreateItem(0)
            if subject:
                mail.Subject = subject
            norm_to = normalize_recipients(to_recipients)
            norm_cc = normalize_recipients(cc_recipients)
            if norm_to:
                mail.To = norm_to
            if norm_cc:
                mail.CC = norm_cc

            for attachment in resolved_attachments:
                mail.Attachments.Add(attachment)

            text_body = body or ""
            if preserve_signature:
                mail.Display(False)
                inserted_via_word = False
                try:
                    inspector = mail.GetInspector
                    doc = inspector.WordEditor
                    if doc is not None:
                        doc.Range(0, 0).Text = text_body + "\r\n\r\n"
                        inserted_via_word = True
                except Exception:
                    inserted_via_word = False

                if not inserted_via_word:
                    html_body = getattr(mail, "HTMLBody", "") or ""
                    if html_body and re.search(r"<body[^>]*>", html_body, re.I):
                        snippet = _body_to_html_fragment(text_body)
                        mail.HTMLBody = re.sub(
                            r"(<body[^>]*>)",
                            lambda match: match.group(1) + snippet,
                            html_body,
                            count=1,
                            flags=re.I,
                        )
                    else:
                        existing_body = mail.Body or ""
                        mail.Body = text_body + "\r\n\r\n" + existing_body
            else:
                mail.Body = text_body
                mail.Display(False)

            try:
                mail.Activate()
            except Exception:
                pass

            return True, "已成功在 Outlook 建立新信件草稿！"
        except Exception as exc:
            return False, f"操作 Outlook 失敗：{exc}\n請確認傳統版 Outlook 已安裝且未被其他程式鎖定。"
        finally:
            # 先顯式釋放 COM 代理物件，再解除當前執行緒的 COM Apartment。
            doc = None
            inspector = None
            mail = None
            outlook_app = None
            if coinit:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
