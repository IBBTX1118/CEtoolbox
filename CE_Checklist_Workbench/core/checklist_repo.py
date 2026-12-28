"""Checklist repository: authoritative Stage 1 Excel loader with atomic JSON cache & fallback."""

from __future__ import annotations

import json
import os
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException

IS_FROZEN = bool(getattr(sys, "frozen", False))
if IS_FROZEN:
    _APP_DIR = Path(sys.executable).resolve().parent
    _BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", _APP_DIR)).resolve()
    REPO_ROOT = _APP_DIR
    WORKBENCH_DIR = _BUNDLE_DIR
    CHECKLIST_DIR = _APP_DIR / "Checklist"
    DEFAULT_SSOT_XLSX = CHECKLIST_DIR / "CE Design Review Checklist -Material Application_T.xlsx"
    DEFAULT_REPAIRED_XLSX = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S_Repaired.xlsx"
    DEFAULT_JSON_PATH = _BUNDLE_DIR / "data" / "checklist.json"
    DEFAULT_ASSETS_DIR = _BUNDLE_DIR / "assets"
else:
    WORKBENCH_DIR = Path(__file__).resolve().parents[1]
    REPO_ROOT = WORKBENCH_DIR.parent
    CHECKLIST_DIR = WORKBENCH_DIR / "Checklist"
    DEFAULT_SSOT_XLSX = CHECKLIST_DIR / "CE Design Review Checklist -Material Application_T.xlsx"
    DEFAULT_REPAIRED_XLSX = CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S_Repaired.xlsx"
    DEFAULT_JSON_PATH = WORKBENCH_DIR / "data" / "checklist.json"
    DEFAULT_ASSETS_DIR = WORKBENCH_DIR / "assets"

CATEGORY_NAME_TO_ID = {
    "金屬": 1,
    "塑膠橡膠": 2,
    "皮革編織品": 3,
    "包裝": 4,
    "線材接頭": 5,
    "PCB.FPC": 6,
    "Switch": 7,
    "EE": 8,
    "輔材/膠黏劑": 9,
}

LEGACY_CATEGORY_SPECS: list[tuple[int, str, str]] = [
    (1, "金屬", "(1) 金屬"),
    (2, "塑膠橡膠", "(2) 塑膠橡膠"),
    (3, "皮革編織品", "(3) 皮革編織品"),
    (4, "包裝", "(4) 包裝"),
    (5, "線材接頭", "(5) 線材接頭"),
    (6, "PCB.FPC", "(6) PCB.FPC"),
    (7, "Switch", "(7) Switch"),
    (8, "EE", "(8) EE"),
]

CATEGORY_SPECS: list[tuple[int, str, str]] = LEGACY_CATEGORY_SPECS + [
    (9, "輔材/膠黏劑", "(9) 輔材/膠黏劑"),
]

DEFAULT_CHECKED_Y = {"1-1", "1-5", "1-9"}

_SEVERITY_CANON = {"high": "High", "medium": "Medium", "info": "Info"}

_SEARCH_TEXT_FIELDS = (
    "sn",
    "category_name",
    "part_scenario",
    "material_detail",
    "process_finish",
    "check_point",
    "failure_risk",
    "suggested_tests",
    "industrial_standards",
    "design_criteria",
    "reference_models",
    "lesson_learn",
)


def _parse_owners(raw: Any) -> list[str]:
    if isinstance(raw, list):
        return [str(x).strip().upper() for x in raw if str(x).strip()]
    text = _cell_str(raw).strip()
    if not text:
        return []
    return [tok.strip().upper() for tok in re.split(r"[,、/;\s]+", text) if tok.strip()]


def _infer_fallback_owners(category_name: str) -> list[str]:
    return {
        "包裝": ["PKG", "CE"],
        "PCB.FPC": ["EE", "ME"],
        "EE": ["EE"],
        "Switch": ["EE", "ME"],
        "皮革編織品": ["CMF", "ME"],
        "線材接頭": ["ME", "EE"],
        "塑膠橡膠": ["ME", "CMF"],
        "金屬": ["ME", "SQE"],
        "輔材/膠黏劑": ["ME", "SQE", "EE"],
    }.get(category_name, ["ME"])


def _norm(text: Any) -> str:
    if text is None:
        return ""
    return unicodedata.normalize("NFKC", str(text)).casefold()


def _cell_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val)


def _atomic_write_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp_path, path)


class ChecklistRepo:
    """Loads CE Checklist items from SSOT .xlsx (Checklist_DB) or legacy repaired .xlsx, with JSON fallback."""

    def __init__(
        self,
        xlsx_path: str | Path = DEFAULT_SSOT_XLSX,
        json_path: str | Path = DEFAULT_JSON_PATH,
        assets_dir: str | Path = DEFAULT_ASSETS_DIR,
    ) -> None:
        self.xlsx_path = Path(xlsx_path)
        self.json_path = Path(json_path)
        self.assets_dir = Path(assets_dir)
        self.items: list[dict[str, Any]] = []
        self.source: str = ""
        self.warning: str = ""
        self.pending_ce_count: int = 0
        self.workbook_version: str = "T"
        self.workbook_format: str = "ssot_xlsx"
        self._by_sn: dict[str, dict[str, Any]] = {}
        self._duplicate_sns: list[str] = []

    def _status_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "source_file": self.xlsx_path.name if self.source == "xlsx" else self.json_path.name,
            "workbook_format": self.workbook_format,
            "workbook_version": self.workbook_version,
            "warning": self.warning,
            "count": len(self.items),
            "pending_ce_count": self.pending_ce_count,
        }

    def _load_from_ssot_sheet(self, ws, wb_version: str) -> tuple[list[dict[str, Any]], str]:
        items: list[dict[str, Any]] = []
        seen_sns: set[str] = set()
        self._duplicate_sns = []
        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        hdr_map = {str(h).strip(): idx for idx, h in enumerate(header_row) if h is not None}

        def get_col(row: tuple[Any, ...], name: str, fallback_idx: int) -> str:
            idx = hdr_map.get(name, fallback_idx)
            return _cell_str(row[idx]) if idx < len(row) else ""

        for row in ws.iter_rows(min_row=2, max_col=max(15, len(header_row)), values_only=True):
            if not row or row[0] is None:
                continue
            sn = _cell_str(row[0]).strip()
            if not sn:
                continue
            if sn in seen_sns:
                self._duplicate_sns.append(sn)
                continue
            seen_sns.add(sn)
            cname = get_col(row, "分類", 1).strip()
            cid = CATEGORY_NAME_TO_ID.get(cname, 0)
            if cid == 0 and "-" in sn:
                try:
                    cid = int(sn.split("-", 1)[0])
                except ValueError:
                    cid = 0
            try:
                no_int = int(sn.split("-", 1)[1]) if "-" in sn else len(items) + 1
            except ValueError:
                no_int = len(items) + 1

            review_status = get_col(row, "資料確認狀態", 14).strip() or "已確認"
            is_pending = any(tok in review_status for tok in ("待CE確認", "待CE/EE確認", "待覆核"))
            if is_pending:
                if "]" in review_status and review_status.startswith("["):
                    tail = review_status.split("]", 1)[1].strip()
                else:
                    tail = review_status
                reasons = [r.strip() for r in tail.split("；") if r.strip()]
            else:
                reasons = []

            images: list[str] = []
            if sn == "1-2":
                images.append("assets/img_1_2_pogo_deflection.png")
            elif sn == "1-11":
                images.append("assets/img_1_11_ni_release.png")

            sev_raw = get_col(row, "預設風險等級", 12).strip().casefold()
            default_severity = _SEVERITY_CANON.get(sev_raw, "Medium")
            default_owners = _parse_owners(get_col(row, "建議責任RD", 13)) or _infer_fallback_owners(cname)

            items.append(
                {
                    "sn": sn,
                    "category_id": cid,
                    "category_name": cname,
                    "sheet_name": "Checklist_DB",
                    "no": no_int,
                    "part_scenario": get_col(row, "零件/應用場景", 2),
                    "material_detail": get_col(row, "材質細項", 3),
                    "process_finish": get_col(row, "製程/表面處理", 4),
                    "check_point": get_col(row, "Check Point", 5),
                    "failure_risk": get_col(row, "風險失效", 6),
                    "suggested_tests": get_col(row, "建議驗證測試", 7),
                    "industrial_standards": get_col(row, "工業標準", 8),
                    "design_criteria": get_col(row, "設計/檢驗準則", 9),
                    "lesson_learn": get_col(row, "失效機制/案例說明", 10),
                    "reference_models": get_col(row, "參考型號", 11),
                    "default_severity": default_severity,
                    "default_owners": default_owners,
                    "review_status": review_status,
                    "is_pending_ce": is_pending,
                    "pending_reasons": reasons,
                    "images": images,
                    "default_checked": sn in DEFAULT_CHECKED_Y,
                    "action": "",
                }
            )
        self.workbook_format = "ssot_xlsx"
        return items, wb_version

    def _load_from_xlsx(self) -> tuple[list[dict[str, Any]], str]:
        wb = openpyxl.load_workbook(self.xlsx_path, read_only=True, data_only=False)
        try:
            wb_version = "T"
            if "履歷" in wb.sheetnames:
                ws_hist = wb["履歷"]
                for row in ws_hist.iter_rows(min_row=2, max_col=1, values_only=True):
                    val = _cell_str(row[0]).strip()
                    if val and len(val) <= 6:
                        wb_version = val

            if "Checklist_DB" in wb.sheetnames:
                return self._load_from_ssot_sheet(wb["Checklist_DB"], wb_version)

            self.workbook_format = "legacy_repaired_xlsx"
            search_meta: dict[str, tuple[bool, str]] = {}
            if "檢索" in wb.sheetnames:
                ws_search = wb["檢索"]
                for row in ws_search.iter_rows(min_row=6, max_col=12, values_only=True):
                    if not row:
                        continue
                    sn_val = _cell_str(row[0]).strip()
                    if not sn_val:
                        continue
                    check_flag = _cell_str(row[5] if len(row) > 5 else "").strip().upper()
                    action_val = _cell_str(row[11] if len(row) > 11 else "")
                    search_meta[sn_val] = (check_flag == "Y", action_val)

            items: list[dict[str, Any]] = []
            for cid, cname, sname in LEGACY_CATEGORY_SPECS:
                if sname not in wb.sheetnames:
                    raise ValueError(f"Missing expected category sheet: {sname}")
                ws = wb[sname]
                for row in ws.iter_rows(min_row=2, max_col=13, values_only=True):
                    if not row or row[0] is None:
                        continue
                    no_raw = _cell_str(row[0]).strip()
                    if not no_raw:
                        continue
                    try:
                        no_int = int(float(no_raw))
                    except ValueError:
                        continue
                    sn = f"{cid}-{no_int}"

                    def col(idx: int) -> str:
                        return _cell_str(row[idx]) if idx < len(row) else ""

                    part_scenario = col(1)
                    material_detail = col(2)
                    process_finish = col(3)
                    check_point = col(4)
                    failure_risk = col(5)
                    suggested_tests = col(6)
                    industrial_standards = col(7)
                    design_criteria = col(8)
                    reference_models = col(9)
                    lesson_learn = col(10)
                    review_status = col(11).strip() or "已確認"

                    is_pending = "[待CE確認]" in review_status
                    if is_pending:
                        tail = review_status.split("[待CE確認]", 1)[1].strip()
                        reasons = [r.strip() for r in tail.split("；") if r.strip()]
                    else:
                        reasons = []

                    images: list[str] = []
                    if sn == "1-2":
                        images.append("assets/img_1_2_pogo_deflection.png")
                    elif sn == "1-11":
                        images.append("assets/img_1_11_ni_release.png")

                    default_checked, action_val = search_meta.get(
                        sn, (sn in DEFAULT_CHECKED_Y, "")
                    )

                    items.append(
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
                            "pending_reasons": reasons,
                            "images": images,
                            "default_checked": default_checked,
                            "default_severity": "Medium",
                            "default_owners": _infer_fallback_owners(cname),
                            "action": action_val,
                        }
                    )
            return items, wb_version
        finally:
            wb.close()

    def _load_from_json(self) -> tuple[list[dict[str, Any]], str]:
        raw = json.loads(self.json_path.read_text(encoding="utf-8"))
        if isinstance(raw, dict):
            items = list(raw.get("items", []))
            wb_version = str(raw.get("workbook_version", "T"))
        elif isinstance(raw, list):
            items = list(raw)
            wb_version = "T"
        else:
            raise ValueError(f"Unexpected JSON structure in {self.json_path}")

        for it in items:
            it.setdefault("action", "")
            it.setdefault("images", [])
            it.setdefault("pending_reasons", [])
            it.setdefault("is_pending_ce", "待CE確認" in str(it.get("review_status", "")))
            it.setdefault("default_checked", it.get("sn") in DEFAULT_CHECKED_Y)
            it.setdefault("default_severity", "Medium")
            it.setdefault("default_owners", _infer_fallback_owners(str(it.get("category_name", ""))))
        return items, wb_version

    def load(self, force_reload: bool = False) -> dict[str, Any]:
        if self.items and not force_reload:
            return self._status_dict()

        try:
            items, wb_version = self._load_from_xlsx()
            self.items = items
            self.workbook_version = wb_version
            self.source = "xlsx"
            self.warning = ""
            if self._duplicate_sns:
                dups = "、".join(sorted(set(self._duplicate_sns)))
                self.warning = f"Excel 內有重複 SN（{dups}），已僅保留第一筆，請修正後重載。"
            self.pending_ce_count = sum(1 for it in items if it.get("is_pending_ce"))
            self._by_sn = {it["sn"]: it for it in items}

            payload = {
                "schema_version": "2.0",
                "workbook_format": self.workbook_format,
                "workbook_version": wb_version,
                "source_workbook": self.xlsx_path.name,
                "total_count": len(items),
                "pending_ce_count": self.pending_ce_count,
                "items": items,
            }
            if not IS_FROZEN:
                try:
                    _atomic_write_json(self.json_path, payload)
                except OSError as cache_exc:
                    self.warning = (self.warning + " " if self.warning else "") + f"Excel 載入成功，但快取寫入失敗：{cache_exc}"
            return self._status_dict()

        except (PermissionError, OSError, zipfile.BadZipFile, KeyError, InvalidFileException, ET.ParseError) as exc:
            if not self.json_path.is_file():
                raise
            items, wb_version = self._load_from_json()
            self.items = items
            self.workbook_version = wb_version
            self.source = "json_fallback"
            self.warning = (
                f"Checklist Excel 無法開啟（可能正被 Excel 鎖定或檔案不可用：{exc}），"
                f"已降級載入離線快取 {self.json_path.name}。"
            )
            self.pending_ce_count = sum(1 for it in items if it.get("is_pending_ce"))
            self._by_sn = {it["sn"]: it for it in items}
            return self._status_dict()

    def get_item(self, sn: str) -> dict[str, Any] | None:
        if not self.items:
            self.load()
        return self._by_sn.get(str(sn).strip())

    def get_facets(self) -> dict[str, list[str]]:
        if not self.items:
            self.load()

        categories: list[str] = []
        seen_cats: set[str] = set()
        part_scenarios: set[str] = set()
        materials: set[str] = set()
        processes: set[str] = set()
        standards: set[str] = set()
        ref_models: set[str] = set()
        owners: set[str] = set()

        for it in self.items:
            cat = str(it.get("category_name", "")).strip()
            if cat and cat not in seen_cats:
                seen_cats.add(cat)
                categories.append(cat)

            ps = str(it.get("part_scenario", "")).strip()
            if ps and ps.upper() != "ALL":
                first_line = ps.splitlines()[0].strip()
                if first_line:
                    part_scenarios.add(first_line)

            mat = str(it.get("material_detail", "")).strip()
            if mat and mat.upper() not in ("ALL", "EE"):
                materials.add(" ".join(mat.split()))

            proc = str(it.get("process_finish", "")).strip()
            if proc and proc.upper() not in ("ALL", "EE"):
                processes.add(" ".join(proc.split()))

            std_raw = str(it.get("industrial_standards", "")).strip()
            if std_raw:
                for line in std_raw.splitlines():
                    cleaned = re.sub(r"^\d+\.\s*", "", line).strip()
                    if cleaned:
                        standards.add(cleaned)

            ref_raw = str(it.get("reference_models", "")).strip()
            if ref_raw:
                for tok in re.split(r"[\n/,、\s]+", ref_raw):
                    tok = tok.strip()
                    if tok:
                        ref_models.add(tok)

            for r in it.get("default_owners") or []:
                role = str(r).strip().upper()
                if role:
                    owners.add(role)

        return {
            "categories": categories,
            "part_scenarios": sorted(part_scenarios),
            "materials": sorted(materials),
            "processes": sorted(processes),
            "standards": sorted(standards),
            "ref_models": sorted(ref_models),
            "owners": sorted(owners),
        }

    def search_items(
        self,
        q: str = "",
        category: str = "",
        part_scenario: str = "",
        material: str = "",
        process: str = "",
        standard: str = "",
        ref_model: str = "",
        owner: str = "",
        severity: str = "",
        pending_only: bool = False,
    ) -> list[dict[str, Any]]:
        if not self.items:
            self.load()

        q_tokens = [_norm(t) for t in str(q or "").split() if t.strip()]
        cat_n = _norm(category).strip()
        ps_n = _norm(part_scenario).strip()
        mat_n = _norm(material).strip()
        proc_n = _norm(process).strip()
        std_n = _norm(standard).strip()
        ref_n = _norm(ref_model).strip()
        owner_n = str(owner or "").strip().upper()
        sev_n = _norm(severity).strip()

        results: list[dict[str, Any]] = []
        for it in self.items:
            if pending_only and not it.get("is_pending_ce"):
                continue

            if owner_n:
                item_owners = {str(x).strip().upper() for x in (it.get("default_owners") or [])}
                if owner_n not in item_owners:
                    continue

            if sev_n:
                if _norm(it.get("default_severity")) != sev_n:
                    continue

            if cat_n:
                item_cat = _norm(it.get("category_name"))
                item_sheet = _norm(it.get("sheet_name"))
                if cat_n != item_cat and cat_n != item_sheet:
                    continue

            if ps_n:
                ps_text = _norm(it.get("part_scenario"))
                if ps_n not in ps_text:
                    continue

            if mat_n:
                mat_text = _norm(it.get("material_detail"))
                cp_text = _norm(it.get("check_point"))
                if mat_n not in mat_text and not (mat_text.strip() == "all" and mat_n in cp_text):
                    continue

            if proc_n:
                proc_text = _norm(it.get("process_finish"))
                cp_text = _norm(it.get("check_point"))
                if proc_n not in proc_text and not (proc_text.strip() == "all" and proc_n in cp_text):
                    continue

            if std_n:
                if std_n not in _norm(it.get("industrial_standards")):
                    continue

            if ref_n:
                if ref_n not in _norm(it.get("reference_models")):
                    continue

            if q_tokens:
                blob = "\n".join(_norm(it.get(field, "")) for field in _SEARCH_TEXT_FIELDS)
                if not all(tok in blob for tok in q_tokens):
                    continue

            results.append(it)
        return results
