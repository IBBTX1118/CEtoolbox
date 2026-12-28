from __future__ import annotations

import argparse
import atexit
from collections import OrderedDict
import base64
import copy
import ctypes
import ctypes.wintypes
import json
import os
from pathlib import Path
import shutil
import socketserver
import sys
import threading
from urllib.parse import quote
import uuid
import webbrowser
import wsgiref.simple_server

import bottle


APP_VERSION = Path(__file__).with_name("VERSION").read_text(encoding="utf-8-sig").strip()
IS_FROZEN = bool(getattr(sys, "frozen", False))
if IS_FROZEN:
    # --windowed PyInstaller builds may set stdout/stderr to None on Windows
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    _APP_DIR = Path(sys.executable).resolve().parent
    _BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", _APP_DIR)).resolve()
    WORKBENCH_DIR = _BUNDLE_DIR
    PROJECT_ROOT = _APP_DIR
    WEB_DIR = _BUNDLE_DIR / "web"
    ASSETS_DIR = _BUNDLE_DIR / "assets"
    _LOCAL_DATA_DIR = Path(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")) / "CE_Checklist_Workbench"
    TMP_UPLOADS_DIR = _LOCAL_DATA_DIR / "tmp_uploads"
    EXPORTS_DIR = _APP_DIR / "exports"
    PROTECTED_SSOT_XLSX = (_APP_DIR / "Checklist" / "CE Design Review Checklist -Material Application_T.xlsx").resolve()
    PROTECTED_CHECKLIST_JSON = (_BUNDLE_DIR / "data" / "checklist.json").resolve()
else:
    WORKBENCH_DIR = Path(__file__).resolve().parent
    PROJECT_ROOT = WORKBENCH_DIR.parent
    WEB_DIR = WORKBENCH_DIR / "web"
    ASSETS_DIR = WORKBENCH_DIR / "assets"
    TMP_UPLOADS_DIR = WORKBENCH_DIR / "data" / "tmp_uploads"
    EXPORTS_DIR = WORKBENCH_DIR / "exports"
    PROTECTED_SSOT_XLSX = (WORKBENCH_DIR / "Checklist" / "CE Design Review Checklist -Material Application_T.xlsx").resolve()
    PROTECTED_CHECKLIST_JSON = (WORKBENCH_DIR / "data" / "checklist.json").resolve()
PARTVERA_WORKBOOKS_DIR = (PROJECT_ROOT / "Partvera" / "workbooks").resolve()

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(WORKBENCH_DIR) not in sys.path:
    sys.path.insert(0, str(WORKBENCH_DIR))

# Allow large JSON payloads (e.g. full analysis payload sent back to /api/export)
bottle.BaseRequest.MEMFILE_MAX = 64 * 1024 * 1024


def _import_core():
    try:
        from CE_Checklist_Workbench.core.checklist_repo import ChecklistRepo
        from CE_Checklist_Workbench.core.bom_parser import (
            UnsupportedWorkbookError,
            extract_row_thumbnail,
            index_sheet_images,
            parse_workbook,
        )
        from CE_Checklist_Workbench.core.risk_matcher import analyze_project
        from CE_Checklist_Workbench.core.report_exporter import (
            build_summary_text,
            default_export_path,
            export_csv,
            export_html,
            export_xlsx,
            validate_export_path,
        )
    except ImportError:
        from core.checklist_repo import ChecklistRepo
        from core.bom_parser import (
            UnsupportedWorkbookError,
            extract_row_thumbnail,
            index_sheet_images,
            parse_workbook,
        )
        from core.risk_matcher import analyze_project
        from core.report_exporter import (
            build_summary_text,
            default_export_path,
            export_csv,
            export_html,
            export_xlsx,
            validate_export_path,
        )
    return (
        ChecklistRepo,
        UnsupportedWorkbookError,
        parse_workbook,
        index_sheet_images,
        extract_row_thumbnail,
        analyze_project,
        validate_export_path,
        default_export_path,
        build_summary_text,
        export_html,
        export_xlsx,
        export_csv,
    )


class ExportPathForbiddenError(PermissionError):
    """Raised when an export target falls inside protected read-only directories."""


def _guard_export_path(target_path: str | Path, validate_export_path_fn=None) -> Path:
    raw = str(target_path or "").strip()
    if not raw:
        raise ValueError("匯出路徑不可為空。")
    resolved = Path(raw).expanduser().resolve()

    def _check_protected(path: Path) -> None:
        if path == PARTVERA_WORKBOOKS_DIR or PARTVERA_WORKBOOKS_DIR in path.parents:
            raise ExportPathForbiddenError(
                f"禁止寫入唯讀保護目錄 Partvera\\workbooks：{path}"
            )
        nc = os.path.normcase(str(path))
        if nc == os.path.normcase(str(PROTECTED_SSOT_XLSX)):
            raise ExportPathForbiddenError(f"禁止覆寫 SSOT Checklist Excel：{path}")
        if nc == os.path.normcase(str(PROTECTED_CHECKLIST_JSON)):
            raise ExportPathForbiddenError(f"禁止覆寫 Checklist 快取檔：{path}")

    _check_protected(resolved)
    if validate_export_path_fn is not None:
        try:
            validated = validate_export_path_fn(resolved)
            if validated is not None:
                resolved = Path(validated).resolve()
        except PermissionError as exc:
            raise ExportPathForbiddenError(str(exc)) from exc
        except ValueError as exc:
            msg = str(exc)
            if "workbooks" in msg.lower() or "唯讀" in msg or "禁止" in msg:
                raise ExportPathForbiddenError(msg) from exc
            raise
    _check_protected(resolved)
    return resolved


def _is_pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if pid == os.getpid():
        return True
    if os.name == "nt":
        try:
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            STILL_ACTIVE = 259
            handle = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
            if not handle:
                return False
            try:
                exit_code = ctypes.wintypes.DWORD()
                if not ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    return False
                return int(exit_code.value) == STILL_ACTIVE
            finally:
                ctypes.windll.kernel32.CloseHandle(handle)
        except Exception:
            return False
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def _sweep_stale_tmp_uploads(root: Path) -> None:
    """Remove only temp upload folders belonging to dead PIDs (safe for multi-window launches)."""
    if not root.is_dir():
        return
    for child in list(root.iterdir()):
        if not child.is_dir():
            continue
        name = child.name
        if name.startswith("pid_"):
            parts = name.split("_", 2)
            if len(parts) >= 2 and parts[1].isdigit():
                pid = int(parts[1])
                if not _is_pid_alive(pid):
                    shutil.rmtree(child, ignore_errors=True)
                continue


def _safe_filename(name: str, fallback: str = "upload.xlsx") -> str:
    base = Path(str(name or "").replace("\\", "/")).name.strip()
    if not base or base in {".", ".."}:
        return fallback
    invalid = '<>:"/\\|?*'
    cleaned = "".join("_" if ch in invalid else ch for ch in base)
    return cleaned or fallback


def _parse_bool(value: str | bool | None) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    return str(value).strip().lower() in {"1", "true", "yes", "on", "y"}


def _json_response(payload: dict, status: int = 200) -> bottle.HTTPResponse:
    return bottle.HTTPResponse(
        body=json.dumps(payload, ensure_ascii=False),
        status=status,
        headers={"Content-Type": "application/json; charset=utf-8"},
    )


def _health_payload(repo) -> dict:
    items = getattr(repo, "items", []) or []
    pending_count = sum(1 for item in items if item.get("is_pending_ce"))
    src = getattr(repo, "source", "unknown")
    xlsx_p = getattr(repo, "xlsx_path", None)
    json_p = getattr(repo, "json_path", None)
    src_file = (
        xlsx_p.name if src == "xlsx" and xlsx_p is not None
        else (json_p.name if json_p is not None else "")
    )
    return {
        "status": "ok",
        "version": APP_VERSION,
        "checklist_count": len(items),
        "count": len(items),
        "pending_ce_count": pending_count,
        "source": src,
        "source_file": src_file,
        "warning": getattr(repo, "warning", None),
    }


def _resolve_analyze_inputs(
    primary_path: str | None,
    test_plan_path: str | None,
    parse_workbook_fn,
) -> tuple[str | None, str | None]:
    """Resolve primary/secondary input files, supporting Test-Plan-only runs seamlessly."""
    if primary_path and test_plan_path:
        return primary_path, test_plan_path
    if not primary_path and test_plan_path:
        return None, test_plan_path
    if not primary_path:
        return None, None

    parsed = parse_workbook_fn(primary_path)
    kind = ""
    if isinstance(parsed, dict):
        kind = str(parsed.get("workbook_type") or parsed.get("file_type") or parsed.get("kind") or "").lower()
    else:
        kind = str(
            getattr(parsed, "workbook_type", None)
            or getattr(parsed, "file_type", None)
            or getattr(parsed, "kind", None)
            or ""
        ).lower()

    if "test_plan" in kind or "testplan" in kind or kind == "rel_test_plan":
        return None, primary_path
    return primary_path, None


def _run_analysis(
    bom_path: str | None,
    test_plan_path: str | None,
    project_name: str | None,
    repo,
    parse_workbook_fn,
    analyze_project_fn,
) -> dict:
    if not bom_path and not test_plan_path:
        raise ValueError("請至少提供 ME BOM 或 Rel. Test Plan 工作簿。")

    result = analyze_project_fn(
        checklist_items=repo.items,
        bom_path=bom_path,
        test_plan_path=test_plan_path,
    )
    summary = result.setdefault("project_summary", {})
    if project_name and str(project_name).strip():
        summary["project_name"] = str(project_name).strip()
    elif not summary.get("project_name"):
        fallback_file = summary.get("bom_file") or summary.get("test_plan_file") or bom_path or test_plan_path or "Project"
        summary["project_name"] = Path(str(fallback_file)).stem
    return result


def _prepare_export_results(
    results: dict,
    selected_sns: list[str] | None = None,
    ce_action_notes: dict[str, str] | None = None,
    owner_roles_map: dict[str, list[str]] | None = None,
    severity_overrides: dict[str, str] | None = None,
    excluded_parts_map: dict[str, list[str]] | None = None,
    project_name: str | None = None,
) -> dict:
    prepared = copy.deepcopy(results)
    summary = prepared.setdefault("project_summary", {})
    if project_name and str(project_name).strip():
        summary["project_name"] = str(project_name).strip()

    risks = list(prepared.get("risks") or [])
    if selected_sns is not None:
        allowed = {str(sn).strip() for sn in selected_sns if str(sn).strip()}
        risks = [r for r in risks if str(r.get("sn", "")).strip() in allowed]

    for r in risks:
        sn = str(r.get("sn", "")).strip()
        if ce_action_notes and isinstance(ce_action_notes, dict) and sn in ce_action_notes:
            r["ce_action_note"] = str(ce_action_notes[sn] or "")
        if owner_roles_map and isinstance(owner_roles_map, dict) and sn in owner_roles_map:
            roles = owner_roles_map[sn]
            if isinstance(roles, list):
                r["owner_roles"] = [str(x).strip().upper() for x in roles if str(x).strip()]
        if severity_overrides and isinstance(severity_overrides, dict) and sn in severity_overrides:
            sev = str(severity_overrides[sn] or "").strip()
            if sev in ("High", "Medium", "Info"):
                r["risk_level"] = sev
                for mp in r.get("matched_parts") or []:
                    mp["part_risk_level"] = sev
        if excluded_parts_map and isinstance(excluded_parts_map, dict) and sn in excluded_parts_map:
            excluded = {str(k).strip() for k in (excluded_parts_map[sn] or []) if str(k).strip()}
            if excluded:
                r["matched_parts"] = [
                    mp for mp in (r.get("matched_parts") or [])
                    if (mp.get("part_key") or f"{mp.get('sheet','')}::{mp.get('row',0)}") not in excluded
                    and (mp.get("part_key") or f"{mp.get('sheet','')}::{mp.get('row',0)}").strip() not in excluded
                ]
                # Recompute per-risk covered/missing tests from remaining matched parts
                cov_seen: set[str] = set()
                mis_seen: set[str] = set()
                new_cov: list[str] = []
                new_mis: list[str] = []
                for mp in r["matched_parts"]:
                    for t in mp.get("covered_tests") or []:
                        if t not in cov_seen:
                            cov_seen.add(t)
                            new_cov.append(t)
                    for t in mp.get("missing_tests") or []:
                        if t not in mis_seen:
                            mis_seen.add(t)
                            new_mis.append(t)
                r["covered_tests"] = new_cov
                r["missing_tests"] = new_mis

    risks = [r for r in risks if not (
        excluded_parts_map
        and isinstance(excluded_parts_map, dict)
        and str(r.get("sn", "")).strip() in excluded_parts_map
        and not r.get("matched_parts")
    )]
    unique_keys = {
        mp.get("part_key") or f"{mp.get('sheet','')}::{mp.get('row',0)}"
        for r in risks
        for mp in (r.get("matched_parts") or [])
    }
    summary["unique_parts_evaluated"] = len(unique_keys) if risks else 0
    summary["matched_checklist_count"] = len(risks)
    summary["high_risk_count"] = sum(1 for r in risks if r.get("risk_level") == "High")
    summary["medium_risk_count"] = sum(1 for r in risks if r.get("risk_level") == "Medium")
    summary["info_risk_count"] = sum(1 for r in risks if r.get("risk_level") == "Info")
    summary["test_gap_count"] = sum(1 for r in risks if r.get("missing_tests"))
    summary["pending_ce_risk_count"] = sum(1 for r in risks if r.get("is_pending_ce"))
    prepared["risks"] = risks
    return prepared


class WorkbenchState:
    def __init__(self, max_cache: int = 20) -> None:
        self._lock = threading.RLock()
        self._max_cache = max_cache
        self._analysis_cache: OrderedDict[str, dict] = OrderedDict()
        self._bom_sources: dict[str, dict] = {}
        self._thumb_cache: OrderedDict[tuple[str, str, int], tuple[bytes, str]] = OrderedDict()
        # Sweep only dead-PID uploaded temp directories so concurrent windows never clobber each other
        _sweep_stale_tmp_uploads(TMP_UPLOADS_DIR)
        atexit.register(self.cleanup_temp_uploads)
        (
            ChecklistRepo,
            UnsupportedWorkbookError,
            parse_workbook,
            index_sheet_images,
            extract_row_thumbnail,
            analyze_project,
            validate_export_path,
            default_export_path,
            build_summary_text,
            export_html,
            export_xlsx,
            export_csv,
        ) = _import_core()

        self.ChecklistRepo = ChecklistRepo
        self.UnsupportedWorkbookError = UnsupportedWorkbookError
        self.parse_workbook = parse_workbook
        self.index_sheet_images = index_sheet_images
        self.extract_row_thumbnail = extract_row_thumbnail
        self.analyze_project = analyze_project
        self.validate_export_path = validate_export_path
        self.default_export_path = default_export_path
        self.build_summary_text = build_summary_text
        self.export_html = export_html
        self.export_xlsx = export_xlsx
        self.export_csv = export_csv

        self.repo = ChecklistRepo()
        self.repo.load()

    def reload(self) -> dict:
        with self._lock:
            self.repo.load(force_reload=True)
            payload = _health_payload(self.repo)
            payload["facets"] = self.repo.get_facets()
            return payload

    def health(self) -> dict:
        with self._lock:
            return _health_payload(self.repo)

    def search_checklist(self, **kwargs) -> dict:
        with self._lock:
            items = self.repo.search_items(**kwargs)
            return {
                "items": items,
                "total": len(items),
                "facets": self.repo.get_facets(),
            }

    def cache_analysis(
        self,
        payload: dict,
        *,
        bom_source_path: str | None = None,
        temp_dir: Path | None = None,
    ) -> str:
        analysis_id = uuid.uuid4().hex
        with self._lock:
            self._analysis_cache[analysis_id] = copy.deepcopy(payload)
            if bom_source_path and Path(bom_source_path).is_file():
                sheets = list(payload.get("project_summary", {}).get("bom_sheets") or [])
                img_idx = self.index_sheet_images(bom_source_path, set(sheets) if sheets else None)
                self._bom_sources[analysis_id] = {
                    "path": str(bom_source_path),
                    "image_index": img_idx,
                    "temp_dir": temp_dir,
                }
            elif temp_dir is not None:
                shutil.rmtree(temp_dir, ignore_errors=True)
            while len(self._analysis_cache) > self._max_cache:
                old_id, _ = self._analysis_cache.popitem(last=False)
                old_src = self._bom_sources.pop(old_id, None)
                stale_thumb_keys = [k for k in self._thumb_cache if k[0] == old_id]
                for tk in stale_thumb_keys:
                    self._thumb_cache.pop(tk, None)
                if old_src and old_src.get("temp_dir"):
                    shutil.rmtree(old_src["temp_dir"], ignore_errors=True)
        return analysis_id

    def cleanup_temp_uploads(self) -> None:
        my_prefix = f"pid_{os.getpid()}_"
        with self._lock:
            for src in self._bom_sources.values():
                td = src.get("temp_dir")
                if td and Path(td).exists():
                    shutil.rmtree(td, ignore_errors=True)
            self._bom_sources.clear()
            self._thumb_cache.clear()
            if TMP_UPLOADS_DIR.is_dir():
                for child in list(TMP_UPLOADS_DIR.iterdir()):
                    if child.is_dir() and child.name.startswith(my_prefix):
                        shutil.rmtree(child, ignore_errors=True)

    def get_part_thumbnail(self, analysis_id: str, sheet: str, row: int) -> tuple[bytes, str] | None:
        key = (analysis_id, sheet, int(row))
        with self._lock:
            cached = self._thumb_cache.get(key)
            if cached is not None:
                self._thumb_cache.move_to_end(key)
                return cached
            src = self._bom_sources.get(analysis_id)
        if not src:
            return None
        img_idx = src.get("image_index") or {}
        resolved_sheet = sheet
        if sheet not in img_idx:
            # Fallback only when exact sheet key is absent: match stripped name inside image_index
            matches = [k for k in img_idx if k.strip() == sheet.strip()]
            if len(matches) == 1:
                resolved_sheet = matches[0]
        result = self.extract_row_thumbnail(
            src["path"],
            resolved_sheet,
            int(row),
            max_side=240,
            image_index=img_idx,
        )
        if result is not None:
            with self._lock:
                self._thumb_cache[key] = result
                while len(self._thumb_cache) > 160:
                    self._thumb_cache.popitem(last=False)
        return result

    def collect_html_thumbnails(self, analysis_id: str, prepared_results: dict, max_images: int = 400) -> dict[str, str]:
        if not analysis_id:
            return {}
        uris: dict[str, str] = {}
        for r in prepared_results.get("risks") or []:
            for mp in r.get("matched_parts") or []:
                if len(uris) >= max_images:
                    return uris
                if not mp.get("has_image"):
                    continue
                sheet = str(mp.get("sheet") or "")
                row = int(mp.get("row") or 0)
                pkey = mp.get("part_key") or f"{sheet}::{row}"
                if not sheet or row <= 0 or pkey in uris:
                    continue
                thumb = self.get_part_thumbnail(analysis_id, sheet, row)
                if thumb is not None:
                    raw, mime = thumb
                    uris[pkey] = f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}"
        return uris

    def get_analysis(self, analysis_id: str) -> dict | None:
        with self._lock:
            item = self._analysis_cache.get(analysis_id)
            if item is not None:
                self._analysis_cache.move_to_end(analysis_id)
                return copy.deepcopy(item)
            return None


def create_app(state: WorkbenchState | None = None) -> bottle.Bottle:
    app = bottle.Bottle()
    wb_state = state or WorkbenchState()
    app.config["wb_state"] = wb_state

    @app.get("/")
    def index():
        resp = bottle.static_file("index.html", root=str(WEB_DIR), mimetype="text/html; charset=utf-8")
        resp.set_header("Cache-Control", "no-store")
        return resp

    @app.get("/style.css")
    def style_css():
        resp = bottle.static_file("style.css", root=str(WEB_DIR), mimetype="text/css; charset=utf-8")
        resp.set_header("Cache-Control", "no-store")
        return resp

    @app.get("/app.js")
    def app_js():
        resp = bottle.static_file("app.js", root=str(WEB_DIR), mimetype="application/javascript; charset=utf-8")
        resp.set_header("Cache-Control", "no-store")
        return resp

    @app.get("/web/<filename:path>")
    def web_static(filename: str):
        return bottle.static_file(filename, root=str(WEB_DIR))

    @app.get("/assets/<filename:path>")
    def assets_static(filename: str):
        target = (ASSETS_DIR / filename).resolve()
        assets_root = ASSETS_DIR.resolve()
        if assets_root not in target.parents or not target.is_file():
            return _json_response({"error": f"找不到資產檔案：{filename}"}, status=404)
        return bottle.static_file(target.name, root=str(target.parent))

    @app.get("/api/health")
    def api_health():
        return _json_response(wb_state.health(), status=200)

    @app.post("/api/reload")
    def api_reload():
        try:
            payload = wb_state.reload()
            return _json_response(payload, status=200)
        except Exception as exc:
            return _json_response({"error": f"重新載入 Checklist 失敗：{exc}"}, status=500)

    @app.get("/api/checklist")
    def api_checklist():
        query = bottle.request.query
        params = {
            "q": query.getunicode("q", "").strip(),
            "category": query.getunicode("category", "").strip(),
            "part_scenario": query.getunicode("part_scenario", "").strip(),
            "material": query.getunicode("material", "").strip(),
            "process": query.getunicode("process", "").strip(),
            "standard": query.getunicode("standard", "").strip(),
            "ref_model": query.getunicode("ref_model", "").strip(),
            "owner": query.getunicode("owner", "").strip(),
            "severity": query.getunicode("severity", "").strip(),
            "pending_only": _parse_bool(query.getunicode("pending_only", "")),
        }
        payload = wb_state.search_checklist(**params)
        return _json_response(payload, status=200)

    @app.post("/api/analyze")
    def api_analyze():
        content_type = (bottle.request.content_type or "").lower()
        temp_dir: Path | None = None
        bom_path: str | None = None
        test_plan_path: str | None = None
        project_name: str | None = None
        kept_temp_dir = False

        try:
            if "multipart/form-data" in content_type:
                project_name = (bottle.request.forms.getunicode("project_name") or "").strip() or None
                bom_upload = bottle.request.files.get("bom_file")
                tp_upload = bottle.request.files.get("test_plan_file")

                # Also allow fallback paths inside multipart forms if provided
                form_bom_path = (bottle.request.forms.getunicode("bom_path") or "").strip() or None
                form_tp_path = (bottle.request.forms.getunicode("test_plan_path") or "").strip() or None

                if bom_upload or tp_upload:
                    TMP_UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
                    temp_dir = TMP_UPLOADS_DIR / f"pid_{os.getpid()}_{uuid.uuid4().hex}"
                    temp_dir.mkdir(parents=True, exist_ok=True)

                if bom_upload:
                    orig_name = _safe_filename(getattr(bom_upload, "raw_filename", None) or bom_upload.filename, "bom.xlsx")
                    bom_dir = temp_dir / "bom"
                    bom_dir.mkdir(parents=True, exist_ok=True)
                    dest = bom_dir / orig_name
                    bom_upload.save(str(dest), overwrite=True)
                    bom_path = str(dest)
                    if not project_name:
                        project_name = Path(orig_name).stem
                elif form_bom_path:
                    bom_path = form_bom_path

                if tp_upload:
                    orig_name = _safe_filename(getattr(tp_upload, "raw_filename", None) or tp_upload.filename, "test_plan.xlsx")
                    tp_dir = temp_dir / "tp"
                    tp_dir.mkdir(parents=True, exist_ok=True)
                    dest = tp_dir / orig_name
                    tp_upload.save(str(dest), overwrite=True)
                    test_plan_path = str(dest)
                    if not project_name and not bom_upload:
                        project_name = Path(orig_name).stem
                elif form_tp_path:
                    test_plan_path = form_tp_path
            else:
                try:
                    data = bottle.request.json
                except Exception:
                    data = None
                if not isinstance(data, dict):
                    return _json_response({"error": "請提供有效的 JSON 或 multipart/form-data 請求。"}, status=400)

                bom_path = (data.get("bom_path") or "").strip() or None
                test_plan_path = (data.get("test_plan_path") or "").strip() or None
                project_name = (data.get("project_name") or "").strip() or None

            if not bom_path and not test_plan_path:
                return _json_response({"error": "請提供 BOM 檔案或 Rel. Test Plan 檔案。"}, status=400)

            for label, path_str in (("BOM 檔案", bom_path), ("Rel. Test Plan 檔案", test_plan_path)):
                if path_str and not Path(path_str).is_file():
                    return _json_response({"error": f"找不到指定的{label}：{path_str}"}, status=400)

            result = _run_analysis(
                bom_path=bom_path,
                test_plan_path=test_plan_path,
                project_name=project_name,
                repo=wb_state.repo,
                parse_workbook_fn=wb_state.parse_workbook,
                analyze_project_fn=wb_state.analyze_project,
            )

            analysis_id = wb_state.cache_analysis(
                result,
                bom_source_path=bom_path if bom_path else None,
                temp_dir=temp_dir if (temp_dir and bom_path and str(bom_path).startswith(str(temp_dir))) else None,
            )
            if temp_dir and bom_path and str(bom_path).startswith(str(temp_dir)):
                kept_temp_dir = True
            response_payload = dict(result)
            response_payload["analysis_id"] = analysis_id
            return _json_response(response_payload, status=200)

        except wb_state.UnsupportedWorkbookError as exc:
            return _json_response({"error": str(exc)}, status=400)
        except (FileNotFoundError, ValueError) as exc:
            return _json_response({"error": str(exc)}, status=400)
        except Exception as exc:
            return _json_response({"error": f"分析失敗：{exc}"}, status=400)
        finally:
            if temp_dir and temp_dir.exists() and not kept_temp_dir:
                shutil.rmtree(temp_dir, ignore_errors=True)

    @app.get("/api/part-image")
    def api_part_image():
        query = bottle.request.query
        analysis_id = query.getunicode("analysis_id", "").strip()
        # Preserve significant trailing/leading spaces in Excel sheet names (e.g. 'ME BOM ')
        sheet = query.getunicode("sheet", "")
        row_str = query.getunicode("row", "").strip()
        if not analysis_id or not sheet.strip() or not row_str:
            return _json_response({"error": "缺少縮圖參數"}, status=400)
        try:
            row_num = int(row_str)
        except ValueError:
            return _json_response({"error": "無效的列號"}, status=400)
        thumb = wb_state.get_part_thumbnail(analysis_id, sheet, row_num)
        if thumb is None:
            return _json_response({"error": "找不到該料件圖片"}, status=404)
        raw, mime = thumb
        return bottle.HTTPResponse(
            body=raw,
            status=200,
            headers={
                "Content-Type": mime,
                "Content-Length": str(len(raw)),
                "Cache-Control": "private, max-age=300",
            },
        )

    @app.post("/api/summary-text")
    def api_summary_text():
        try:
            data = bottle.request.json
        except Exception:
            data = None
        if not isinstance(data, dict):
            return _json_response({"error": "請提供有效的 JSON 請求。"}, status=400)
        results = data.get("results")
        analysis_id = (data.get("analysis_id") or "").strip()
        if results is None and analysis_id:
            results = wb_state.get_analysis(analysis_id)
        if not isinstance(results, dict):
            return _json_response({"error": "找不到對應的分析結果。"}, status=400)
        prepared = _prepare_export_results(
            results=results,
            selected_sns=data.get("selected_sns") if isinstance(data.get("selected_sns"), list) else None,
            ce_action_notes=data.get("ce_action_notes") if isinstance(data.get("ce_action_notes"), dict) else None,
            owner_roles_map=data.get("owner_roles_map") if isinstance(data.get("owner_roles_map"), dict) else None,
            severity_overrides=data.get("severity_overrides") if isinstance(data.get("severity_overrides"), dict) else None,
            excluded_parts_map=data.get("excluded_parts_map") if isinstance(data.get("excluded_parts_map"), dict) else None,
            project_name=(data.get("project_name") or "").strip() or None,
        )
        text = wb_state.build_summary_text(
            prepared,
            project_name=str(prepared.get("project_summary", {}).get("project_name") or ""),
        )
        return _json_response({"text": text}, status=200)

    @app.post("/api/export")
    def api_export():
        try:
            data = bottle.request.json
        except Exception:
            data = None
        if not isinstance(data, dict):
            return _json_response({"error": "請提供有效的 JSON 匯出請求。"}, status=400)

        fmt = str(data.get("format") or "html").strip().lower()
        if fmt not in {"html", "xlsx", "csv"}:
            return _json_response({"error": f"不支援的匯出格式：{fmt}（僅支援 html / xlsx / csv）。"}, status=400)

        results = data.get("results")
        analysis_id = (data.get("analysis_id") or "").strip()
        if results is None and analysis_id:
            results = wb_state.get_analysis(analysis_id)
        if not isinstance(results, dict):
            return _json_response({"error": "找不到對應的分析結果（analysis_id 無效或 results 缺失）。"}, status=400)

        project_name = (data.get("project_name") or "").strip() or None
        selected_sns = data.get("selected_sns")
        ce_action_notes = data.get("ce_action_notes")
        owner_roles_map = data.get("owner_roles_map")
        severity_overrides = data.get("severity_overrides")
        excluded_parts_map = data.get("excluded_parts_map")
        prepared = _prepare_export_results(
            results=results,
            selected_sns=selected_sns if isinstance(selected_sns, list) else None,
            ce_action_notes=ce_action_notes if isinstance(ce_action_notes, dict) else None,
            owner_roles_map=owner_roles_map if isinstance(owner_roles_map, dict) else None,
            severity_overrides=severity_overrides if isinstance(severity_overrides, dict) else None,
            excluded_parts_map=excluded_parts_map if isinstance(excluded_parts_map, dict) else None,
            project_name=project_name,
        )
        part_thumbs = wb_state.collect_html_thumbnails(analysis_id, prepared) if fmt == "html" else None

        exporter_map = {
            "html": (wb_state.export_html, "text/html; charset=utf-8", ".html"),
            "xlsx": (
                wb_state.export_xlsx,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                ".xlsx",
            ),
            "csv": (wb_state.export_csv, "text/csv; charset=utf-8", ".csv"),
        }
        export_fn, mime_type, ext = exporter_map[fmt]

        proj_label = str(prepared.get("project_summary", {}).get("project_name") or "CE_Risk_Report")

        out_path_raw = (data.get("out_path") or "").strip()
        if out_path_raw:
            try:
                resolved_out = _guard_export_path(out_path_raw, wb_state.validate_export_path)
            except ExportPathForbiddenError as exc:
                return _json_response({"error": str(exc)}, status=403)
            except ValueError as exc:
                return _json_response({"error": str(exc)}, status=400)

            if resolved_out.exists() and resolved_out.is_dir():
                return _json_response({"error": f"匯出路徑不可為資料夾：{resolved_out}"}, status=400)

            try:
                resolved_out.parent.mkdir(parents=True, exist_ok=True)
                if fmt == "html":
                    export_fn(prepared, project_name=proj_label, out_path=resolved_out, part_thumbnails=part_thumbs)
                else:
                    export_fn(prepared, project_name=proj_label, out_path=resolved_out)
            except ExportPathForbiddenError as exc:
                return _json_response({"error": str(exc)}, status=403)
            except PermissionError as exc:
                return _json_response({"error": f"拒絕寫入受保護或無權限之路徑：{exc}"}, status=403)
            except Exception as exc:
                return _json_response({"error": f"匯出寫入失敗：{exc}"}, status=400)

            return _json_response({"status": "ok", "path": str(resolved_out), "format": fmt}, status=200)

        # Attachment download mode (no out_path)
        try:
            dl_name = _safe_filename(f"{proj_label}_CE_Risk_Report{ext}", f"CE_Risk_Report{ext}")
            if fmt == "html":
                content_bytes = export_fn(prepared, project_name=proj_label, out_path=None, part_thumbnails=part_thumbs)
            else:
                content_bytes = export_fn(prepared, project_name=proj_label, out_path=None)
            ascii_fallback = f"CE_Risk_Report{ext}"
            encoded_name = quote(dl_name)
            headers = {
                "Content-Type": mime_type,
                "Content-Disposition": f"attachment; filename=\"{ascii_fallback}\"; filename*=UTF-8''{encoded_name}",
                "Content-Length": str(len(content_bytes)),
                "Cache-Control": "no-store",
            }
            return bottle.HTTPResponse(body=content_bytes, status=200, headers=headers)
        except Exception as exc:
            return _json_response({"error": f"產生匯出檔失敗：{exc}"}, status=500)

    return app


class _ThreadingWSGIServer(socketserver.ThreadingMixIn, wsgiref.simple_server.WSGIServer):
    daemon_threads = True
    allow_reuse_address = True


class _QuietWSGIRequestHandler(wsgiref.simple_server.WSGIRequestHandler):
    def log_message(self, format: str, *args) -> None:
        return


def start_http_server(
    host: str = "127.0.0.1",
    port: int = 0,
    state: WorkbenchState | None = None,
) -> tuple[_ThreadingWSGIServer, int, threading.Thread]:
    wsgi_app = create_app(state=state)
    server = wsgiref.simple_server.make_server(
        host,
        port,
        wsgi_app,
        server_class=_ThreadingWSGIServer,
        handler_class=_QuietWSGIRequestHandler,
    )
    actual_port = int(server.server_port)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    return server, actual_port, thread


def _initial_window_size() -> tuple[int, int, tuple[int, int]]:
    rect = ctypes.wintypes.RECT()
    try:
        ok = ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)
    except Exception:
        ok = 0
    if not ok:
        return 1320, 860, (920, 620)
    work_w = max(800, rect.right - rect.left)
    work_h = max(600, rect.bottom - rect.top)
    width = min(1360, max(920, work_w - 40))
    height = min(880, max(620, work_h - 40))
    min_size = (min(900, width), min(600, height))
    return width, height, min_size


class DesktopBridgeApi:
    """Optional pywebview bridge for native OS file dialogs."""

    def __init__(self) -> None:
        self.window = None

    def browse_excel(self) -> str | None:
        if self.window is None:
            return None
        try:
            import webview

            result = self.window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=False,
                file_types=("Excel 檔案 (*.xlsx)", "All files (*.*)"),
                directory=str(PROJECT_ROOT),
            )
            if result and len(result) > 0:
                return str(Path(result[0]).resolve())
        except Exception:
            return None
        return None


def _run_batch_cli(args: argparse.Namespace) -> int:
    try:
        state = WorkbenchState()
    except Exception as exc:
        print(f"[錯誤] 無法載入 Checklist 資料庫：{exc}", file=sys.stderr)
        return 1

    # R4 upfront validation for all explicit --out-* paths
    out_targets = {
        "html": args.out_html,
        "xlsx": args.out_xlsx,
        "csv": args.out_csv,
        "json": args.out_json,
    }
    validated_targets: dict[str, Path] = {}
    for fmt, raw_path in out_targets.items():
        if raw_path:
            try:
                validated_targets[fmt] = _guard_export_path(raw_path, state.validate_export_path)
            except (ExportPathForbiddenError, PermissionError, ValueError) as exc:
                print(f"[錯誤] 匯出路徑遭拒 (--out-{fmt}): {exc}", file=sys.stderr)
                return 1

    primary_path = args.analyze
    test_plan_path = args.test_plan

    if not Path(primary_path).is_file():
        print(f"[錯誤] 找不到指定檔案：{primary_path}", file=sys.stderr)
        return 1
    if test_plan_path and not Path(test_plan_path).is_file():
        print(f"[錯誤] 找不到指定的 Test Plan 檔案：{test_plan_path}", file=sys.stderr)
        return 1

    bom_in: str | None = None
    tp_in: str | None = None
    try:
        primary_parsed = state.parse_workbook(primary_path)
        p_kind = str(primary_parsed.get("kind") or "").lower()
        if "test_plan" in p_kind or "testplan" in p_kind:
            if test_plan_path:
                print(
                    "[錯誤] --analyze 已是 Rel. Test Plan 工作簿，不可同時指定 --test-plan。",
                    file=sys.stderr,
                )
                return 1
            bom_data = None
            tp_data = primary_parsed
            tp_in = primary_path
        else:
            bom_data = primary_parsed
            bom_in = primary_path
            tp_data = state.parse_workbook(test_plan_path) if test_plan_path else None
            tp_in = test_plan_path
        result = state.analyze_project(
            checklist_items=state.repo.items,
            bom_data=bom_data,
            test_plan_data=tp_data,
        )
        summary = result.setdefault("project_summary", {})
        if args.project_name and str(args.project_name).strip():
            summary["project_name"] = str(args.project_name).strip()
        elif not summary.get("project_name"):
            fallback_file = summary.get("bom_file") or summary.get("test_plan_file") or primary_path
            summary["project_name"] = Path(str(fallback_file)).stem
    except state.UnsupportedWorkbookError as exc:
        print(f"[錯誤] 不支援的工作簿格式：{exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[錯誤] 專案比對失敗：{exc}", file=sys.stderr)
        return 1

    proj_name = str(result.get("project_summary", {}).get("project_name") or args.project_name or Path(primary_path).stem)
    cli_aid = ""
    if "html" in validated_targets and bom_in:
        cli_aid = state.cache_analysis(result, bom_source_path=bom_in)

    if not validated_targets:
        EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
        validated_targets["html"] = _guard_export_path(
            state.default_export_path(proj_name, "html"), state.validate_export_path
        )
        validated_targets["xlsx"] = _guard_export_path(
            state.default_export_path(proj_name, "xlsx"), state.validate_export_path
        )

    written: dict[str, str] = {}
    try:
        for fmt, out_path in validated_targets.items():
            out_path.parent.mkdir(parents=True, exist_ok=True)
            if fmt == "html":
                if not cli_aid and bom_in:
                    cli_aid = state.cache_analysis(result, bom_source_path=bom_in)
                thumbs = state.collect_html_thumbnails(cli_aid, result) if cli_aid else None
                state.export_html(result, project_name=proj_name, out_path=out_path, part_thumbnails=thumbs)
            elif fmt == "xlsx":
                state.export_xlsx(result, project_name=proj_name, out_path=out_path)
            elif fmt == "csv":
                state.export_csv(result, project_name=proj_name, out_path=out_path)
            elif fmt == "json":
                out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
            written[fmt] = str(out_path)
    except (ExportPathForbiddenError, PermissionError, ValueError) as exc:
        print(f"[錯誤] 匯出失敗：{exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[錯誤] 寫入輸出檔案失敗：{exc}", file=sys.stderr)
        return 1

    output_summary = {
        "status": "ok",
        "project_summary": result.get("project_summary", {}),
        "risk_count": len(result.get("risks") or []),
        "outputs": written,
    }
    print(json.dumps(output_summary, ensure_ascii=False, indent=2))
    return 0


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Riskora 互動式風險示警工作台")
    parser.add_argument("--port", type=int, default=0, help="HTTP 伺服器連接埠（預設自動分配可用連接埠）")
    parser.add_argument("--headless", action="store_true", help="僅啟動本機 HTTP 伺服器（不開啟視窗或瀏覽器）")
    parser.add_argument("--browser", action="store_true", help="啟動後使用系統預設瀏覽器開啟工作台")
    parser.add_argument("--analyze", type=str, default=None, help="批次模式：輸入 ME BOM 或 Rel. Test Plan .xlsx 路徑")
    parser.add_argument("--test-plan", type=str, default=None, help="批次模式：選填 Rel. Test Plan .xlsx 路徑")
    parser.add_argument("--project-name", type=str, default=None, help="批次模式：自訂專案名稱")
    parser.add_argument("--out-html", type=str, default=None, help="批次模式：輸出獨立離線 HTML 報告路徑")
    parser.add_argument("--out-xlsx", type=str, default=None, help="批次模式：輸出 Excel 高風險清單路徑")
    parser.add_argument("--out-csv", type=str, default=None, help="批次模式：輸出 CSV 明細路徑")
    parser.add_argument("--out-json", type=str, default=None, help="批次模式：輸出分析 JSON 路徑")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if args.analyze:
        return _run_batch_cli(args)

    state = WorkbenchState()
    server, port, _ = start_http_server(host="127.0.0.1", port=args.port, state=state)
    url = f"http://127.0.0.1:{port}/"
    try:
        print(f"Listening on {url}", flush=True)
    except OSError:
        pass

    try:
        if args.headless:
            try:
                threading.Event().wait()
            except KeyboardInterrupt:
                return 0
        elif args.browser:
            webbrowser.open(url)
            try:
                threading.Event().wait()
            except KeyboardInterrupt:
                return 0
        else:
            try:
                import webview
            except Exception:
                webbrowser.open(url)
                try:
                    threading.Event().wait()
                except KeyboardInterrupt:
                    return 0
                return 0

            width, height, min_size = _initial_window_size()
            bridge_api = DesktopBridgeApi()
            window = webview.create_window(
                title="Riskora — 資料庫檢索與 BOM 風險核對",
                url=url,
                width=max(width, 1320),
                height=max(height, 840),
                min_size=(1024, 680),
                background_color="#edf2fb",
            )
            bridge_api.window = window
            window.expose(bridge_api.browse_excel)
            webview.start(private_mode=False)
            return 0
    finally:
        server.shutdown()
        server.server_close()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
