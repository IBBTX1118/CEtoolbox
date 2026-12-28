"""Offline RD report exporters (zero-CDN HTML, 3-sheet XLSX, UTF-8-SIG CSV) with R4 write guard."""

from __future__ import annotations

import base64
import csv
import datetime as dt
import html
import io
import json
import os
import re
from collections import defaultdict
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .checklist_repo import (
    CHECKLIST_DIR,
    DEFAULT_ASSETS_DIR,
    DEFAULT_JSON_PATH,
    DEFAULT_SSOT_XLSX,
    IS_FROZEN,
    REPO_ROOT,
    WORKBENCH_DIR,
)

if IS_FROZEN:
    _APP_DIR = Path(sys.executable).resolve().parent
    DEFAULT_EXPORTS_DIR = _APP_DIR / "exports"
else:
    DEFAULT_EXPORTS_DIR = WORKBENCH_DIR / "exports"
PROTECTED_WORKBOOKS_DIR = (REPO_ROOT / "Partvera" / "workbooks").resolve()
PROTECTED_ORIGINAL_XLSM = (
    CHECKLIST_DIR / "archive" / "CE Design Review Checklist -Material Application_S.xlsm"
).resolve()
PROTECTED_SSOT_XLSX = DEFAULT_SSOT_XLSX.resolve()
PROTECTED_CHECKLIST_JSON = DEFAULT_JSON_PATH.resolve()


def _is_under_dir(target: Path, protected_dir: Path) -> bool:
    t_norm = os.path.normcase(str(target.resolve()))
    p_norm = os.path.normcase(str(protected_dir.resolve()))
    return t_norm == p_norm or t_norm.startswith(p_norm + os.sep)


def validate_export_path(out_path: str | Path) -> Path:
    """Resolve export path and block writes to protected workbooks, SSOT Excel, and cache JSON."""
    resolved = Path(out_path).resolve()
    if _is_under_dir(resolved, PROTECTED_WORKBOOKS_DIR):
        raise PermissionError(
            f"禁止寫入唯讀保護目錄 Partvera\\workbooks：{resolved}"
        )
    resolved_nc = os.path.normcase(str(resolved))
    if resolved_nc == os.path.normcase(str(PROTECTED_ORIGINAL_XLSM)):
        raise PermissionError(
            f"禁止覆寫原始備份工作簿：{resolved}"
        )
    if resolved_nc == os.path.normcase(str(PROTECTED_SSOT_XLSX)):
        raise PermissionError(
            f"禁止覆寫 SSOT Checklist Excel：{resolved}"
        )
    if resolved_nc == os.path.normcase(str(PROTECTED_CHECKLIST_JSON)):
        raise PermissionError(
            f"禁止覆寫 Checklist 快取檔：{resolved}"
        )
    return resolved


def default_export_path(project_name: str, fmt: str) -> Path:
    """Build a safe default export path under CE_Checklist_Workbench/exports/."""
    DEFAULT_EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    ext = fmt.lower().lstrip(".")
    if ext not in ("html", "xlsx", "csv", "json"):
        raise ValueError(f"不支援的匯出格式：{fmt}")
    safe_name = re.sub(r"[^\w\-\u4e00-\u9fff]+", "_", (project_name or "").strip()).strip("_")
    if not safe_name:
        safe_name = "CE_Risk_Report"
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    return DEFAULT_EXPORTS_DIR / f"{safe_name}_{stamp}.{ext}"


_FORMULA_TRIGGER_CHARS = ("=", "+", "@", "\t", "\r", "\n")
_FORMULA_DASH_RE = re.compile(
    r"^-\s*(?:\(|[A-Za-z_][A-Za-z0-9_.]*[\s(|+\-*/^&!=]|\d+(?:\.\d+)?\s*[+\-*/^(&|=])"
)


def _safe_spreadsheet_cell(val: Any) -> Any:
    """Neutralize spreadsheet formula injection while preserving numbers and normal negative text (e.g. -20°C)."""
    if not isinstance(val, str) or not val:
        return val
    stripped = val.lstrip(" \t\r\n")
    if (
        val[0] in _FORMULA_TRIGGER_CHARS
        or (stripped and stripped[0] in ("=", "+", "@"))
        or _FORMULA_DASH_RE.match(stripped or val)
    ):
        return "'" + val
    return val


def _esc(val: Any) -> str:
    return html.escape(str(val or ""), quote=True)


def _nl2br(val: Any) -> str:
    return _esc(val).replace("\n", "<br>")


def _load_image_data_uri(rel_path: str, assets_dir: Path) -> str | None:
    fname = Path(rel_path).name
    candidate = assets_dir / fname
    if not candidate.is_file():
        return None
    raw = candidate.read_bytes()
    b64 = base64.b64encode(raw).decode("ascii")
    return f"data:image/png;base64,{b64}"


def _build_part_centric_list(risks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Group findings by BOM/Test Plan part for the '依 BOM 料件檢視' toggle."""
    grouped: dict[tuple[str, str, str], dict[str, Any]] = {}
    for r in risks:
        for mp in r.get("matched_parts", []):
            key = (
                mp.get("part_number", "") or f"row-{mp.get('sheet','')}-{mp.get('row',0)}",
                mp.get("drawing_no", ""),
                mp.get("part_name", ""),
            )
            entry = grouped.get(key)
            if entry is None:
                entry = {
                    "part_number": mp.get("part_number", "") or "—",
                    "drawing_no": mp.get("drawing_no", "") or "—",
                    "part_name": mp.get("part_name", "") or "—",
                    "part_type": mp.get("part_type", "") or "—",
                    "material_spec": mp.get("material_spec", "") or "—",
                    "finish_process": mp.get("finish_process", "") or "—",
                    "color": mp.get("color", "") or "—",
                    "cosmetic_part": mp.get("cosmetic_part", "") or "—",
                    "test_plan_status": mp.get("test_plan_status", ""),
                    "highest_risk": mp.get("part_risk_level", r.get("risk_level", "Medium")),
                    "is_pending_ce": bool(r.get("is_pending_ce")),
                    "owners": set(_owner_roles_of(r)),
                    "items": [],
                    "missing_tests": [],
                }
                grouped[key] = entry
            entry["owners"].update(_owner_roles_of(r))
            if r.get("is_pending_ce"):
                entry["is_pending_ce"] = True
            _rank = {"High": 0, "Medium": 1, "Info": 2}
            cand_lvl = mp.get("part_risk_level") or r.get("risk_level", "Medium")
            if _rank.get(cand_lvl, 1) < _rank.get(entry["highest_risk"], 1):
                entry["highest_risk"] = cand_lvl
            if _rank.get(r.get("risk_level", "Medium"), 1) < _rank.get(entry["highest_risk"], 1):
                entry["highest_risk"] = r.get("risk_level", "Medium")
            entry["items"].append(
                {
                    "sn": r["sn"],
                    "category_name": r["category_name"],
                    "risk_level": mp.get("part_risk_level", r.get("risk_level", "Medium")),
                    "check_point": r.get("check_point", ""),
                    "reasons": mp.get("match_reasons", []),
                    "missing_tests": mp.get("missing_tests", []),
                }
            )
            for mt in mp.get("missing_tests", []):
                if mt not in entry["missing_tests"]:
                    entry["missing_tests"].append(mt)

    out = list(grouped.values())
    _rank = {"High": 0, "Medium": 1, "Info": 2}
    out.sort(key=lambda x: (_rank.get(x["highest_risk"], 1), -len(x["items"]), x["part_name"]))
    return out


def _owner_roles_of(risk: dict[str, Any]) -> list[str]:
    raw = risk.get("owner_roles") or risk.get("default_owners") or []
    if isinstance(raw, str):
        return [t.strip().upper() for t in re.split(r"[,、/;\s]+", raw) if t.strip()]
    return [str(x).strip().upper() for x in raw if str(x).strip()]


def build_summary_text(
    analysis_result: dict[str, Any],
    project_name: str = "",
) -> str:
    """Build concise plain-text summary grouped by RD role for Email / Teams sharing."""
    summary = analysis_result.get("project_summary", {})
    risks = analysis_result.get("risks", [])
    proj_title = (
        project_name.strip()
        or summary.get("project_name")
        or summary.get("bom_file")
        or summary.get("test_plan_file")
        or "CE Design Review"
    )
    high_cnt = sum(1 for r in risks if r.get("risk_level") == "High")
    med_cnt = sum(1 for r in risks if r.get("risk_level") == "Medium")
    info_cnt = sum(1 for r in risks if r.get("risk_level") == "Info")
    gap_cnt = sum(1 for r in risks if r.get("missing_tests"))
    lines = [
        f"【CE Design Review 風險摘要】{proj_title}",
        f"產出時間：{dt.datetime.now().strftime('%Y-%m-%d %H:%M')}",
        f"Highlight 項目：{len(risks)} 項（High: {high_cnt} / Medium: {med_cnt} / Info: {info_cnt} / 具測試缺口: {gap_cnt}）",
    ]
    if summary.get("bom_file"):
        lines.append(f"來源 BOM：{summary['bom_file']}")
    if summary.get("test_plan_file"):
        lines.append(f"測試計畫：{summary['test_plan_file']}")
    lines.append("")

    if not risks:
        lines.append("（目前無已 Highlight 之風險項目）")
        return "\n".join(lines)

    by_role: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in risks:
        roles = _owner_roles_of(r) or ["CE"]
        for role in roles:
            by_role[role].append(r)

    role_order = ["ME", "EE", "CMF", "SQE", "ID", "PKG", "CE"]
    ordered_roles = [r for r in role_order if r in by_role] + sorted(
        r for r in by_role if r not in role_order
    )

    for role in ordered_roles:
        role_risks = by_role[role]
        lines.append(f"■ {role} 團隊（{len(role_risks)} 項）")
        for r in role_risks:
            lvl = r.get("risk_level", "Medium")
            sn = r.get("sn", "")
            cp = r.get("check_point", "").replace("\n", " ")
            parts = r.get("matched_parts", [])
            sample_parts = "、".join(
                f"{(mp.get('part_name') or mp.get('part_number') or '—')}"
                for mp in parts[:3]
            )
            if len(parts) > 3:
                sample_parts += f" 等 {len(parts)} 筆"
            lines.append(f"  - [{lvl}] {sn} {cp}（料件：{sample_parts or '—'}）")
            if r.get("missing_tests"):
                lines.append(f"      測試缺口：{'、'.join(r['missing_tests'])}")
            if r.get("suggested_tests"):
                sug = str(r["suggested_tests"]).replace("\n", " / ")
                if len(sug) > 120:
                    sug = sug[:117] + "…"
                lines.append(f"      建議驗證：{sug}")
            if r.get("ce_action_note"):
                lines.append(f"      CE 備註：{str(r['ce_action_note']).replace(chr(10), ' ')}")
        lines.append("")

    lines.append("※ 完整失效機理、參考標準與附圖請詳見隨附之離線 HTML 摘要報告或 Excel 檢核表。")
    return "\n".join(lines).strip()


def render_html_bytes(
    analysis_result: dict[str, Any],
    project_name: str = "",
    assets_dir: Path | None = None,
    part_thumbnails: dict[str, str] | None = None,
) -> bytes:
    """Render a standalone zero-CDN offline HTML report styled with corporate palette & RD filters."""
    summary = analysis_result.get("project_summary", {})
    risks = analysis_result.get("risks", [])
    resolved_assets = Path(assets_dir) if assets_dir is not None else DEFAULT_ASSETS_DIR
    thumb_map = part_thumbnails or {}

    proj_title = project_name.strip() or summary.get("bom_file") or summary.get("test_plan_file") or "CE 新專案風險檢核報告"
    generated_at = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Pre-encode any referenced images once
    img_cache: dict[str, str] = {}
    for r in risks:
        for rel in r.get("images", []):
            if rel not in img_cache:
                uri = _load_image_data_uri(rel, resolved_assets)
                if uri:
                    img_cache[rel] = uri

    part_groups = _build_part_centric_list(risks)

    # Collect unique RD roles across risks for filter pills
    role_counts: dict[str, int] = defaultdict(int)
    for r in risks:
        for role in _owner_roles_of(r) or ["CE"]:
            role_counts[role] += 1
    role_order = ["ME", "EE", "CMF", "SQE", "ID", "PKG", "CE"]
    ordered_roles = [ro for ro in role_order if ro in role_counts] + sorted(
        ro for ro in role_counts if ro not in role_order
    )
    # Deduplicate thumbnail data URIs across rows (prevents 70-80% HTML bloat)
    thumb_id_by_uri: dict[str, str] = {}
    thumb_dict: dict[str, str] = {}
    def _thumb_ref(uri: str | None) -> str:
        if not uri:
            return ""
        tid = thumb_id_by_uri.get(uri)
        if tid is None:
            tid = f"t{len(thumb_id_by_uri)}"
            thumb_id_by_uri[uri] = tid
            thumb_dict[tid] = uri
        return tid

    role_btns_html = "".join(
        f'<button class="btn" data-role="{_esc(ro)}">{_esc(ro)} ({role_counts[ro]})</button>'
        for ro in ordered_roles
    )

    # Render Checklist SN cards
    sn_cards_html: list[str] = []
    for r in risks:
        lvl = r.get("risk_level", "Medium")
        lvl_cls = "risk-high" if lvl == "High" else ("risk-info" if lvl == "Info" else "risk-medium")
        is_pending = bool(r.get("is_pending_ce"))
        missing_tests = r.get("missing_tests", [])
        covered_tests = r.get("covered_tests", [])
        has_gap = bool(missing_tests)
        owners = _owner_roles_of(r) or ["CE"]
        owners_badges = "".join(
            f'<span class="badge badge-blue">RD: {_esc(ro)}</span>' for ro in owners
        )

        gap_badges = "".join(
            f'<span class="badge badge-rose">缺口: {_esc(t)}</span>' for t in missing_tests
        )
        cov_badges = "".join(
            f'<span class="badge badge-teal">已測: {_esc(t)}</span>' for t in covered_tests
        )
        pending_badge = (
            f'<span class="badge badge-amber">{_esc(r.get("review_status", "[待CE確認]"))}</span>'
            if is_pending
            else '<span class="badge badge-lime">已確認</span>'
        )

        img_blocks = []
        for rel in r.get("images", []):
            if rel in img_cache:
                img_blocks.append(
                    f'<div class="lesson-img"><img src="{img_cache[rel]}" alt="{_esc(r["sn"])} 參考圖示"></div>'
                )

        parts_rows = []
        for mp in r.get("matched_parts", []):
            mp_missing = ", ".join(mp.get("missing_tests", [])) or "—"
            tp_status = mp.get("test_plan_status", "")
            tp_badge_cls = "badge-teal" if tp_status == "matched" else ("badge-amber" if "未列" in tp_status else "badge-blue")
            pkey = mp.get("part_key") or f"{mp.get('sheet','')}::{mp.get('row',0)}"
            thumb_tid = _thumb_ref(thumb_map.get(pkey))
            thumb_html = (
                f'<img data-thumb="{thumb_tid}" alt="縮圖" style="width:42px;height:42px;object-fit:contain;border-radius:6px;border:1px solid #d4dfee;background:#fff;margin-right:8px;vertical-align:middle;">'
                if thumb_tid
                else ""
            )
            parts_rows.append(
                f"""<tr>
                    <td><code>{_esc(mp.get('part_number') or '—')}</code></td>
                    <td>{_esc(mp.get('drawing_no') or '—')}</td>
                    <td>{thumb_html}<span style="vertical-align:middle;display:inline-block;"><strong>{_esc(mp.get('part_name') or '—')}</strong><div class="sub">{_esc(mp.get('sheet',''))} #{mp.get('row','')}</div></span></td>
                    <td>{_esc(mp.get('material_spec') or '—')}</td>
                    <td>{_esc(mp.get('finish_process') or '—')}</td>
                    <td>{_esc(mp.get('cosmetic_part') or '—')}</td>
                    <td>{_esc('；'.join(mp.get('match_reasons', [])))}</td>
                    <td><span class="badge {tp_badge_cls}">{_esc(tp_status or '—')}</span></td>
                    <td class="{'text-rose' if mp.get('missing_tests') else 'text-muted'}">{_esc(mp_missing)}</td>
                </tr>"""
            )

        search_blob = " ".join(
            [
                str(r.get("sn", "")),
                str(r.get("category_name", "")),
                str(r.get("part_scenario", "")),
                str(r.get("check_point", "")),
                str(r.get("failure_risk", "")),
                str(r.get("lesson_learn", "")),
                str(r.get("industrial_standards", "")),
                str(r.get("reference_models", "")),
                " ".join(owners),
                " ".join(mp.get("part_number", "") + " " + mp.get("part_name", "") + " " + mp.get("material_spec", "") for mp in r.get("matched_parts", [])),
            ]
        ).lower()

        action_note_html = (
            f'<div class="action-box"><strong>CE Action 備註：</strong>{_nl2br(r.get("ce_action_note"))}</div>'
            if r.get("ce_action_note")
            else ""
        )

        sn_cards_html.append(
            f"""<article class="risk-card {lvl_cls}" data-level="{_esc(lvl)}" data-gap="{'1' if has_gap else '0'}" data-pending="{'1' if is_pending else '0'}" data-owners="{_esc(','.join(owners))}" data-search="{_esc(search_blob)}">
                <header class="risk-head">
                    <div class="risk-title-group">
                        <span class="sn-pill">{_esc(r['sn'])}</span>
                        <span class="badge {'badge-rose' if lvl == 'High' else ('badge-amber' if lvl == 'Medium' else 'badge-blue')}">{_esc(lvl)} Risk</span>
                        <span class="badge badge-purple">{_esc(r.get('category_name',''))}</span>
                        {owners_badges}
                        {pending_badge}
                        <span class="badge badge-blue">受影響料件 {len(r.get('matched_parts',[]))} 筆</span>
                    </div>
                    <h3 class="risk-cp">{_esc(r.get('part_scenario',''))} — {_esc(r.get('check_point',''))}</h3>
                    <div class="risk-meta">
                        <span><strong>材質細項：</strong>{_esc(r.get('material_detail',''))}</span>
                        <span><strong>製程/表面處理：</strong>{_esc(r.get('process_finish',''))}</span>
                        <span><strong>參考型號：</strong>{_esc(r.get('reference_models') or '—')}</span>
                    </div>
                </header>
                <div class="risk-grid">
                    <div class="info-box">
                        <div class="box-label">風險失效 (Failure Risk)</div>
                        <div class="box-body">{_nl2br(r.get('failure_risk') or '—')}</div>
                    </div>
                    <div class="info-box">
                        <div class="box-label">建議驗證測試 &amp; 覆蓋狀態</div>
                        <div class="box-body">{_nl2br(r.get('suggested_tests') or '（待CE確認）')}</div>
                        <div class="badge-wrap">{gap_badges}{cov_badges}</div>
                    </div>
                    <div class="info-box">
                        <div class="box-label">工業標準 (Industrial Standards)</div>
                        <div class="box-body">{_nl2br(r.get('industrial_standards') or '（待CE確認）')}</div>
                    </div>
                    <div class="info-box">
                        <div class="box-label">設計 / 檢驗準則 (Design Criteria)</div>
                        <div class="box-body">{_nl2br(r.get('design_criteria') or '（待CE確認）')}</div>
                    </div>
                </div>
                {action_note_html}
                <details class="lesson-details">
                    <summary>失效機制 / 過往案例說明 (Lesson Learn)</summary>
                    <div class="lesson-body">
                        <div>{_nl2br(r.get('lesson_learn') or '（無原註解記錄，待 CE 補充）')}</div>
                        {''.join(img_blocks)}
                    </div>
                </details>
                <details class="parts-details" open>
                    <summary>受影響 BOM / Test Plan 料件明細 ({len(r.get('matched_parts',[]))})</summary>
                    <div class="table-wrap">
                        <table class="data-table">
                            <thead>
                                <tr>
                                    <th>料號</th><th>圖號</th><th>品名 / 來源</th><th>材質規格</th>
                                    <th>表面處理</th><th>外觀件</th><th>觸發原因</th><th>Test Plan</th><th>缺口測項</th>
                                </tr>
                            </thead>
                            <tbody>{''.join(parts_rows)}</tbody>
                        </table>
                    </div>
                </details>
            </article>"""
        )

    # Render Part-Centric View
    part_cards_html: list[str] = []
    for pg in part_groups:
        lvl = pg["highest_risk"]
        lvl_badge_cls = "badge-rose" if lvl == "High" else ("badge-blue" if lvl == "Info" else "badge-amber")
        card_cls = "risk-high" if lvl == "High" else ("risk-info" if lvl == "Info" else "risk-medium")
        pg_owners = sorted(pg.get("owners") or ["CE"])
        pg_has_gap = bool(pg.get("missing_tests"))
        pg_pending = bool(pg.get("is_pending_ce"))
        pg_search = " ".join(
            [
                str(pg.get("part_number", "")),
                str(pg.get("drawing_no", "")),
                str(pg.get("part_name", "")),
                str(pg.get("material_spec", "")),
                str(pg.get("finish_process", "")),
                " ".join(pg_owners),
                " ".join(it["sn"] + " " + it["check_point"] for it in pg["items"]),
            ]
        ).lower()
        items_li = "".join(
            f'<li><span class="sn-pill">{_esc(it["sn"])}</span> '
            f'<span class="badge {"badge-rose" if it["risk_level"]=="High" else ("badge-blue" if it["risk_level"]=="Info" else "badge-amber")}">{_esc(it["risk_level"])}</span> '
            f'<strong>{_esc(it["check_point"])}</strong> — <span class="sub">{_esc("；".join(it["reasons"]))}</span>'
            + (f' <span class="badge badge-rose">缺口: {_esc(", ".join(it["missing_tests"]))}</span>' if it["missing_tests"] else "")
            + "</li>"
            for it in pg["items"]
        )
        part_cards_html.append(
            f"""<article class="risk-card {card_cls}" data-level="{_esc(lvl)}" data-gap="{'1' if pg_has_gap else '0'}" data-pending="{'1' if pg_pending else '0'}" data-owners="{_esc(','.join(pg_owners))}" data-search="{_esc(pg_search)}">
                <header class="risk-head">
                    <div class="risk-title-group">
                        <span class="badge {lvl_badge_cls}">{_esc(lvl)} Risk</span>
                        <span class="badge badge-purple">{_esc(pg['part_type'])}</span>
                        <span class="badge badge-blue">命中 {len(pg['items'])} 項 Checklist</span>
                        {f'<span class="badge badge-teal">Test Plan: {_esc(pg["test_plan_status"])}</span>' if pg['test_plan_status'] else ''}
                    </div>
                    <h3 class="risk-cp">{_esc(pg['part_name'])} <small><code>{_esc(pg['part_number'])}</code> | 圖號: {_esc(pg['drawing_no'])}</small></h3>
                    <div class="risk-meta">
                        <span><strong>材質：</strong>{_esc(pg['material_spec'])}</span>
                        <span><strong>表面處理：</strong>{_esc(pg['finish_process'])}</span>
                        <span><strong>顏色：</strong>{_esc(pg['color'])}</span>
                        <span><strong>外觀件：</strong>{_esc(pg['cosmetic_part'])}</span>
                    </div>
                </header>
                <ul class="part-risk-list">{items_li}</ul>
            </article>"""
        )

    bom_info = _esc(summary.get("bom_file") or "—")
    tp_info = _esc(summary.get("test_plan_file") or "未匯入")
    cov_note = _esc(summary.get("coverage_note") or "")

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>CE 高風險檢核報告 — {_esc(proj_title)}</title>
<style>
  :root {{
    --merry-ink: #333F48;
    --merry-ink-muted: #5C6B77;
    --merry-white: #FFFFFF;
    --merry-purple: #582C83;
    --merry-blue: #0071F8;
    --accent-teal: #00A3AD;
    --accent-amber: #F6B700;
    --accent-rose: #F0416E;
    --accent-lime: #A9C23B;
    --surface-subtle: #F5F7FA;
    --border-light: #DCE3EC;
    --bg-page: #EEF2F7;
    --font-sans: 'Microsoft JhengHei', '微軟正黑體', 'Segoe UI', 'PingFang TC', Arial, sans-serif;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: var(--font-sans);
    color: var(--merry-ink);
    background: var(--bg-page);
    line-height: 1.55;
    font-size: 14px;
  }}
  .top-bar {{
    height: 10px;
    background: linear-gradient(90deg, var(--merry-purple) 0%, var(--merry-blue) 55%, var(--accent-teal) 100%);
  }}
  .container {{
    max-width: 1320px;
    margin: 0 auto;
    padding: 24px 20px 56px;
  }}
  .report-header {{
    background: var(--merry-white);
    border: 1px solid var(--border-light);
    border-radius: 12px;
    padding: 22px 26px;
    margin-bottom: 20px;
    box-shadow: 0 4px 16px rgba(20, 34, 52, 0.06);
  }}
  .report-kicker {{
    font-size: 12px;
    font-weight: 700;
    letter-spacing: 0.1em;
    color: var(--merry-purple);
    text-transform: uppercase;
    margin-bottom: 4px;
  }}
  .report-title {{
    margin: 0 0 8px;
    font-size: 26px;
    font-weight: 700;
    color: var(--merry-ink);
  }}
  .report-meta {{
    display: flex;
    flex-wrap: wrap;
    gap: 16px 28px;
    color: var(--merry-ink-muted);
    font-size: 13px;
  }}
  .kpi-row {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
    gap: 14px;
    margin-bottom: 20px;
  }}
  .kpi-card {{
    background: var(--merry-white);
    border: 1px solid var(--border-light);
    border-left: 5px solid var(--merry-blue);
    border-radius: 8px;
    padding: 14px 18px;
  }}
  .kpi-card.is-rose {{ border-left-color: var(--accent-rose); }}
  .kpi-card.is-purple {{ border-left-color: var(--merry-purple); }}
  .kpi-card.is-teal {{ border-left-color: var(--accent-teal); }}
  .kpi-card.is-amber {{ border-left-color: var(--accent-amber); }}
  .kpi-label {{ font-size: 12.5px; font-weight: 600; color: var(--merry-ink-muted); }}
  .kpi-value {{ font-size: 28px; font-weight: 700; margin: 4px 0 2px; font-variant-numeric: tabular-nums; }}
  .kpi-sub {{ font-size: 12px; color: var(--merry-ink-muted); }}
  .toolbar {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    background: var(--merry-white);
    border: 1px solid var(--border-light);
    border-radius: 10px;
    padding: 12px 16px;
    margin-bottom: 18px;
    position: sticky;
    top: 8px;
    z-index: 10;
    box-shadow: 0 4px 12px rgba(20, 34, 52, 0.06);
  }}
  .btn-group {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
  .btn {{
    border: 1px solid var(--border-light);
    background: var(--surface-subtle);
    color: var(--merry-ink);
    padding: 6px 12px;
    border-radius: 6px;
    cursor: pointer;
    font-family: inherit;
    font-size: 13px;
    font-weight: 600;
  }}
  .btn.active {{
    background: var(--merry-blue);
    border-color: var(--merry-blue);
    color: #fff;
  }}
  .search-input {{
    padding: 6px 12px;
    border: 1px solid var(--border-light);
    border-radius: 6px;
    min-width: 240px;
    font-family: inherit;
    font-size: 13px;
  }}
  .risk-card {{
    background: var(--merry-white);
    border: 1px solid var(--border-light);
    border-top: 4px solid var(--merry-blue);
    border-radius: 10px;
    padding: 18px 20px;
    margin-bottom: 16px;
    box-shadow: 0 2px 8px rgba(20, 34, 52, 0.04);
    break-inside: avoid;
  }}
  .risk-card.risk-high {{ border-top-color: var(--accent-rose); }}
  .risk-card.risk-medium {{ border-top-color: var(--accent-amber); }}
  .risk-title-group {{ display: flex; flex-wrap: wrap; gap: 6px; align-items: center; margin-bottom: 8px; }}
  .sn-pill {{
    display: inline-block;
    background: var(--merry-ink);
    color: #fff;
    font-weight: 700;
    padding: 2px 9px;
    border-radius: 5px;
    font-size: 12.5px;
  }}
  .badge {{
    display: inline-block;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    line-height: 1.4;
  }}
  .badge-blue {{ background: rgba(0, 113, 248, 0.12); color: #0055BD; }}
  .badge-purple {{ background: rgba(88, 44, 131, 0.12); color: #582C83; }}
  .badge-teal {{ background: rgba(0, 163, 173, 0.14); color: #00777E; }}
  .badge-amber {{ background: rgba(246, 183, 0, 0.22); color: #7C5800; }}
  .badge-lime {{ background: rgba(169, 194, 59, 0.22); color: #4A5D0A; }}
  .badge-rose {{ background: rgba(240, 65, 110, 0.14); color: #B81D48; }}
  .risk-cp {{ margin: 4px 0 8px; font-size: 17px; color: var(--merry-ink); }}
  .risk-meta {{ display: flex; flex-wrap: wrap; gap: 10px 22px; font-size: 12.5px; color: var(--merry-ink-muted); margin-bottom: 12px; }}
  .risk-grid {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; margin-bottom: 12px; }}
  .info-box {{
    background: var(--surface-subtle);
    border: 1px solid var(--border-light);
    border-radius: 8px;
    padding: 10px 13px;
  }}
  .box-label {{ font-size: 12px; font-weight: 700; color: var(--merry-purple); margin-bottom: 4px; }}
  .box-body {{ font-size: 13px; color: var(--merry-ink); }}
  .badge-wrap {{ display: flex; flex-wrap: wrap; gap: 5px; margin-top: 8px; }}
  .action-box {{
    background: rgba(0, 113, 248, 0.07);
    border-left: 4px solid var(--merry-blue);
    padding: 8px 12px;
    border-radius: 4px;
    margin-bottom: 10px;
    font-size: 13px;
  }}
  details {{
    margin-top: 10px;
    border: 1px solid var(--border-light);
    border-radius: 8px;
    background: #FCFDFF;
  }}
  details > summary {{
    cursor: pointer;
    padding: 9px 13px;
    font-weight: 700;
    font-size: 13px;
    color: var(--merry-ink);
    background: var(--surface-subtle);
    border-radius: 7px;
  }}
  .lesson-body {{ padding: 12px 14px; font-size: 13px; color: var(--merry-ink); }}
  .lesson-img img {{ max-width: 100%; margin-top: 10px; border: 1px solid var(--border-light); border-radius: 6px; }}
  .table-wrap {{ overflow-x: auto; padding: 8px; }}
  .data-table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  .data-table thead th {{
    background: var(--merry-ink);
    color: #fff;
    text-align: left;
    padding: 8px 10px;
    font-weight: 700;
    white-space: nowrap;
  }}
  .data-table tbody td {{
    padding: 8px 10px;
    border-bottom: 1px solid var(--border-light);
    vertical-align: top;
  }}
  .data-table tbody tr:nth-child(even) {{ background: var(--surface-subtle); }}
  .sub {{ font-size: 11.5px; color: var(--merry-ink-muted); }}
  .text-rose {{ color: #B81D48; font-weight: 600; }}
  .text-muted {{ color: var(--merry-ink-muted); }}
  .part-risk-list {{ margin: 8px 0 0; padding-left: 20px; }}
  .part-risk-list li {{ margin-bottom: 6px; }}
  .hidden {{ display: none !important; }}
  @media (max-width: 820px) {{ .risk-grid {{ grid-template-columns: 1fr; }} }}
  @media print {{
    body {{ background: #fff; }}
    .toolbar {{ display: none !important; }}
    .risk-card {{ box-shadow: none; }}
    details {{ break-inside: avoid; }}
  }}
</style>
</head>
<body>
<div class="top-bar"></div>
<div class="container">
  <section class="report-header">
    <div class="report-kicker">MERRY QA / CE DESIGN REVIEW RISK REPORT</div>
    <h1 class="report-title">{_esc(proj_title)}</h1>
    <div class="report-meta">
      <span><strong>產出時間：</strong>{_esc(generated_at)}</span>
      <span><strong>BOM 檔案：</strong>{bom_info}</span>
      <span><strong>Rel. Test Plan：</strong>{tp_info}</span>
      <span><strong>覆蓋模式：</strong>{cov_note}</span>
    </div>
  </section>

  <section class="kpi-row">
    <div class="kpi-card is-rose"><div class="kpi-label">高風險 Checklist (High)</div><div class="kpi-value">{summary.get('high_risk_count', 0)}</div><div class="kpi-sub">共命中 {summary.get('matched_checklist_count', 0)} 條目</div></div>
    <div class="kpi-card is-amber"><div class="kpi-label">中風險 Checklist (Medium)</div><div class="kpi-value">{summary.get('medium_risk_count', 0)}</div><div class="kpi-sub">通用類別管控條目</div></div>
    <div class="kpi-card"><div class="kpi-label">參考檢核 (Info)</div><div class="kpi-value">{summary.get('info_risk_count', 0)}</div><div class="kpi-sub">低風險 / 提醒條目</div></div>
    <div class="kpi-card is-purple"><div class="kpi-label">測試覆蓋缺口條目</div><div class="kpi-value">{summary.get('test_gap_count', 0)}</div><div class="kpi-sub">未列於 Test Plan：{summary.get('join_unlisted_parts', 0)} 料件</div></div>
    <div class="kpi-card is-teal"><div class="kpi-label">評估料件數 (去重 / 總列)</div><div class="kpi-value">{summary.get('unique_parts_evaluated', 0)}</div><div class="kpi-sub">原始列數：{summary.get('total_parts', 0)} ｜ 待CE確認：{summary.get('pending_ce_risk_count', 0)}</div></div>
  </section>

  <section class="toolbar">
    <div class="btn-group">
      <button class="btn active" data-view="sn" onclick="setView('sn')">依 Checklist SN 檢視</button>
      <button class="btn" data-view="part" onclick="setView('part')">依 BOM 料件檢視 ({len(part_groups)})</button>
      <span style="margin:0 4px;color:#CBD5E1;">|</span>
      <button class="btn active" data-filter="all" onclick="setFilter('all')">全部風險 ({len(risks)})</button>
      <button class="btn" data-filter="High" onclick="setFilter('High')">僅 High</button>
      <button class="btn" data-filter="gap" onclick="setFilter('gap')">僅看測試缺口</button>
      <button class="btn" data-filter="pending" onclick="setFilter('pending')">僅看待CE確認</button>
    </div>
    <div class="btn-group">
      <button class="btn active" data-role="ALL">全部 RD</button>
      {role_btns_html}
    </div>
    <div class="btn-group">
      <input class="search-input" type="search" id="qInput" placeholder="搜尋 SN / 料號 / 材質 / 失效..." oninput="applyFilters()">
      <button class="btn" onclick="toggleAllLessons(true)">展開所有案例</button>
      <button class="btn" onclick="toggleAllLessons(false)">收合案例</button>
    </div>
  </section>

  <main id="view-sn">
    {''.join(sn_cards_html) if sn_cards_html else '<div class="report-header">未偵測到命中之風險項目。</div>'}
  </main>

  <main id="view-part" class="hidden">
    {''.join(part_cards_html) if part_cards_html else '<div class="report-header">無受影響料件。</div>'}
  </main>
</div>

<script>
  const THUMB_MAP = {json.dumps(thumb_dict, ensure_ascii=False)};
  document.querySelectorAll('img[data-thumb]').forEach(el => {{
    const uri = THUMB_MAP[el.dataset.thumb];
    if (uri) el.src = uri;
  }});
  document.querySelectorAll('[data-role]').forEach(btn => {{
    btn.addEventListener('click', () => setRole(btn.dataset.role));
  }});
  let currentFilter = 'all';
  let currentRole = 'ALL';
  function setView(mode) {{
    document.getElementById('view-sn').classList.toggle('hidden', mode !== 'sn');
    document.getElementById('view-part').classList.toggle('hidden', mode !== 'part');
    document.querySelectorAll('[data-view]').forEach(b => b.classList.toggle('active', b.dataset.view === mode));
    applyFilters();
  }}
  function setFilter(f) {{
    currentFilter = f;
    document.querySelectorAll('[data-filter]').forEach(b => b.classList.toggle('active', b.dataset.filter === f));
    applyFilters();
  }}
  function setRole(role) {{
    currentRole = role;
    document.querySelectorAll('[data-role]').forEach(b => b.classList.toggle('active', b.dataset.role === role));
    applyFilters();
  }}
  function applyFilters() {{
    const q = (document.getElementById('qInput').value || '').trim().toLowerCase();
    document.querySelectorAll('.risk-card[data-level]').forEach(card => {{
      let show = true;
      if (currentFilter === 'High') show = card.dataset.level === 'High';
      else if (currentFilter === 'gap') show = card.dataset.gap === '1';
      else if (currentFilter === 'pending') show = card.dataset.pending === '1';
      if (show && currentRole !== 'ALL') {{
        const owners = (card.dataset.owners || '').split(',').map(s => s.trim());
        show = owners.includes(currentRole);
      }}
      if (show && q) show = (card.dataset.search || '').includes(q);
      card.classList.toggle('hidden', !show);
    }});
  }}
  function toggleAllLessons(open) {{
    document.querySelectorAll('details.lesson-details').forEach(d => {{ d.open = open; }});
  }}
</script>
</body>
</html>
"""
    return html_doc.encode("utf-8")


def export_html(
    analysis_result: dict[str, Any],
    project_name: str = "",
    out_path: str | Path | None = None,
    assets_dir: Path | None = None,
    part_thumbnails: dict[str, str] | None = None,
) -> bytes | Path:
    data = render_html_bytes(
        analysis_result,
        project_name=project_name,
        assets_dir=assets_dir,
        part_thumbnails=part_thumbnails,
    )
    if out_path is None:
        return data
    target = validate_export_path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(data)
    return target


def export_xlsx(
    analysis_result: dict[str, Any],
    project_name: str = "",
    out_path: str | Path | None = None,
) -> bytes | Path:
    """Export 3-sheet Excel deliverable: 專案摘要, 高風險檢核清單, 受影響料件明細."""
    summary = analysis_result.get("project_summary", {})
    risks = analysis_result.get("risks", [])
    proj_title = project_name.strip() or summary.get("bom_file") or summary.get("test_plan_file") or "CE 新專案風險檢核"

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="333F48", end_color="333F48", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="微軟正黑體", size=10)
    high_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    high_font = Font(name="微軟正黑體", size=10, bold=True, color="9C0006")
    med_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    med_font = Font(name="微軟正黑體", size=10, bold=True, color="9C6500")
    thin = Side(border_style="thin", color="DCE3EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # 1. 專案摘要
    ws_sum = wb.active
    ws_sum.title = "專案摘要"
    sum_rows = [
        ("專案名稱", proj_title),
        ("產出時間", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("BOM 檔案", summary.get("bom_file") or "—"),
        ("BOM 解析分頁", ", ".join(summary.get("bom_sheets", [])) or "—"),
        ("Rel. Test Plan 檔案", summary.get("test_plan_file") or "未匯入"),
        ("Test Plan 解析分頁", ", ".join(summary.get("test_plan_sheets", [])) or "—"),
        ("測試覆蓋比對模式", f"{summary.get('coverage_mode', '')} — {summary.get('coverage_note', '')}"),
        ("評估料件數（去重 / 總列）", f"{summary.get('unique_parts_evaluated', 0)} / {summary.get('total_parts', 0)}"),
        ("命中 Checklist 條目總數", summary.get("matched_checklist_count", 0)),
        ("高風險條目數 (High)", summary.get("high_risk_count", 0)),
        ("中風險條目數 (Medium)", summary.get("medium_risk_count", 0)),
        ("參考檢核條目數 (Info)", summary.get("info_risk_count", 0)),
        ("具測試覆蓋缺口條目數", summary.get("test_gap_count", 0)),
        ("待 CE 確認條目數", summary.get("pending_ce_risk_count", 0)),
    ]
    ws_sum.column_dimensions["A"].width = 28
    ws_sum.column_dimensions["B"].width = 72
    ws_sum.cell(1, 1, "項目").fill = header_fill
    ws_sum.cell(1, 1).font = header_font
    ws_sum.cell(1, 2, "內容").fill = header_fill
    ws_sum.cell(1, 2).font = header_font
    for idx, (k, v) in enumerate(sum_rows, start=2):
        c1 = ws_sum.cell(idx, 1, _safe_spreadsheet_cell(k))
        c2 = ws_sum.cell(idx, 2, _safe_spreadsheet_cell(v))
        c1.font = Font(name="微軟正黑體", size=10, bold=True)
        c2.font = body_font
        c1.border = border
        c2.border = border
        c2.alignment = Alignment(wrap_text=True, vertical="center")

    info_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    info_font = Font(name="微軟正黑體", size=10, bold=True, color="1E4AAB")
    # Category breakdown on 專案摘要
    cat_counts: dict[str, list[int]] = defaultdict(lambda: [0, 0, 0])
    for r in risks:
        cname = r.get("category_name", "")
        lvl = r.get("risk_level", "Medium")
        if lvl == "High":
            cat_counts[cname][0] += 1
        elif lvl == "Info":
            cat_counts[cname][2] += 1
        else:
            cat_counts[cname][1] += 1
    start_cat = len(sum_rows) + 4
    for col_i, h in enumerate(("材質分類", "High 數量", "Medium 數量", "Info 數量"), start=1):
        hc = ws_sum.cell(start_cat, col_i, h)
        hc.fill = header_fill
        hc.font = header_font
    for off, (cname, (hc_n, mc_n, ic_n)) in enumerate(cat_counts.items(), start=1):
        ws_sum.cell(start_cat + off, 1, cname).border = border
        ws_sum.cell(start_cat + off, 2, hc_n).border = border
        ws_sum.cell(start_cat + off, 3, mc_n).border = border
        ws_sum.cell(start_cat + off, 4, ic_n).border = border

    # 2. 高風險檢核清單
    ws_risk = wb.create_sheet("高風險檢核清單")
    risk_headers = [
        ("SN", 10),
        ("風險等級", 12),
        ("責任RD", 14),
        ("材質分類", 14),
        ("零件/應用場景", 22),
        ("Check Point", 24),
        ("風險失效", 34),
        ("建議驗證測試", 34),
        ("測試覆蓋缺口", 30),
        ("已涵蓋測項", 26),
        ("工業標準", 24),
        ("設計/檢驗準則", 32),
        ("參考型號", 18),
        ("失效機制/Lesson Learn", 48),
        ("資料確認狀態", 26),
        ("受影響料件數", 14),
        ("受影響料件摘要", 42),
        ("CE Action 備註", 28),
    ]
    for ci, (title, w) in enumerate(risk_headers, start=1):
        cell = ws_risk.cell(1, ci, title)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_risk.column_dimensions[get_column_letter(ci)].width = w
    ws_risk.row_dimensions[1].height = 28

    for ri, r in enumerate(risks, start=2):
        all_mps = r.get("matched_parts", [])
        part_summary = "\n".join(
            f"{mp.get('part_number') or '—'} | {mp.get('part_name') or '—'}"
            for mp in all_mps[:20]
        )
        if len(all_mps) > 20:
            part_summary += f"\n…（另 {len(all_mps) - 20} 筆，詳見「受影響料件明細」）"
        owners_str = ", ".join(_owner_roles_of(r))
        vals = [
            r.get("sn", ""),
            r.get("risk_level", ""),
            owners_str,
            r.get("category_name", ""),
            r.get("part_scenario", ""),
            r.get("check_point", ""),
            r.get("failure_risk", ""),
            r.get("suggested_tests", ""),
            "\n".join(r.get("missing_tests", [])),
            "\n".join(r.get("covered_tests", [])),
            r.get("industrial_standards", ""),
            r.get("design_criteria", ""),
            r.get("reference_models", ""),
            r.get("lesson_learn", ""),
            r.get("review_status", ""),
            len(r.get("matched_parts", [])),
            part_summary,
            r.get("ce_action_note", ""),
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_risk.cell(ri, ci, _safe_spreadsheet_cell(v))
            c.font = body_font
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if ci == 2:
                if v == "High":
                    c.fill = high_fill
                    c.font = high_font
                elif v == "Info":
                    c.fill = info_fill
                    c.font = info_font
                else:
                    c.fill = med_fill
                    c.font = med_font
                c.alignment = Alignment(horizontal="center", vertical="top")
    ws_risk.freeze_panes = "A2"
    ws_risk.auto_filter.ref = f"A1:{get_column_letter(len(risk_headers))}{max(1, len(risks) + 1)}"

    # 3. 受影響料件明細
    ws_parts = wb.create_sheet("受影響料件明細")
    part_headers = [
        ("SN", 10),
        ("風險等級", 12),
        ("Checklist 分類", 14),
        ("Check Point", 24),
        ("來源分頁", 20),
        ("列號", 8),
        ("料號", 24),
        ("圖號", 16),
        ("品名", 26),
        ("Type", 14),
        ("材質規格", 30),
        ("表面處理", 28),
        ("顏色", 20),
        ("外觀件", 10),
        ("新部件", 10),
        ("比對觸發原因", 30),
        ("Test Plan 狀態", 18),
        ("已規劃測項", 28),
        ("缺口測項", 28),
    ]
    for ci, (title, w) in enumerate(part_headers, start=1):
        cell = ws_parts.cell(1, ci, title)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_parts.column_dimensions[get_column_letter(ci)].width = w
    ws_parts.row_dimensions[1].height = 28

    pr = 2
    for r in risks:
        for mp in r.get("matched_parts", []):
            vals = [
                r.get("sn", ""),
                mp.get("part_risk_level", r.get("risk_level", "")),
                r.get("category_name", ""),
                r.get("check_point", ""),
                mp.get("sheet", ""),
                mp.get("row", ""),
                mp.get("part_number", ""),
                mp.get("drawing_no", ""),
                mp.get("part_name", ""),
                mp.get("part_type", ""),
                mp.get("material_spec", ""),
                mp.get("finish_process", ""),
                mp.get("color", ""),
                mp.get("cosmetic_part", ""),
                mp.get("new_part", ""),
                "；".join(mp.get("match_reasons", [])),
                mp.get("test_plan_status", ""),
                ", ".join(mp.get("planned_tests", [])),
                ", ".join(mp.get("missing_tests", [])),
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws_parts.cell(pr, ci, _safe_spreadsheet_cell(v))
                c.font = body_font
                c.border = border
                c.alignment = Alignment(vertical="top", wrap_text=True)
                if ci == 2:
                    if v == "High":
                        c.fill = high_fill
                        c.font = high_font
                    elif v == "Info":
                        c.fill = info_fill
                        c.font = info_font
                    else:
                        c.fill = med_fill
                        c.font = med_font
            pr += 1
    ws_parts.freeze_panes = "A2"
    ws_parts.auto_filter.ref = f"A1:{get_column_letter(len(part_headers))}{max(1, pr - 1)}"

    buf = io.BytesIO()
    wb.save(buf)
    data = buf.getvalue()
    if out_path is None:
        return data
    target = validate_export_path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(data)
    return target


def export_csv(
    analysis_result: dict[str, Any],
    project_name: str = "",
    out_path: str | Path | None = None,
) -> bytes | Path:
    """Export UTF-8-SIG CSV summary of matched risks."""
    risks = analysis_result.get("risks", [])
    sio = io.StringIO()
    writer = csv.writer(sio)
    writer.writerow(
        [
            "專案名稱",
            "SN",
            "風險等級",
            "責任RD",
            "材質分類",
            "零件/應用場景",
            "Check Point",
            "風險失效",
            "建議驗證測試",
            "測試覆蓋缺口",
            "工業標準",
            "設計/檢驗準則",
            "參考型號",
            "失效機制/Lesson Learn",
            "資料確認狀態",
            "受影響料件",
            "CE Action 備註",
        ]
    )
    proj = project_name.strip() or analysis_result.get("project_summary", {}).get("bom_file", "")
    for r in risks:
        parts_str = "; ".join(
            f"{mp.get('part_number') or '—'} ({mp.get('part_name') or '—'})"
            for mp in r.get("matched_parts", [])
        )
        writer.writerow(
            [
                _safe_spreadsheet_cell(x)
                for x in [
                    proj,
                    r.get("sn", ""),
                    r.get("risk_level", ""),
                    ", ".join(_owner_roles_of(r)),
                    r.get("category_name", ""),
                    r.get("part_scenario", ""),
                    r.get("check_point", ""),
                    r.get("failure_risk", ""),
                    r.get("suggested_tests", ""),
                    "; ".join(r.get("missing_tests", [])),
                    r.get("industrial_standards", ""),
                    r.get("design_criteria", ""),
                    r.get("reference_models", ""),
                    r.get("lesson_learn", ""),
                    r.get("review_status", ""),
                    parts_str,
                    r.get("ce_action_note", ""),
                ]
            ]
        )

    data = sio.getvalue().encode("utf-8-sig")
    if out_path is None:
        return data
    target = validate_export_path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(data)
    return target
