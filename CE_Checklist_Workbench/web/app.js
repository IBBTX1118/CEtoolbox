(() => {
  "use strict";

  const ALL_RD_ROLES = ["ME", "EE", "CMF", "SQE", "ID", "PKG", "CE"];
  const state = {
    page: "db",
    dbItems: [],
    facets: {},
    selectedSn: null,
    activeCategory: "",
    // BOM Audit state
    bomFile: null,
    tpFile: null,
    analysis: null,
    auditView: "risk",
    auditLevel: "ALL",
    expandedSns: new Set(),
    highlightedSns: new Set(),
    ceNotes: {},
    ownerMap: {},
    sevMap: {},
    excludedMap: {}, // sn -> Set(part_key)
  };

  const $ = (id) => document.getElementById(id);
  const esc = (s) =>
    String(s ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");

  function toast(msg, kind = "ok") {
    const el = document.createElement("div");
    el.className = `toast ${kind}`;
    el.textContent = msg;
    $("toast-box").appendChild(el);
    setTimeout(() => el.remove(), 3200);
  }

  function showImage(src, title = "參考圖示預覽") {
    $("img-dialog-title").textContent = title;
    $("img-dialog-el").src = src;
    $("img-dialog").showModal();
  }

  /* ======================== Theme & Page Navigation ======================== */
  function setTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    localStorage.setItem("ce_theme", theme);
    const isDark = theme === "dark";
    $("btn-theme").setAttribute("aria-pressed", String(isDark));
    $("ico-moon").toggleAttribute("hidden", isDark);
    $("ico-sun").toggleAttribute("hidden", !isDark);
  }

  function switchPage(page) {
    state.page = page;
    $("keys").hidden = page !== "db";
    $("page-db").hidden = page !== "db";
    $("page-bom").hidden = page !== "bom";
    $("tab-btn-db").setAttribute("aria-selected", String(page === "db"));
    $("tab-btn-bom").setAttribute("aria-selected", String(page === "bom"));
  }

  /* ======================== Health & Facets ======================== */
  async function loadHealth() {
    try {
      const res = await fetch("/api/health");
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      $("app-version").textContent = data.version ? "v" + data.version : "";
      const chip = $("db-status-chip");
      const warn = Boolean(data.warning || data.source === "json_fallback");
      chip.classList.toggle("warn", warn);
      const count = data.checklist_count ?? data.count ?? 0;
      const srcLabel = data.source === "xlsx" ? "SSOT Excel" : "離線快取";
      $("db-status-text").textContent = `${srcLabel} · ${count} 筆`;
      chip.title = data.warning || `來源：${data.source_file || srcLabel}`;
      $("badge-db-total").textContent = String(count);
      if (data.warning) {
        $("fallback-banner").hidden = false;
        $("fallback-banner").textContent = data.warning;
      } else {
        $("fallback-banner").hidden = true;
      }
    } catch (err) {
      $("db-status-chip").classList.add("warn");
      $("db-status-text").textContent = "連線異常";
    }
  }

  function populateSelect(id, values, defaultLabel) {
    const sel = $(id);
    const prev = sel.value;
    sel.innerHTML = `<option value="">${esc(defaultLabel)}</option>` +
      (values || []).map((v) => `<option value="${esc(v)}">${esc(v)}</option>`).join("");
    if (prev && (values || []).includes(prev)) sel.value = prev;
  }

  function populateDatalist(id, values) {
    $(id).innerHTML = (values || []).map((v) => `<option value="${esc(v)}">`).join("");
  }

  const categoryIcons = {
    "": "M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM14 14h7v7h-7z",
    "金屬": "M3 15l4-8h10l4 8-4 3H7zM7 7l4 8h10M3 15h8",
    "塑膠橡膠": "M12 3l9 5-9 5-9-5zM3 12l9 5 9-5M3 16l9 5 9-5",
    "皮革編織品": "M3 7h18M3 12h18M3 17h18M7 3v18M12 3v18M17 3v18",
    "包裝": "M3 7l9-5 9 5v10l-9 5-9-5zM3 7l9 5 9-5M12 12v10M8 4l9 5",
    "線材接頭": "M8 3v5M16 3v5M5 8h14v2a7 7 0 0 1-14 0zM12 17v5",
    "PCB.FPC": "M3 4h18v16H3zM3 9h8v6h4M16 8h1M7 15h1",
    "Switch": "M8 6h8a6 6 0 0 1 0 12H8A6 6 0 0 1 8 6zM16 10a2 2 0 1 0 0 4 2 2 0 1 0 0-4",
    "EE": "M5 5h14v14H5zM9 2v3m6-3v3M9 19v3m6-3v3M2 9h3m-3 6h3M19 9h3m-3 6h3M9 9h6v6H9z",
    "輔材/膠黏劑": "M12 2Q4 12 5 15a7 7 0 0 0 14 0Q20 12 12 2zM9 15l2 2",
  };

  function syncCategories() {
    document.querySelectorAll(".cat-pill").forEach(btn => {
      const active = btn.dataset.cat === state.activeCategory;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-pressed", String(active));
    });
  }

  function renderCategoryPills(categories) {
    const wrap = $("db-cat-pills");
    const all = ["", ...(categories || [])];
    wrap.innerHTML = all
      .map((cat) => {
        const label = cat || "全部分類";
        const path = Object.hasOwn(categoryIcons, cat) ? categoryIcons[cat] : categoryIcons[""];
        return `<button class="cat-pill" type="button" data-cat="${esc(cat)}">
          <svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true"><path d="${path}"/></svg>
          ${esc(label)}</button>`;
      })
      .join("");
    syncCategories();
    wrap.querySelectorAll(".cat-pill").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeCategory = btn.dataset.cat || "";
        syncCategories();
        fetchChecklist();
      });
    });
  }

  /* ======================== PAGE 1: Database Explorer ======================== */
  function updateAdvBadge() {
    const ids = ["db-scenario", "db-material", "db-process", "db-owner", "db-severity", "db-standard", "db-ref-model"];
    const cnt = ids.filter((id) => $(id).value.trim() !== "").length;
    const badge = $("db-adv-badge");
    badge.textContent = String(cnt);
    badge.hidden = cnt === 0;
  }

  let fetchTimer = null;
  function scheduleFetchChecklist() {
    clearTimeout(fetchTimer);
    fetchTimer = setTimeout(fetchChecklist, 150);
  }

  let queryId = 0;
  async function fetchChecklist() {
    const id = ++queryId;
    updateAdvBadge();
    const params = new URLSearchParams({
      q: $("db-q").value.trim(),
      category: state.activeCategory,
      part_scenario: $("db-scenario").value,
      material: $("db-material").value,
      process: $("db-process").value,
      owner: $("db-owner").value,
      severity: $("db-severity").value,
      standard: $("db-standard").value.trim(),
      ref_model: $("db-ref-model").value.trim(),
      pending_only: $("db-pending-only").checked ? "1" : "",
    });
    try {
      const res = await fetch(`/api/checklist?${params.toString()}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (id !== queryId) return;
      state.dbItems = data.items || [];
      if (data.facets && !Object.keys(state.facets).length) {
        state.facets = data.facets;
        renderCategoryPills(data.facets.categories);
        populateSelect("db-scenario", data.facets.part_scenarios, "全部場景");
        populateSelect("db-material", data.facets.materials, "全部材質");
        populateSelect("db-process", data.facets.processes, "全部製程");
        populateSelect("db-owner", data.facets.owners || ALL_RD_ROLES, "全部角色");
        populateDatalist("db-std-list", data.facets.standards);
        populateDatalist("db-ref-list", data.facets.ref_models);
      }
      $("db-result-count").textContent = String(state.dbItems.length);
      renderDbList();
    } catch (err) {
      toast(`載入資料庫失敗：${err.message || err}`, "err");
    }
  }

  function renderDbList() {
    const body = $("db-list-body");
    body.scrollTop = 0;
    if (!state.dbItems.length) {
      renderDbDetail();
      body.innerHTML = `<div class="empty-state">找不到符合條件的條目，請試著放寬篩選關鍵字。</div>`;
      return;
    }
    if (!state.selectedSn || !state.dbItems.some((it) => it.sn === state.selectedSn)) {
      state.selectedSn = state.dbItems[0].sn;
    }
    body.innerHTML = state.dbItems
      .map((it) => {
        const active = it.sn === state.selectedSn ? "active" : "";
        const sev = it.default_severity || "Medium";
        const sevCls = sev === "High" ? "tag-high" : sev === "Medium" ? "tag-med" : "tag-info";
        const pendingTag = it.is_pending_ce ? `<span class="tag tag-med">待確認</span>` : "";
        return `
          <div class="db-row ${active}" data-sn="${esc(it.sn)}" role="button" aria-pressed="${Boolean(active)}" tabindex="${active ? 0 : -1}">
            <div>
              <div class="db-row-sn">${esc(it.sn)}</div>
              <div class="db-row-cat">${esc(it.category_name)}</div>
            </div>
            <div>
              <div class="db-row-title">${esc(it.check_point)}</div>
              <div class="db-row-sub">${esc(it.part_scenario)} · ${esc(it.material_detail)} · ${esc(it.process_finish)}</div>
            </div>
            <div class="db-row-meta">
              <span class="tag ${sevCls}">${esc(sev)}</span>
              ${pendingTag}
            </div>
          </div>`;
      })
      .join("");

    body.querySelectorAll(".db-row").forEach((row) => {
      const select = () => {
        state.selectedSn = row.dataset.sn;
        body.querySelectorAll(".db-row").forEach(r => {
          r.classList.toggle("active", r === row);
          r.setAttribute("aria-pressed", String(r === row));
          r.tabIndex = r === row ? 0 : -1;
        });
        renderDbDetail();
      };
      row.addEventListener("click", select);
      row.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          select();
        }
      });
    });
    renderDbDetail();
  }

  function renderDbDetail() {
    const item = state.dbItems.find((it) => it.sn === state.selectedSn);
    if (!item) {
      $("db-detail-empty").hidden = false;
      $("db-detail-body").hidden = true;
      return;
    }
    $("db-detail-empty").hidden = true;
    const body = $("db-detail-body");
    body.hidden = false;
    body.scrollTop = 0;

    const sev = item.default_severity || "Medium";
    const sevCls = sev === "High" ? "tag-high" : sev === "Medium" ? "tag-med" : "tag-info";
    const ownerTags = (item.default_owners || [])
      .map((o) => `<span class="tag tag-accent">RD: ${esc(o)}</span>`)
      .join("");
    const pendingBox = item.is_pending_ce
      ? `<div class="pending-callout"><strong>[待 CE 確認]</strong> ${esc((item.pending_reasons || []).join("；") || item.review_status)}</div>`
      : "";
    const imgsHtml = (item.images || []).length
      ? `<div class="detail-block"><h4>參考圖示（點擊放大）</h4><div class="ref-imgs">` +
        item.images
          .map(
            (rel) =>
              `<button class="ref-img-btn" type="button" data-img="/${esc(rel)}" data-title="${esc(item.sn)} 參考圖示"><img src="/${esc(rel)}" alt="${esc(item.sn)} 參考圖示"></button>`
          )
          .join("") +
        `</div></div>`
      : "";

    body.innerHTML = `
      <div class="detail-head">
        <div class="detail-badges">
          <span class="tag tag-neutral">${esc(item.sn)}</span>
          <span class="tag ${sevCls}">${esc(sev)}</span>
          <span class="tag tag-neutral">${esc(item.category_name)}</span>
          ${ownerTags}
          ${item.is_pending_ce ? `<span class="tag tag-med">待CE確認</span>` : `<span class="tag tag-ok">已確認</span>`}
        </div>
        <h3 class="detail-title">${esc(item.check_point)}</h3>
      </div>

      ${pendingBox}

      <div class="detail-specs">
        <div class="spec-box"><span>零件 / 應用場景</span><strong>${esc(item.part_scenario || "—")}</strong></div>
        <div class="spec-box"><span>材質細項</span><strong>${esc(item.material_detail || "—")}</strong></div>
        <div class="spec-box"><span>製程 / 表面處理</span><strong>${esc(item.process_finish || "—")}</strong></div>
      </div>

      <div class="detail-block">
        <h4>風險失效現象</h4>
        <div class="detail-text">${esc(item.failure_risk || "—")}</div>
      </div>

      ${item.lesson_learn
        ? `<div class="detail-block lesson-callout"><h4>失效機制 / 過往案例說明（Lesson Learn）</h4><div class="detail-text">${esc(item.lesson_learn)}</div></div>`
        : `<div class="detail-block"><h4>失效機制 / 過往案例說明</h4><div class="detail-text" style="color:var(--quiet);">（尚未提供說明）</div></div>`}

      <div class="detail-block">
        <h4>建議驗證測試</h4>
        <div class="detail-text">${esc(item.suggested_tests || "—")}</div>
      </div>

      <div class="detail-block">
        <h4>工業標準</h4>
        <div class="detail-text">${esc(item.industrial_standards || "—")}</div>
      </div>

      <div class="detail-block">
        <h4>設計 / 檢驗準則</h4>
        <div class="detail-text">${esc(item.design_criteria || "—")}</div>
      </div>

      <div class="detail-block">
        <h4>過往參考型號</h4>
        <div class="detail-text">${esc(item.reference_models || "—")}</div>
      </div>

      ${imgsHtml}
    `;

    body.querySelectorAll(".ref-img-btn").forEach((btn) => {
      btn.addEventListener("click", () => showImage(btn.dataset.img, btn.dataset.title));
    });
  }

  /* ======================== PAGE 2: BOM Audit & Highlight ======================== */
  function setupDropzone(zoneId, inputId, titleId, subId, clearId, pickId, setter) {
    const zone = $(zoneId);
    const input = $(inputId);
    const pick = $(pickId);
    const clear = $(clearId);

    const applyFile = (file) => {
      setter(file || null);
      if (file) {
        $(titleId).textContent = file.name;
        $(subId).textContent = `${(file.size / 1024 / 1024).toFixed(2)} MB · 已就緒`;
        clear.hidden = false;
      } else {
        $(titleId).textContent = inputId === "file-bom" ? "拖放或點擊選擇 ME BOM .xlsx" : "拖放或點擊選擇 Test Plan .xlsx";
        $(subId).textContent = inputId === "file-bom" ? "未選擇檔案" : "匯入後可自動偵測測試覆蓋缺口";
        clear.hidden = true;
      }
    };

    pick.addEventListener("click", (e) => {
      e.stopPropagation();
      input.click();
    });
    clear.addEventListener("click", (e) => {
      e.stopPropagation();
      input.value = "";
      applyFile(null);
    });
    zone.addEventListener("click", () => input.click());
    zone.addEventListener("keydown", (e) => {
      if (e.target !== zone) return;
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        input.click();
      }
    });
    input.addEventListener("change", () => applyFile(input.files?.[0] || null));

    ["dragenter", "dragover"].forEach((evt) =>
      zone.addEventListener(evt, (e) => {
        e.preventDefault();
        zone.classList.add("dragover");
      })
    );
    ["dragleave", "drop"].forEach((evt) =>
      zone.addEventListener(evt, (e) => {
        e.preventDefault();
        zone.classList.remove("dragover");
      })
    );
    zone.addEventListener("drop", (e) => {
      const file = e.dataTransfer?.files?.[0];
      if (file) applyFile(file);
    });
  }

  function effectiveRiskLevel(r) {
    return state.sevMap[r.sn] || r.risk_level || "Medium";
  }
  function effectiveOwners(r) {
    return state.ownerMap[r.sn] || r.owner_roles || ["CE"];
  }
  function activePartsOf(r) {
    const excl = state.excludedMap[r.sn];
    const parts = r.matched_parts || [];
    if (!excl || excl.size === 0) return parts;
    return parts.filter((mp) => !excl.has(mp.part_key || `${mp.sheet}::${mp.row}`));
  }
  function isRiskActive(r) {
    const excl = state.excludedMap[r.sn];
    if (excl && excl.size > 0 && activePartsOf(r).length === 0) return false;
    return true;
  }
  function activeGapTests(r) {
    const excl = state.excludedMap[r.sn];
    if (!excl || excl.size === 0) return r.missing_tests || [];
    const seen = new Set();
    const out = [];
    activePartsOf(r).forEach((mp) => {
      (mp.missing_tests || []).forEach((t) => {
        if (!seen.has(t)) {
          seen.add(t);
          out.push(t);
        }
      });
    });
    return out;
  }

  function showAuditResults() {
    $("bom-import-card").hidden = true;
    $("bom-compact-bar").hidden = false;
    $("bom-workspace").hidden = false;
    $("page-bom").scrollTop = 0;
  }

  async function runAudit() {
    const errEl = $("bom-error");
    errEl.hidden = true;
    const expMsg = $("exp-path-msg");
    if (expMsg) {
      expMsg.hidden = true;
      expMsg.textContent = "";
      expMsg.className = "path-msg";
    }
    const usePath = $("bom-use-path").checked;
    const projectName = $("bom-proj-name").value.trim();

    let resp;
    const btn = $("btn-run-audit");
    btn.disabled = true;
    btn.querySelector("span").textContent = "解析比對中…";

    try {
      if (usePath) {
        const bomPath = $("path-bom").value.trim();
        const tpPath = $("path-tp").value.trim();
        if (!bomPath && !tpPath) {
          throw new Error("請至少輸入 ME BOM 或 Rel. Test Plan 的完整檔案路徑。");
        }
        resp = await fetch("/api/analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ bom_path: bomPath, test_plan_path: tpPath, project_name: projectName }),
        });
      } else {
        if (!state.bomFile && !state.tpFile) {
          throw new Error("請先拖放或選擇至少一份 ME BOM 或 Rel. Test Plan .xlsx 檔案。");
        }
        const fd = new FormData();
        if (projectName) fd.append("project_name", projectName);
        if (state.bomFile) fd.append("bom_file", state.bomFile);
        if (state.tpFile) fd.append("test_plan_file", state.tpFile);
        resp = await fetch("/api/analyze", { method: "POST", body: fd });
      }

      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "核對失敗");

      state.analysis = data;
      state.highlightedSns = new Set();
      state.ceNotes = {};
      state.ownerMap = {};
      state.sevMap = {};
      state.excludedMap = {};
      state.expandedSns = new Set();

      (data.risks || []).forEach((r) => {
        if (r.highlighted || r.risk_level === "High" || (r.missing_tests || []).length > 0) {
          state.highlightedSns.add(r.sn);
        }
        state.ownerMap[r.sn] = [...(r.owner_roles || ["CE"])];
        state.sevMap[r.sn] = r.risk_level || "Medium";
        state.ceNotes[r.sn] = r.ce_action_note || "";
      });

      const s = data.project_summary || {};
      $("cb-project-name").textContent = s.project_name || "未命名專案";
      $("cb-files-meta").textContent = [
        s.bom_file ? `BOM: ${s.bom_file}` : null,
        s.test_plan_file ? `Test Plan: ${s.test_plan_file}` : null,
        `${s.unique_parts_evaluated || 0} 顆唯一料件`,
        s.excluded_cancelled_count ? `已排除取消件 ${s.excluded_cancelled_count} 筆` : null,
      ]
        .filter(Boolean)
        .join("  ·  ");

      showAuditResults();

      $("kpi-parts").textContent = String(s.unique_parts_evaluated ?? s.total_parts ?? 0);
      $("kpi-risks").textContent = String((data.risks || []).length);
      $("kpi-high").textContent = String(s.high_risk_count || 0);
      $("kpi-gap").textContent = String(s.test_gap_count || 0);
      $("kpi-pending").textContent = String(s.pending_ce_risk_count || 0);
      $("kpi-cov-note").textContent = s.coverage_note || "";

      renderAudit();
      toast(`完成核對：共命中 ${(data.risks || []).length} 項風險`);
    } catch (err) {
      errEl.textContent = err.message || String(err);
      errEl.hidden = false;
    } finally {
      btn.disabled = false;
      btn.querySelector("span").textContent = "開始核對";
    }
  }

  function filteredAuditRisks() {
    const risks = state.analysis?.risks || [];
    const q = ($("audit-q").value || "").trim().toLowerCase();
    const gapOnly = $("audit-gap-only").checked;
    const hlOnly = $("audit-hl-only").checked;

    return risks.filter((r) => {
      const lvl = effectiveRiskLevel(r);
      if (state.auditLevel !== "ALL" && lvl !== state.auditLevel) return false;
      if (gapOnly && !activeGapTests(r).length) return false;
      if (hlOnly && !(state.highlightedSns.has(r.sn) && isRiskActive(r))) return false;
      if (q) {
        const blob = [
          r.sn,
          r.category_name,
          r.check_point,
          r.part_scenario,
          r.material_detail,
          (r.matched_parts || []).map((mp) => `${mp.part_number} ${mp.part_name} ${mp.material_spec} ${mp.finish_process}`).join(" "),
        ]
          .join(" ")
          .toLowerCase();
        if (!blob.includes(q)) return false;
      }
      return true;
    });
  }

  function syncKpiStrip() {
    const risks = (state.analysis?.risks || []).filter(isRiskActive);
    let highCnt = 0;
    let gapCnt = 0;
    let pendingCnt = 0;
    risks.forEach((r) => {
      if (effectiveRiskLevel(r) === "High") highCnt += 1;
      if (activeGapTests(r).length > 0) gapCnt += 1;
      if (r.is_pending_ce) pendingCnt += 1;
    });
    $("kpi-risks").textContent = String(risks.length);
    $("kpi-high").textContent = String(highCnt);
    $("kpi-gap").textContent = String(gapCnt);
    $("kpi-pending").textContent = String(pendingCnt);
  }

  function renderAudit() {
    if (!state.analysis) return;
    $("audit-risk-view").hidden = state.auditView !== "risk";
    $("audit-part-view").hidden = state.auditView !== "part";

    const riskScroll = $("audit-risk-view").scrollTop;
    const partScroll = $("audit-part-view").scrollTop;
    syncKpiStrip();
    if (state.auditView === "risk") {
      renderRiskView();
      $("audit-risk-view").scrollTop = riskScroll;
    } else {
      renderPartView();
      $("audit-part-view").scrollTop = partScroll;
    }
    renderSummaryRail();
  }

  function renderRiskView() {
    const wrap = $("audit-risk-view");
    const list = filteredAuditRisks();
    if (!list.length) {
      wrap.innerHTML = `<div class="glass-card empty-state">沒有符合篩選條件的風險條目。</div>`;
      return;
    }
    const analysisId = state.analysis.analysis_id || "";

    wrap.innerHTML = list
      .map((r) => {
        const isHl = state.highlightedSns.has(r.sn);
        const lvl = effectiveRiskLevel(r);
        const owners = effectiveOwners(r);
        const expanded = state.expandedSns.has(r.sn);
        const activeParts = activePartsOf(r);
        const totalParts = (r.matched_parts || []).length;
        const exclSet = state.excludedMap[r.sn] || new Set();
        const gapCnt = activeGapTests(r).length;

        const rdBtns = ALL_RD_ROLES.map(
          (role) =>
            `<button class="rd-chip ${owners.includes(role) ? "on" : ""}" type="button" data-rd="${role}" data-sn="${esc(r.sn)}">${role}</button>`
        ).join("");

        let bodyHtml = "";
        if (expanded) {
          const partRows = (r.matched_parts || [])
            .map((mp) => {
              const pkey = mp.part_key || `${mp.sheet}::${mp.row}`;
              const excluded = exclSet.has(pkey);
              const thumbUrl = mp.has_image && analysisId
                ? `/api/part-image?analysis_id=${encodeURIComponent(analysisId)}&sheet=${encodeURIComponent(mp.sheet)}&row=${encodeURIComponent(mp.row)}`
                : "";
              const thumbCell = thumbUrl
                ? `<img class="part-thumb" src="${thumbUrl}" loading="lazy" alt="縮圖" data-full="${thumbUrl}" data-title="${esc(mp.part_name || mp.part_number)}">`
                : "—";
              return `
                <tr class="${excluded ? "is-excluded" : ""}">
                  <td style="width:48px;">${thumbCell}</td>
                  <td><code>${esc(mp.part_number || "—")}</code></td>
                  <td><strong>${esc(mp.part_name || "—")}</strong><div style="font-size:11px;color:var(--quiet);">${esc(mp.sheet)} #${mp.row}</div></td>
                  <td>${esc(mp.material_spec || "—")}</td>
                  <td>${esc(mp.finish_process || "—")}</td>
                  <td>${esc((mp.missing_tests || []).join(", ") || "—")}</td>
                  <td><button class="btn btn-ghost" style="height:26px;padding:0 8px;font-size:11px;" type="button" data-toggle-excl="${esc(r.sn)}" data-pkey="${esc(pkey)}">${excluded ? "復原" : "剔除"}</button></td>
                </tr>`;
            })
            .join("");

          const refImgs = (r.images || []).length
            ? `<div class="ref-imgs">${r.images
                .map(
                  (rel) =>
                    `<button class="ref-img-btn" type="button" data-img="/${esc(rel)}" data-title="${esc(r.sn)} 參考圖示"><img src="/${esc(rel)}" alt="${esc(r.sn)}"></button>`
                )
                .join("")}</div>`
            : "";

          bodyHtml = `
            <div class="rc-body">
              <div class="rc-info-grid">
                <div class="rc-box"><strong>風險失效 / 建議驗證測試</strong>${esc(r.failure_risk || "—")}\n\n[建議測試]\n${esc(r.suggested_tests || "—")}</div>
                <div class="rc-box lesson"><strong>失效機制 / Lesson Learn</strong>${esc(r.lesson_learn || "（尚無說明）")}</div>
              </div>
              <div class="rc-info-grid">
                <div class="rc-box"><strong>工業標準</strong>${esc(r.industrial_standards || "—")}</div>
                <div class="rc-box"><strong>設計 / 檢驗準則</strong>${esc(r.design_criteria || "—")}</div>
              </div>
              ${refImgs}
              <div class="mini-table-wrap">
                <table class="mini-table">
                  <thead><tr><th>圖</th><th>料號</th><th>品名</th><th>材質</th><th>表面處理</th><th>測試缺口</th><th>操作</th></tr></thead>
                  <tbody>${partRows}</tbody>
                </table>
              </div>
              <div class="note-row">
                <label for="note-${esc(r.sn)}">CE Action 備註（會同步寫入 RD 摘要報告）</label>
                <textarea id="note-${esc(r.sn)}" data-note-sn="${esc(r.sn)}" placeholder="例如：請 ME 確認倒扣圓角 R≥0.3mm、請 SQE 索取硬度報告…">${esc(state.ceNotes[r.sn] || "")}</textarea>
              </div>
            </div>`;
        }

        return `
          <article id="rc-${esc(r.sn)}" class="risk-card ${isHl ? "is-hl" : ""} lvl-${esc(lvl)}">
            <div class="rc-head">
              <input class="rc-check" type="checkbox" ${isHl ? "checked" : ""} data-hl-sn="${esc(r.sn)}" aria-label="Highlight ${esc(r.sn)}">
              <div class="rc-main">
                <div class="rc-badges">
                  <span class="rc-sn">${esc(r.sn)}</span>
                  <select class="sev-select lvl-${esc(lvl)}" data-sev-sn="${esc(r.sn)}" aria-label="風險等級 ${esc(r.sn)}">
                    <option value="High" ${lvl === "High" ? "selected" : ""}>High</option>
                    <option value="Medium" ${lvl === "Medium" ? "selected" : ""}>Medium</option>
                    <option value="Info" ${lvl === "Info" ? "selected" : ""}>Info</option>
                  </select>
                  <span class="tag tag-neutral">${esc(r.category_name)}</span>
                  <span class="tag tag-neutral">料件 ${activeParts.length}/${totalParts}</span>
                  ${gapCnt ? `<span class="tag tag-high">缺口 ${gapCnt}</span>` : ""}
                  ${r.is_pending_ce ? `<span class="tag tag-med">待CE確認</span>` : ""}
                </div>
                <div class="rc-title">${esc(r.part_scenario)} — ${esc(r.check_point)}</div>
                <div class="rc-sub">${esc((r.failure_risk || "").replace(/\n/g, " / ").slice(0, 120))}</div>
                <div class="rd-editor"><span class="rd-editor-lbl">責任 RD：</span>${rdBtns}</div>
              </div>
              <button class="rc-expand-btn" type="button" data-exp-sn="${esc(r.sn)}">${expanded ? "收合" : "明細 / 料件"}</button>
            </div>
            ${bodyHtml}
          </article>`;
      })
      .join("");

    // Bind handlers
    wrap.querySelectorAll("[data-hl-sn]").forEach((cb) =>
      cb.addEventListener("change", () => {
        const sn = cb.dataset.hlSn;
        if (cb.checked) state.highlightedSns.add(sn);
        else state.highlightedSns.delete(sn);
        renderAudit();
      })
    );
    wrap.querySelectorAll("[data-sev-sn]").forEach((sel) =>
      sel.addEventListener("change", () => {
        state.sevMap[sel.dataset.sevSn] = sel.value;
        renderAudit();
      })
    );
    wrap.querySelectorAll("[data-rd]").forEach((btn) =>
      btn.addEventListener("click", () => {
        const sn = btn.dataset.sn;
        const role = btn.dataset.rd;
        const arr = state.ownerMap[sn] ? [...state.ownerMap[sn]] : [];
        const idx = arr.indexOf(role);
        if (idx >= 0) arr.splice(idx, 1);
        else arr.push(role);
        state.ownerMap[sn] = arr.length ? arr : ["CE"];
        renderAudit();
      })
    );
    wrap.querySelectorAll("[data-exp-sn]").forEach((btn) =>
      btn.addEventListener("click", () => {
        const sn = btn.dataset.expSn;
        if (state.expandedSns.has(sn)) state.expandedSns.delete(sn);
        else state.expandedSns.add(sn);
        renderRiskView();
      })
    );
    wrap.querySelectorAll("[data-toggle-excl]").forEach((btn) =>
      btn.addEventListener("click", () => {
        const sn = btn.dataset.toggleExcl;
        const pkey = btn.dataset.pkey;
        if (!state.excludedMap[sn]) state.excludedMap[sn] = new Set();
        if (state.excludedMap[sn].has(pkey)) state.excludedMap[sn].delete(pkey);
        else state.excludedMap[sn].add(pkey);
        renderAudit();
      })
    );
    wrap.querySelectorAll("[data-note-sn]").forEach((ta) =>
      ta.addEventListener("input", () => {
        state.ceNotes[ta.dataset.noteSn] = ta.value;
      })
    );
    wrap.querySelectorAll(".part-thumb").forEach((img) =>
      img.addEventListener("click", () => showImage(img.dataset.full, img.dataset.title))
    );
    wrap.querySelectorAll(".ref-img-btn").forEach((btn) =>
      btn.addEventListener("click", () => showImage(btn.dataset.img, btn.dataset.title))
    );
  }

  function renderPartView() {
    const wrap = $("audit-part-view");
    const analysisId = state.analysis?.analysis_id || "";
    const grouped = new Map();
    filteredAuditRisks().forEach((r) => {
      activePartsOf(r).forEach((mp) => {
        const pkey = mp.part_key || `${mp.sheet}::${mp.row}`;
        if (!grouped.has(pkey)) grouped.set(pkey, { mp, risks: [] });
        grouped.get(pkey).risks.push(r);
      });
    });

    if (!grouped.size) {
      wrap.innerHTML = `<div class="empty-state">無符合條件的料件紀錄。</div>`;
      return;
    }

    const rows = Array.from(grouped.values())
      .map(({ mp, risks }) => {
        const thumbUrl = mp.has_image && analysisId
          ? `/api/part-image?analysis_id=${encodeURIComponent(analysisId)}&sheet=${encodeURIComponent(mp.sheet)}&row=${encodeURIComponent(mp.row)}`
          : "";
        const thumbCell = thumbUrl
          ? `<img class="part-thumb" src="${thumbUrl}" loading="lazy" alt="縮圖" data-full="${thumbUrl}" data-title="${esc(mp.part_name || mp.part_number)}">`
          : "—";
        const chips = risks
          .map((r) => {
            const hl = state.highlightedSns.has(r.sn);
            const cpShort = String(r.check_point || "").slice(0, 14);
            return `<button type="button" class="part-risk-chip ${hl ? "hl" : ""}" data-jump-sn="${esc(r.sn)}" title="點擊切換 Highlight">${hl ? "✓ " : ""}${esc(r.sn)} ${esc(cpShort)}</button>`;
          })
          .join("");
        return `
          <tr>
            <td style="width:48px;">${thumbCell}</td>
            <td><code>${esc(mp.part_number || "—")}</code><div style="font-size:11px;color:var(--quiet);">${esc(mp.drawing_no || "")}</div></td>
            <td><strong>${esc(mp.part_name || "—")}</strong><div style="font-size:11px;color:var(--quiet);">${esc(mp.sheet)} #${mp.row}</div></td>
            <td>${esc(mp.material_spec || "—")}</td>
            <td>${esc(mp.finish_process || "—")}</td>
            <td>${chips}</td>
          </tr>`;
      })
      .join("");

    wrap.innerHTML = `
      <table class="part-table">
        <thead><tr><th>圖</th><th>料號 / 圖號</th><th>品名</th><th>材質</th><th>表面處理</th><th>命中風險（點擊切換 Highlight）</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>`;

    wrap.querySelectorAll("[data-jump-sn]").forEach((btn) =>
      btn.addEventListener("click", () => {
        const sn = btn.dataset.jumpSn;
        if (state.highlightedSns.has(sn)) state.highlightedSns.delete(sn);
        else state.highlightedSns.add(sn);
        renderAudit();
      })
    );
    wrap.querySelectorAll(".part-thumb").forEach((img) =>
      img.addEventListener("click", () => showImage(img.dataset.full, img.dataset.title))
    );
  }

  function renderSummaryRail() {
    const risks = (state.analysis?.risks || []).filter((r) => state.highlightedSns.has(r.sn) && isRiskActive(r));
    const badge = $("badge-bom-hl");
    badge.textContent = String(risks.length);
    badge.hidden = risks.length === 0;
    $("sum-count").textContent = String(risks.length);

    const roleCnt = {};
    risks.forEach((r) => {
      effectiveOwners(r).forEach((role) => {
        roleCnt[role] = (roleCnt[role] || 0) + 1;
      });
    });
    const orderedRoles = [
      ...ALL_RD_ROLES.filter((ro) => roleCnt[ro]),
      ...Object.keys(roleCnt).filter((ro) => !ALL_RD_ROLES.includes(ro)).sort(),
    ];
    const roleChips = orderedRoles
      .map((ro) => `<span class="tag tag-accent">${esc(ro)}: ${roleCnt[ro]}</span>`)
      .join("");
    $("sum-role-chips").innerHTML = roleChips;

    const listEl = $("sum-list");
    if (!risks.length) {
      listEl.innerHTML = `<div class="empty-mini">尚未勾選任何 Highlight 項目。<br>勾選左側卡片即可即時彙整。</div>`;
      return;
    }
    listEl.innerHTML = risks
      .map((r) => {
        const lvl = effectiveRiskLevel(r);
        const cls = lvl === "High" ? "tag-high" : lvl === "Medium" ? "tag-med" : "tag-info";
        return `
          <button class="sum-item" type="button" data-scroll-sn="${esc(r.sn)}">
            <div class="sum-item-top">
              <span class="rc-sn">${esc(r.sn)}</span>
              <span class="tag ${cls}">${esc(lvl)}</span>
            </div>
            <div class="sum-item-cp">${esc(r.check_point)}</div>
            <div class="sum-item-meta">${esc(effectiveOwners(r).join(" / "))} · 料件 ${activePartsOf(r).length} 筆</div>
          </button>`;
      })
      .join("");

    listEl.querySelectorAll("[data-scroll-sn]").forEach((btn) =>
      btn.addEventListener("click", () => {
        const sn = btn.dataset.scrollSn;
        state.auditView = "risk";
        document.querySelectorAll("[data-audit-view]").forEach((b) => b.classList.toggle("active", b.dataset.auditView === "risk"));
        state.expandedSns.add(sn);
        renderAudit();
        const card = $(`rc-${sn}`);
        if (card) card.scrollIntoView({ behavior: "smooth", block: "center" });
      })
    );
  }

  function buildExportPayload(extra = {}) {
    const excludedSerialized = {};
    Object.entries(state.excludedMap).forEach(([sn, set]) => {
      if (set && set.size > 0) excludedSerialized[sn] = Array.from(set);
    });
    return {
      analysis_id: state.analysis?.analysis_id || "",
      project_name: state.analysis?.project_summary?.project_name || $("bom-proj-name").value.trim() || "CE_Risk_Report",
      selected_sns: Array.from(state.highlightedSns),
      ce_action_notes: state.ceNotes,
      owner_roles_map: state.ownerMap,
      severity_overrides: state.sevMap,
      excluded_parts_map: excludedSerialized,
      ...extra,
    };
  }

  async function triggerExport(fmt, outPath = "") {
    if (!state.analysis) return;
    if (state.highlightedSns.size === 0) {
      toast("請先勾選至少 1 項要 Highlight 的風險條目", "err");
      return;
    }
    const payload = buildExportPayload({ format: fmt, out_path: outPath || undefined });
    let res;
    try {
      res = await fetch("/api/export", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
    } catch (err) {
      toast(`匯出連線失敗：${err.message || err}`, "err");
      return;
    }

    if (outPath) {
      const data = await res.json().catch(() => ({}));
      const msgEl = $("exp-path-msg");
      msgEl.hidden = false;
      if (!res.ok) {
        msgEl.className = "path-msg err";
        msgEl.textContent = data.error || "寫入失敗";
        toast(data.error || "寫入失敗", "err");
      } else {
        msgEl.className = "path-msg";
        msgEl.textContent = `已儲存：${data.path}`;
        toast("已儲存報告至指定路徑");
      }
      return;
    }

    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      toast(errData.error || "匯出失敗", "err");
      return;
    }
    const blob = await res.blob();
    const proj = payload.project_name.replace(/[^\w\-\u4e00-\u9fff]+/g, "_") || "CE_Risk_Report";
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${proj}_CE_Highlight_Summary.${fmt}`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    toast(`已匯出 .${fmt.toUpperCase()} 摘要報告`);
  }

  async function openSummaryText() {
    if (!state.analysis) return;
    let res;
    let data;
    try {
      res = await fetch("/api/summary-text", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(buildExportPayload()),
      });
      data = await res.json().catch(() => ({}));
    } catch (err) {
      toast(`產生摘要連線失敗：${err.message || err}`, "err");
      return;
    }
    if (!res.ok) {
      toast(data.error || "產生摘要失敗", "err");
      return;
    }
    $("summary-textarea").value = data.text || "";
    $("text-dialog").showModal();
  }

  /* ======================== Bootstrap Events ======================== */
  function init() {
    setTheme(localStorage.getItem("ce_theme") || "light");
    $("btn-theme").addEventListener("click", () => {
      const cur = document.documentElement.getAttribute("data-theme");
      setTheme(cur === "dark" ? "light" : "dark");
    });

    document.querySelectorAll(".page-pill").forEach((btn) =>
      btn.addEventListener("click", () => switchPage(btn.dataset.page))
    );

    $("btn-reload-db").addEventListener("click", async () => {
      try {
        const res = await fetch("/api/reload", { method: "POST" });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
        state.facets = {};
        await loadHealth();
        await fetchChecklist();
        if (state.activeCategory && Array.isArray(state.facets.categories) && !state.facets.categories.includes(state.activeCategory)) {
          state.activeCategory = "";
          syncCategories();
          await fetchChecklist();
        }
        if (data.source === "json_fallback") {
          toast(data.warning || "Excel 無法讀取，已降級載入離線快取", "err");
        } else if (data.warning) {
          toast(`已重載 Excel（提醒：${data.warning}）`, "err");
        } else if (state.analysis) {
          toast("已重載 SSOT Excel（BOM 核對頁請重新執行分析以套用最新條目）");
        } else {
          toast("已重新載入 SSOT Excel 資料庫");
        }
      } catch (err) {
        toast(`重新載入失敗：${err.message || err}`, "err");
      }
    });

    // Page 1 listeners
    document.addEventListener("keydown", e => {
      if (e.altKey || e.ctrlKey || e.metaKey || e.isComposing ||
          document.querySelector("dialog[open]") || e.target.matches("input,select,textarea")) return;
      if ($("page-db").hidden && !e.target.closest(".page-switch")) return;
      if (e.key === "/" && !$("page-db").hidden) {
        e.preventDefault();
        $("db-q").select();
      }
      if (["ArrowLeft", "ArrowRight"].includes(e.key) && e.target.closest(".page-switch")) {
        const other = document.querySelector('.page-pill[aria-selected="false"]');
        other.click();
        other.focus();
      }
      if (!$("page-db").hidden && ["ArrowDown", "ArrowUp"].includes(e.key)) {
        const row = document.querySelector(".db-row.active");
        if (!row) return;
        e.preventDefault();
        const next = e.key === "ArrowDown" ? row.nextElementSibling : row.previousElementSibling;
        if (next) {
          next.click();
          next.focus();
          next.scrollIntoView({block: "nearest"});
        }
      }
    });
    $("db-q").addEventListener("input", scheduleFetchChecklist);
    $("db-pending-only").addEventListener("change", fetchChecklist);
    ["db-scenario", "db-material", "db-process", "db-owner", "db-severity"].forEach((id) =>
      $(id).addEventListener("change", fetchChecklist)
    );
    ["db-standard", "db-ref-model"].forEach((id) =>
      $(id).addEventListener("input", scheduleFetchChecklist)
    );
    $("btn-db-adv-toggle").addEventListener("click", () => {
      const panel = $("db-adv-panel");
      const next = !panel.hidden;
      panel.hidden = next;
      $("btn-db-adv-toggle").setAttribute("aria-expanded", String(!next));
    });
    $("btn-db-reset").addEventListener("click", () => {
      $("db-q").value = "";
      $("db-pending-only").checked = false;
      state.activeCategory = "";
      ["db-scenario", "db-material", "db-process", "db-owner", "db-severity", "db-standard", "db-ref-model"].forEach(
        (id) => ($(id).value = "")
      );
      syncCategories();
      fetchChecklist();
    });

    // Page 2 listeners
    $("bom-use-path").addEventListener("change", () => {
      const usePath = $("bom-use-path").checked;
      $("dz-bom").hidden = usePath;
      $("path-bom").hidden = !usePath;
      $("dz-tp").hidden = usePath;
      $("path-tp").hidden = !usePath;
    });

    setupDropzone("dz-bom", "file-bom", "dz-bom-title", "dz-bom-sub", "btn-clear-bom", "btn-pick-bom", (f) => {
      state.bomFile = f;
    });
    setupDropzone("dz-tp", "file-tp", "dz-tp-title", "dz-tp-sub", "btn-clear-tp", "btn-pick-tp", (f) => {
      state.tpFile = f;
    });

    $("btn-run-audit").addEventListener("click", runAudit);
    $("btn-return-audit").addEventListener("click", () => {
      $("bom-proj-name").value = state.analysis?.project_summary?.project_name || "";
      showAuditResults();
    });
    $("btn-expand-import").addEventListener("click", () => {
      $("bom-workspace").hidden = true;
      $("bom-error").hidden = true;
      $("btn-return-audit").hidden = false;
      $("bom-import-card").hidden = false;
      $("bom-compact-bar").hidden = true;
    });

    document.querySelectorAll("[data-audit-view]").forEach((btn) =>
      btn.addEventListener("click", () => {
        state.auditView = btn.dataset.auditView;
        document.querySelectorAll("[data-audit-view]").forEach((b) => b.classList.toggle("active", b === btn));
        renderAudit();
      })
    );
    document.querySelectorAll("[data-level]").forEach((btn) =>
      btn.addEventListener("click", () => {
        state.auditLevel = btn.dataset.level;
        document.querySelectorAll("[data-level]").forEach((b) => b.classList.toggle("active", b === btn));
        renderAudit();
      })
    );
    $("audit-gap-only").addEventListener("change", renderAudit);
    $("audit-hl-only").addEventListener("change", renderAudit);
    $("audit-q").addEventListener("input", renderAudit);

    $("btn-hl-high").addEventListener("click", () => {
      state.highlightedSns = new Set(
        (state.analysis?.risks || []).filter((r) => effectiveRiskLevel(r) === "High").map((r) => r.sn)
      );
      renderAudit();
    });
    $("btn-hl-all").addEventListener("click", () => {
      state.highlightedSns = new Set((state.analysis?.risks || []).map((r) => r.sn));
      renderAudit();
    });
    $("btn-hl-none").addEventListener("click", () => {
      state.highlightedSns.clear();
      renderAudit();
    });

    $("btn-exp-html").addEventListener("click", () => triggerExport("html"));
    $("btn-exp-xlsx").addEventListener("click", () => triggerExport("xlsx"));
    $("btn-exp-csv").addEventListener("click", () => triggerExport("csv"));
    $("btn-exp-path").addEventListener("click", () => {
      const p = $("exp-path").value.trim();
      if (!p) return toast("請先輸入本機儲存路徑", "err");
      triggerExport($("exp-path-fmt").value, p);
    });
    $("btn-copy-summary").addEventListener("click", openSummaryText);

    // Modals
    $("btn-img-close").addEventListener("click", () => $("img-dialog").close());
    $("img-dialog").addEventListener("click", (e) => {
      if (e.target === $("img-dialog")) $("img-dialog").close();
    });
    $("btn-text-close").addEventListener("click", () => $("text-dialog").close());
    $("btn-modal-copy").addEventListener("click", async () => {
      const txt = $("summary-textarea").value;
      try {
        await navigator.clipboard.writeText(txt);
        toast("已複製摘要文字到剪貼簿");
      } catch {
        $("summary-textarea").select();
        document.execCommand("copy");
        toast("已選取並複製摘要文字");
      }
    });

    loadHealth();
    fetchChecklist();
  }

  document.addEventListener("DOMContentLoaded", init);
})();
