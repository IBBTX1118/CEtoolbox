'use strict';

const byId = id => document.getElementById(id);
const bridge = () => window.pywebview?.api;
const basename = path => path.split(/[\\/]/).pop();
const parentPath = path => path.slice(0, Math.max(path.lastIndexOf('\\'), path.lastIndexOf('/')) + 1);
const planField = id => ({ id, key: 'plan_path', label: 'Test Plan 檔案', types: '*.xlsx' });
const groups = [
  { title: '建立測試計畫', items: ['bom', 'dws'] },
  { title: '整理與交付', items: ['critical', 'split', 'group', 'mail'] },
  { title: '工作簿維護', items: ['clean'] }
];
const tasks = {
  bom: {
    action: 'run_bom_conversion', icon: 'bom', title: 'BOM 轉 Test Plan', run: '建立 Test Plan',
    description: '將 BOM 的料件與圖片帶入零件可靠度測試計畫。',
    emptyOutput: '選取 BOM 後顯示檔名', destination: '將儲存至 BOM 所在資料夾。',
    fields: [
      { id: 'bom_path', label: 'BOM 檔案', types: '*.xlsx' },
      { id: 'tpl_path', label: 'Test Plan 公版', types: '*.xlsx', optional: true }
    ]
  },
  dws: {
    action: 'run_dws_conversion', icon: 'dws', title: 'DWS 轉 Test Plan', run: '轉換 DWS',
    description: '將 DWS 測項對應至 Test Plan，建立分組分頁與超連結。',
    emptyOutput: '選取 Test Plan 後顯示檔名', destination: '將在 Test Plan 所在資料夾建立新檔。',
    fields: [
      { id: 'dws_path', label: 'DWS 檔案', types: '*.xlsx' },
      { id: 'dws_tp_path', key: 'tp_path', label: '接收結果的 Test Plan', types: '*.xlsx' }
    ]
  },
  critical: {
    action: 'run_critical_parts', icon: 'group', title: '關鍵零件清單', run: '建立關鍵零件清單',
    description: '從 Test Plan 選取外觀件，產生供 SQE 填寫良率的清單。',
    emptyOutput: '選取 Test Plan 後顯示檔名', destination: '將儲存至 Test Plan 所在資料夾。',
    fields: [
      planField('critical_path'),
      { id: 'critical_tpl_path', label: '關鍵零件清單公版', types: '*.xlsx', optional: true }
    ]
  },
  split: {
    action: 'run_supplier_split', icon: 'split', title: '供應商拆分', run: '開始拆分',
    description: '依供應商產出個別工作簿，保留該供應商資料及 # 開頭的共用分頁。',
    emptyOutput: '選取 Test Plan 後顯示資料夾名稱', destination: '將在來源旁建立供應商拆分資料夾。',
    fields: [planField('split_path')]
  },
  group: {
    action: 'run_test_grouping', icon: 'group', title: '零件測項分組', run: '開始分組',
    description: '將測項組合相同的零件歸入同一個 Group，並在原表欄位建立連結。',
    emptyOutput: '選取 Test Plan 後顯示檔名', destination: '將在來源旁建立分組後的工作簿。',
    fields: [planField('group_path')]
  },
  clean: {
    action: 'run_name_cleaning', icon: 'clean', title: 'Excel 名稱清理', run: '清理名稱',
    description: '移除工作簿中損壞或容易衝突的 Excel 定義名稱。',
    emptyOutput: '選取要清理的工作簿', destination: '清理完成後儲存至原始檔案。',
    inPlace: true,
    fields: [{ id: 'clean_path', key: 'plan_path', label: '要清理的 Excel 檔案', types: '*.xlsx;*.xlsm' }]
  },
  mail: {
    icon: 'mail', title: '郵件草稿',
    description: '管理信件範本、常用變數與供應商通訊錄，並一鍵建立帶附件的 Outlook 草稿。',
    fields: [], nonTask: true
  }
};

const panels = new Map();
const fileFields = new Map();
let activeTask = 'bom';
let taskRunning = false;
let runningTask = '';
let outputPath = '';
let soundEnabled = true;
let audioContext = null;
let taskStartedAt = 0;
let timer = null;
let bridgeStarted = false;
let scanInProgress = false;
let consoleAtBottom = true;
let logCount = 0;
let logSequence = 0;
let logBuffer = '';
let taskLogStart = 0;
let seekTaskError = false;
let logCursor = null;
let bomAnalysis = null;
let bomAnalysisRevision = 0;
let bomAnalysisPending = false;
let bomSelection = null;
let criticalData = null;
let criticalRevision = 0;
let criticalPending = false;
let lastFinishedRun = null;

let settingsSaveTimer = null;
let pendingSettingsPatch = {};

function queueBackendSettingsSave(patch) {
  if (!patch || typeof patch !== 'object') return;
  Object.assign(pendingSettingsPatch, patch);
  clearTimeout(settingsSaveTimer);
  settingsSaveTimer = setTimeout(() => {
    const payload = pendingSettingsPatch;
    pendingSettingsPatch = {};
    if (bridge()?.settings_save) {
      bridge().settings_save(payload).catch(() => {});
    }
  }, 250);
}

function preference(key, value) {
  try {
    if (value !== undefined) {
      localStorage.setItem('partvera.' + key, value);
      queueBackendSettingsSave({ [key]: value });
    } else {
      return localStorage.getItem('partvera.' + key);
    }
  } catch {
    if (value !== undefined) queueBackendSettingsSave({ [key]: value });
  }
}

function makeGlyph(name) {
  const element = document.createElement('span');
  element.className = 'glyph';
  element.dataset.icon = name;
  element.setAttribute('aria-hidden', 'true');
  return element;
}

function setTheme(theme) {
  const dark = theme === 'dark';
  document.documentElement.dataset.theme = dark ? 'dark' : 'light';
  const button = byId('btn-theme-toggle');
  button.setAttribute('aria-pressed', String(dark));
  button.querySelector('.glyph').dataset.icon = dark ? 'sun' : 'theme';
  button.title = dark ? '切換至淺色模式' : '切換至深色模式';
}

function prepareAudio() {
  if (!soundEnabled) return;
  const Audio = window.AudioContext || window.webkitAudioContext;
  if (!Audio) return;
  try {
    audioContext ||= new Audio();
    if (audioContext.state === 'suspended') audioContext.resume().catch(() => {});
  } catch {
    audioContext = null;
  }
}

function playSuccessChime() {
  if (!soundEnabled || !audioContext || audioContext.state !== 'running') return;
  const start = audioContext.currentTime;
  [523.25, 659.25, 783.99].forEach((frequency, index) => {
    const oscillator = audioContext.createOscillator();
    const volume = audioContext.createGain();
    const at = start + index * .08;
    oscillator.frequency.value = frequency;
    volume.gain.setValueAtTime(.001, at);
    volume.gain.exponentialRampToValueAtTime(.085, at + .03);
    volume.gain.exponentialRampToValueAtTime(.0001, at + .42);
    oscillator.connect(volume).connect(audioContext.destination);
    oscillator.start(at);
    oscillator.stop(at + .43);
  });
}

function setSound(enabled) {
  soundEnabled = enabled;
  const button = byId('btn-sound-toggle');
  button.setAttribute('aria-pressed', String(enabled));
  button.title = enabled ? '關閉提示音' : '開啟提示音';
  button.querySelector('.glyph').dataset.icon = enabled ? 'sound' : 'mute';
}

function toast(message, tone = '') {
  const element = document.createElement('div');
  element.className = 'toast';
  if (tone) element.classList.add(tone);
  element.textContent = message;
  byId('toast-container').append(element);
  setTimeout(() => element.remove(), 4000);
}

async function openOutputFolder(path = '') {
  try {
    if (await bridge()?.open_output_folder?.(path)) return;
  } catch (error) {
    console.warn(error);
  }
  toast('無法開啟這個資料夾。', 'warning');
}

function activateTask(id, { remember = true, focus = false } = {}) {
  if (!panels.has(id)) id = 'bom';
  activeTask = id;
  for (const [key, view] of panels) {
    view.panel.hidden = key !== id;
    if (key === id) view.tab.setAttribute('aria-current', 'page');
    else view.tab.removeAttribute('aria-current');
  }
  byId('content').scrollTop = 0;
  if (remember) preference('task', id);
  const selected = panels.get(id);
  if (focus) selected.panel.querySelector('h1').focus({ preventScroll: true });
  updateReadiness();
  refreshPreview(id);
}

function renderWorkspace() {
  const nav = byId('task-nav');
  const content = byId('content');
  for (const group of groups) {
    const groupNode = document.createElement('section');
    groupNode.className = 'nav-group';
    const title = document.createElement('h2');
    title.className = 'nav-heading';
    title.textContent = group.title;
    groupNode.append(title);

    for (const id of group.items) {
      const task = tasks[id];
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = 'nav-item';
      tab.title = task.title;
      const name = document.createElement('span');
      name.className = 'nav-label';
      name.textContent = task.title;
      tab.append(makeGlyph(task.icon), name);

      if (id === 'mail') {
        const panel = byId('mail-panel-template').content.firstElementChild.cloneNode(true);
        panel.id = 'task-mail';
        panel.setAttribute('aria-labelledby', 'task-title-mail');
        tab.setAttribute('aria-controls', panel.id);
        tab.addEventListener('click', () => activateTask(id, { focus: true }));
        groupNode.append(tab);
        panels.set(id, { panel, tab });
        content.append(panel);
        continue;
      }

      const panel = byId('task-template').content.firstElementChild.cloneNode(true);
      panel.id = 'task-' + id;
      const title = panel.querySelector('h1');
      title.id = 'task-title-' + id;
      title.tabIndex = -1;
      title.textContent = task.title;
      panel.setAttribute('aria-labelledby', title.id);
      panel.querySelector('.task-heading p').textContent = task.description;
      panel.querySelector('.task-mark .glyph').dataset.icon = task.icon;
      const scan = panel.querySelector('.scan-button');
      scan.hidden = task.inPlace === true;
      scan.addEventListener('click', () => autoDetect(id));
      const run = panel.querySelector('.btn-run');
      run.querySelector('.run-label').textContent = task.run;
      run.addEventListener('click', () => runTask(id));
      if (task.inPlace) panel.querySelector('.output-label').textContent = '將修改原檔';
      for (const field of task.fields) panel.querySelector('.file-fields').append(renderFileField(id, field));

      if (id === 'bom') {
        panel.querySelector('.task-settings').append(byId('bom-fields').content.cloneNode(true));
        panel.querySelector('#pcode').addEventListener('input', () => queuePreview(id));
      }
      if (id === 'critical') {
        panel.querySelector('.task-settings').append(byId('critical-fields').content.cloneNode(true));
        panel.querySelector('#critical-project').addEventListener('input', () => queuePreview(id));
        panel.querySelector('#critical-all').addEventListener('change', event => {
          for (const input of byId('critical-list').querySelectorAll('input[type=checkbox]')) {
            input.checked = event.target.checked;
          }
          updateCriticalCount();
        });
      }
      tab.setAttribute('aria-controls', panel.id);
      tab.addEventListener('click', () => activateTask(id, { focus: true }));
      groupNode.append(tab);

      panels.set(id, {
        panel, tab, run, scan, previewRevision: 0, previewTimer: null,
        outputName: panel.querySelector('.output-name'),
        outputPath: panel.querySelector('.output-path'),
        outputExtra: panel.querySelector('.output-extra')
      });
      content.append(panel);
      renderOutput(id, {});
    }
    nav.append(groupNode);
  }
}

function renderFileField(taskId, config) {
  const outer = byId('file-template').content.firstElementChild.cloneNode(true);
  const input = outer.querySelector('input');
  input.id = config.id;
  input.placeholder = config.optional ? '自動尋找公版' : '選取或拖入檔案';
  const label = outer.querySelector('label');
  label.htmlFor = input.id;
  label.textContent = config.label;
  outer.querySelector('.field-detail').textContent = config.optional ? '選填' : config.types.replace(/\*/g, '').replace(';', ' / ');
  const field = {
    ...config, taskId, input, path: '', automaticTemplate: '',
    revision: 0, choiceRevision: 0, edited: false,
    zone: outer.querySelector('.dropzone'),
    insights: outer.querySelector('.file-insights'),
    warning: outer.querySelector('.field-warning'),
    browse: outer.querySelector('.browse-button'),
    clear: outer.querySelector('.button-clear')
  };
  field.warning.id = config.id + '-warning';
  field.insights.id = config.id + '-insights';
  input.setAttribute('aria-describedby', field.insights.id + ' ' + field.warning.id);
  fileFields.set(config.id, field);
  field.browse.addEventListener('click', () => browseFile(field));
  input.addEventListener('click', () => browseFile(field));
  input.addEventListener('keydown', event => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      browseFile(field);
    }
  });
  field.clear.addEventListener('click', () => {
    field.edited = true;
    field.choiceRevision++;
    setFile(field, '');
    field.browse.focus();
  });
  field.zone.addEventListener('dragover', event => {
    event.preventDefault();
    if (!taskRunning) field.zone.classList.add('drag-over');
    event.dataTransfer.dropEffect = taskRunning ? 'none' : 'copy';
  });
  field.zone.addEventListener('dragleave', event => {
    if (!field.zone.contains(event.relatedTarget)) field.zone.classList.remove('drag-over');
  });
  field.zone.addEventListener('drop', event => dropFile(event, field));
  updateFileDisplay(field);
  return outer;
}

async function browseFile(field) {
  if (taskRunning) return;
  const api = bridge();
  if (!api?.browse_file) {
    toast('請在 Partvera Windows 視窗中選取檔案。');
    return;
  }
  const choice = ++field.choiceRevision;
  field.edited = true;
  try {
    const path = await api.browse_file('Excel 檔案 (' + field.types + ')', field.types);
    if (path && !taskRunning && choice === field.choiceRevision) setFile(field, path);
  } catch {
    toast('無法開啟選檔視窗。', 'warning');
  }
}

async function dropFile(event, field) {
  event.preventDefault();
  event.stopPropagation();
  field.zone.classList.remove('drag-over');
  const file = event.dataTransfer.files[0];
  if (!file || taskRunning) return;
  const choice = ++field.choiceRevision;
  field.edited = true;
  try {
    try {
      window.chrome?.webview?.postMessageWithAdditionalObjects?.('FilesDropped', event.dataTransfer.files);
    } catch (error) {
      console.warn('WebView2 drop', error);
    }
    const path = await bridge()?.resolve_dropped_file?.(file.name) || file.path;
    if (taskRunning || choice !== field.choiceRevision) return;
    if (path) setFile(field, path);
    else showFieldWarning(field, '無法解析拖放檔案的路徑，請使用瀏覽選取。');
  } catch {
    if (choice === field.choiceRevision) showFieldWarning(field, '讀取拖放檔案失敗，請使用瀏覽選取。');
  }
}

function showFieldWarning(field, message = '') {
  field.zone.dataset.invalid = String(Boolean(message));
  field.input.setAttribute('aria-invalid', String(Boolean(message)));
  field.warning.textContent = message;
  field.warning.hidden = !message;
}

function updateFileDisplay(field) {
  const path = field.path;
  const effective = path || field.automaticTemplate;
  field.input.value = path ? basename(path) : '';
  field.input.title = effective || field.label;
  field.clear.hidden = !path;
  field.zone.classList.toggle('has-file', Boolean(effective));
  if (field.optional) {
    field.input.placeholder = effective ? basename(effective) : '自動尋找公版';
    if (!path) {
      field.insights.textContent = effective ? '自動選用 · ' + parentPath(effective)
        : (field.id === 'critical_tpl_path' ? '優先搜尋 templates 與來源資料夾' : '優先搜尋 BOM 所在資料夾');
      field.insights.title = effective;
    }
  } else if (!path) {
    field.insights.textContent = 'Excel 工作簿';
    field.insights.title = '';
  }
}

function setFile(field, path) {
  const changed = field.path !== path;
  field.path = path;
  field.revision++;
  showFieldWarning(field);
  field.insights.dataset.tone = '';
  if (path) {
    field.insights.textContent = '正在讀取工作簿…';
    field.insights.title = path;
  }
  updateFileDisplay(field);
  if (field.id === 'bom_path') {
    if (changed) {
      bomSelection = null;
      bomAnalysis = null;
      byId('pcode').value = '';
      byId('bom-analysis').open = false;
      byId('bom-source-list').replaceChildren();
      byId('bom-output-list').replaceChildren();
    }
    if (path && !byId('pcode').value.trim()) {
      const match = /^[a-z0-9]{3,12}/i.exec(basename(path));
      if (match) byId('pcode').value = match[0];
    }
    refreshBomAnalysis();
  }
  if (field.id === 'critical_path') {
    if (changed) {
      criticalData = null;
      byId('critical-project').value = '';
      renderCritical({});
    }
    refreshCritical();
  }
  if (path) inspectFile(field, path, field.revision);
  updateReadiness();
  queuePreview(field.taskId);
}

async function inspectFile(field, path, revision) {
  try {
    const data = await bridge()?.inspect_file?.(path);
    if (field.revision !== revision) return;
    if (data?.valid) {
      field.insights.textContent = data.file_size + '  ·  ' + data.sheet_count + ' 張工作表';
      field.insights.title = [path, ...data.sheets, data.mtime].filter(Boolean).join('\n');
      return;
    }
    field.insights.textContent = data ? '無法預檢工作簿' : '已選取檔案';
    if (data?.error) {
      field.insights.dataset.tone = 'warning';
      field.insights.title = data.error;
    }
  } catch {
    if (field.revision === revision) field.insights.textContent = '無法預檢工作簿';
  }
}

function updateBomSelection(sheet, checked, column) {
  const selection = bomSelection === null ? Object.fromEntries(bomAnalysis.sources
    .filter(source => source.selected).map(source => [source.name, source.column ?? null])) : { ...bomSelection };
  if (checked) selection[sheet] = column;
  else delete selection[sheet];
  bomSelection = selection;
  refreshBomAnalysis();
}

function renderBomAnalysis(result) {
  const sourceList = byId('bom-source-list');
  const error = byId('bom-analysis-error');
  const status = byId('bom-analysis-status');
  const outputList = byId('bom-output-list');
  const focused = sourceList.contains(document.activeElement) ? document.activeElement.dataset.control : null;
  const errors = result.errors || [];
  sourceList.replaceChildren();
  outputList.replaceChildren();
  for (const [index, source] of (result.sources || []).entries()) {
    const entry = document.createElement('div');
    entry.className = 'bom-source';
    const label = document.createElement('label');
    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.checked = source.selected;
    checkbox.disabled = !source.eligible;
    checkbox.dataset.control = 'sheet-' + index;
    checkbox.addEventListener('change', () => updateBomSelection(source.name, checkbox.checked, source.column ?? null));
    const name = document.createElement('span');
    name.textContent = source.name;
    label.append(checkbox, name);
    const metadata = document.createElement('small');
    metadata.textContent = [source.role, source.state !== 'visible' ? '隱藏' : '',
      source.part_columns.length ? '料號 ' + source.part_columns.join('、') : ''].filter(Boolean).join(' · ');
    entry.append(label, metadata);
    if (source.selected && source.columns.length) {
      const select = document.createElement('select');
      select.setAttribute('aria-label', source.name + ' 的料號欄');
      select.dataset.control = 'column-' + index;
      select.add(new Option('請選擇料號欄', ''));
      for (const column of source.columns) select.add(new Option(column.label, column.index));
      select.value = source.column ?? '';
      select.addEventListener('change', () => updateBomSelection(source.name, true, Number(select.value) || null));
      entry.append(select);
    }
    sourceList.append(entry);
  }
  for (const item of result.source_counts || []) {
    const line = document.createElement('li');
    line.textContent = item.sheet + ' · ' + item.count + ' 筆';
    outputList.append(line);
  }
  if (focused) sourceList.querySelector('[data-control="' + focused + '"]')?.focus();
  error.textContent = errors.join(' ');
  error.hidden = !errors.length;
  const count = result.row_count || 0;
  const fallback = result.fallback_count || 0;
  const highlighted = result.highlighted_count || 0;
  status.textContent = result.signature ? [
    count ? '同一頁 · ' + count + ' 筆料件' : '0 筆料件',
    fallback ? fallback + ' 筆使用備用料號' : '',
    highlighted ? highlighted + ' 筆有淡橘標示' : '',
  ].filter(Boolean).join(' · ') : '分析失敗';
  status.dataset.tone = errors.length || highlighted ? 'warning' : '';
  if (errors.length) byId('bom-analysis').open = true;
}

async function refreshBomAnalysis() {
  const api = bridge();
  const path = fileFields.get('bom_path').path;
  const view = byId('bom-analysis');
  const revision = ++bomAnalysisRevision;
  const previous = bomAnalysis?.signature;
  view.hidden = !api?.analyze_bom || !path;
  if (view.hidden) {
    bomAnalysisPending = false;
    bomAnalysis = null;
    updateControls();
    return true;
  }
  bomAnalysisPending = true;
  byId('bom-analysis-status').textContent = '分析中…';
  updateControls();
  try {
    let result = await api.analyze_bom(path, bomSelection);
    if (revision !== bomAnalysisRevision) return false;
    const changed = previous && result.signature && previous !== result.signature;
    if (changed && bomSelection !== null) {
      bomSelection = null;
      result = await api.analyze_bom(path, null);
      if (revision !== bomAnalysisRevision) return false;
    }
    bomAnalysis = result;
    renderBomAnalysis(result);
    if (changed) {
      view.open = true;
      toast('BOM 已更新，請檢查新的轉換預覽。', 'warning');
    }
    return !changed && Boolean(result.signature) && !result.errors?.length;
  } catch {
    if (revision === bomAnalysisRevision) {
      bomAnalysis = null;
      renderBomAnalysis({ errors: ['無法分析 BOM，請重新選取檔案。'] });
    }
    return false;
  } finally {
    if (revision === bomAnalysisRevision) {
      bomAnalysisPending = false;
      updateControls();
    }
  }
}

function criticalChecked() {
  return Array.from(byId('critical-list').querySelectorAll('input:checked'), input => input.value);
}

function updateCriticalCount() {
  const count = criticalData?.parts?.length || 0;
  const selected = criticalChecked().length;
  const toggle = byId('critical-all');
  toggle.checked = count > 0 && selected === count;
  toggle.indeterminate = selected > 0 && selected < count;
  byId('critical-status').textContent = count
    ? '已選 ' + selected + ' / ' + count + ' 筆外觀件' + (criticalData.duplicates ? ' · 已合併 ' + criticalData.duplicates + ' 筆重複' : '')
    : '此 Test Plan 沒有標記為外觀件的料件。';
}

function renderCritical(data) {
  const list = byId('critical-list');
  const parts = data.parts || [];
  list.replaceChildren();
  list.hidden = byId('critical-toggle').hidden = parts.length === 0;
  if (!parts.length) {
    byId('critical-status').textContent = data.error || (data.signature
      ? '此 Test Plan 沒有標記為外觀件的料件。' : '選取 Test Plan 後顯示外觀件。');
    byId('critical-status').classList.toggle('critical-pending', Boolean(data.error));
    return;
  }
  byId('critical-status').classList.remove('critical-pending');
  const table = document.createElement('table');
  const head = table.createTHead().insertRow();
  for (const heading of ['匯出', '色版', '美律料號', '零件描述', '供應商']) {
    const cell = document.createElement('th');
    cell.scope = 'col';
    cell.textContent = heading;
    head.append(cell);
  }
  const body = table.createTBody();
  for (const part of parts) {
    const row = body.insertRow();
    row.title = part.sheet + ' · 第 ' + part.row + ' 列';
    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.checked = true;
    checkbox.value = part.id;
    checkbox.setAttribute('aria-label', '匯出 ' + [part.name, part.number, part.variant].filter(Boolean).join(' '));
    checkbox.addEventListener('change', updateCriticalCount);
    row.insertCell().append(checkbox);
    const fields = [[part.variant || '—', false], [part.number || '待補', part.pending_number],
      [part.name || '—', false], [part.supplier || '待補', part.pending_supplier]];
    for (const [value, pending] of fields) {
      const cell = row.insertCell();
      cell.textContent = value;
      if (pending) cell.className = 'critical-pending';
    }
  }
  list.append(table);
  updateCriticalCount();
}

async function refreshCritical() {
  const path = fileFields.get('critical_path').path;
  const api = bridge();
  const revision = ++criticalRevision;
  if (!path || !api?.analyze_critical) {
    criticalPending = false;
    updateControls();
    return;
  }
  criticalPending = true;
  byId('critical-status').textContent = '正在分析外觀件…';
  updateControls();
  try {
    const data = await api.analyze_critical(path);
    if (revision !== criticalRevision) return;
    if (!criticalData || criticalData.signature !== data.signature || data.error) {
      const changed = criticalData?.signature && data.signature;
      criticalData = data;
      if (!byId('critical-project').value.trim()) byId('critical-project').value = data.project || '';
      renderCritical(data);
      if (changed) toast('Test Plan 已更新，請重新確認勾選的料件。', 'warning');
    } else {
      updateCriticalCount();
    }
  } catch {
    if (revision !== criticalRevision) return;
    criticalData = null;
    renderCritical({ error: '無法分析 Test Plan，請重新選取檔案。' });
  } finally {
    if (revision === criticalRevision) {
      criticalPending = false;
      updateControls();
      queuePreview('critical');
    }
  }
}

async function autoDetect(taskId) {
  if (taskRunning || scanInProgress || !bridge()?.auto_detect_files) return;
  scanInProgress = true;
  updateControls();
  const revisions = new Map(Array.from(fileFields, ([id, field]) => [id, field.choiceRevision]));
  let found = false;
  try {
    const result = await bridge().auto_detect_files();
    if (taskRunning) return;
    for (const [id, path] of Object.entries(result || {})) {
      const field = fileFields.get(id);
      if (!path || !field || field.optional || (taskId && taskId !== field.taskId)) continue;
      if (revisions.get(id) !== field.choiceRevision || (!taskId && field.edited)) continue;
      setFile(field, path);
      found = true;
    }
    if (taskId && !found) toast('工作目錄內沒有找到這項任務的檔案。');
  } catch {
    if (taskId) toast('重新偵測失敗。', 'warning');
  } finally {
    scanInProgress = false;
    updateControls();
    refreshPreview(taskId || activeTask);
  }
}

function taskArgs(id) {
  const args = {};
  for (const config of tasks[id].fields) args[config.key || config.id] = fileFields.get(config.id).path;
  if (id === 'bom') {
    args.pcode = byId('pcode').value.trim();
    args.start_row = byId('start_row').value || '5';
    if (bomAnalysis?.signature) {
      args.bom_signature = bomAnalysis.signature;
      args.sheet_selection = bomSelection;
    }
  }
  if (id === 'critical') {
    args.pcode = byId('critical-project').value.trim();
    args.critical_signature = criticalData?.signature;
    args.selected = criticalChecked();
  }
  return args;
}

function renderOutput(id, preview) {
  const view = panels.get(id);
  const task = tasks[id];
  const output = preview.output || '';
  view.outputName.textContent = output ? basename(output) : task.emptyOutput;
  view.outputName.title = output;
  view.outputPath.textContent = output ? parentPath(output) : task.destination;
  view.outputPath.title = output;
  view.outputExtra.textContent = task.inPlace && output ? '執行前會請你確認修改原檔。'
    : preview.exists ? (id === 'split' ? '此資料夾已存在，可能更新同名檔案。' : '已有同名檔案，執行時可能更新。') : '';
  view.outputExtra.hidden = !view.outputExtra.textContent;
  view.outputExtra.dataset.tone = preview.exists ? 'warning' : '';
}

async function refreshPreview(id) {
  if (tasks[id]?.nonTask || !bridge()?.preview_task) return;
  const view = panels.get(id);
  clearTimeout(view.previewTimer);
  const revision = ++view.previewRevision;
  try {
    const result = await bridge().preview_task(tasks[id].action, taskArgs(id));
    if (revision !== view.previewRevision) return;
    renderOutput(id, result || {});
    if (id === 'bom' || id === 'critical') {
      const template = fileFields.get(id === 'bom' ? 'tpl_path' : 'critical_tpl_path');
      template.automaticTemplate = result?.template || '';
      updateFileDisplay(template);
    }
  } catch {
    if (revision === view.previewRevision) renderOutput(id, {});
  }
}

function queuePreview(id) {
  const view = panels.get(id);
  view.previewRevision++;
  clearTimeout(view.previewTimer);
  view.previewTimer = setTimeout(() => refreshPreview(id), 120);
}

function validateTask(id, args) {
  for (const config of tasks[id].fields) {
    if (config.optional || args[config.key || config.id]) continue;
    const field = fileFields.get(config.id);
    showFieldWarning(field, '請先選取' + config.label + '。');
    field.browse.focus();
    return false;
  }
  if (id === 'critical') {
    const project = byId('critical-project');
    if (!project.reportValidity()) return false;
    if (!criticalData?.signature || !args.selected.length) {
      toast('請至少選取一筆外觀件。', 'warning');
      return false;
    }
  }
  if (id !== 'bom' && id !== 'critical') return true;
  const rows = byId('start_row');
  const project = byId(id === 'bom' ? 'pcode' : 'critical-project');
  if (id === 'bom' && !rows.reportValidity()) return false;
  if (/[<>:"/\\|?*\u0000-\u001f]/u.test(args.pcode)) {
    toast('專案代碼含有 Windows 檔名無法使用的字元。', 'warning');
    project.focus();
    return false;
  }
  return true;
}

function confirmAction({ title, message, name = '', detail = '', confirmText = '確認' }) {
  const dialog = byId('confirm-dialog');
  if (dialog.open) return Promise.resolve(false);
  dialog.querySelector('h2').textContent = title;
  dialog.querySelector('p').textContent = message;
  const dangerBtn = dialog.querySelector('.button-danger');
  if (dangerBtn) dangerBtn.textContent = confirmText;
  const fileBox = dialog.querySelector('.confirm-file');
  if (fileBox) fileBox.hidden = !name && !detail;
  byId('confirm-file-name').textContent = name;
  byId('confirm-file-path').textContent = detail;
  dialog.returnValue = 'cancel';
  dialog.showModal();
  return new Promise(resolve => {
    dialog.addEventListener('close', () => resolve(dialog.returnValue === 'confirm'), { once: true });
  });
}

function confirmInPlace(path) {
  return confirmAction({
    title: '清理這個工作簿的定義名稱？',
    message: 'Partvera 會移除損壞或可能衝突的定義名稱，並儲存至原始檔案。',
    name: basename(path),
    detail: path,
    confirmText: '清理並儲存',
  });
}

function updateControls() {
  for (const [id, view] of panels) {
    if (!view.run) continue;
    view.scan.disabled = taskRunning || scanInProgress;
    view.run.disabled = taskRunning || (id === 'bom' && bomAnalysisPending) || (id === 'critical' && criticalPending);
    const running = runningTask === id && taskRunning;
    view.run.querySelector('.run-label').textContent = running ? '執行中…' : tasks[id].run;
  }
  for (const field of fileFields.values()) {
    field.input.disabled = taskRunning;
    field.browse.disabled = taskRunning;
    field.clear.disabled = taskRunning;
  }
  byId('pcode').disabled = taskRunning;
  byId('start_row').disabled = taskRunning;
  byId('bom-source-list').inert = taskRunning;
  byId('critical-list').inert = taskRunning || criticalPending;
  byId('critical-all').disabled = taskRunning || criticalPending;
  byId('critical-project').disabled = taskRunning;
  byId('btn-interrupt').hidden = !taskRunning;
  if (!taskRunning) byId('btn-interrupt').disabled = false;
}

async function runTask(id) {
  if (taskRunning) return;
  const api = bridge();
  if (!api?.run_task) {
    toast('請在 Partvera Windows 視窗中執行任務。');
    return;
  }
  if (id === 'bom' && api.analyze_bom && fileFields.get('bom_path').path && !await refreshBomAnalysis()) return;
  const args = taskArgs(id);
  if (!validateTask(id, args)) return;
  prepareAudio();
  if (tasks[id].inPlace) {
    if (!await confirmInPlace(args.plan_path)) return;
    args.confirm_in_place = true;
  }
  if (taskRunning) return;
  taskRunning = true;
  runningTask = id;
  outputPath = '';
  taskLogStart = logSequence;
  seekTaskError = false;
  byId('btn-open-result').hidden = true;
  byId('btn-mail-handoff').hidden = true;
  byId('task-metrics').hidden = false;
  byId('btn-interrupt').disabled = false;
  updateControls();
  setStatus('running', tasks[id].title, '正在準備工作簿…');
  setProgress(0, true);
  startTimer();
  try {
    const accepted = await api.run_task(tasks[id].action, args);
    if (accepted === false && taskRunning) updateProgress(0, '已有任務正在執行。', true, '', 'error');
  } catch {
    if (taskRunning) updateProgress(0, '無法啟動任務。', true, '', 'error');
  }
}

function updateReadiness() {
  if (byId('status-bar').dataset.state !== 'idle') return;
  if (tasks[activeTask]?.nonTask) {
    setStatus('idle', '就緒', '可編輯範本、通訊錄或建立 Outlook 草稿。');
    return;
  }
  const ready = tasks[activeTask].fields.every(field => field.optional || fileFields.get(field.id).path);
  const detail = ready ? '已填妥必要檔案，可開始執行。' : '選取來源檔後即可開始。';
  setStatus('idle', '就緒', detail);
}

function setStatus(state, title, detail) {
  byId('status-bar').dataset.state = state;
  byId('status-label').textContent = title;
  const line = String(detail || '').split(/\r?\n/).find(text => text.trim())?.trim() || '';
  byId('status-detail').textContent = line;
  byId('status-detail').title = line;
}

function setProgress(percent, indeterminate = false) {
  const track = byId('progress-track');
  const fill = byId('progress-bar');
  track.classList.toggle('indeterminate', indeterminate);
  if (indeterminate) {
    track.removeAttribute('aria-valuenow');
    fill.style.width = '';
    byId('progress-percent').textContent = '—';
  } else {
    const amount = Math.max(0, Math.min(100, Math.round(percent)));
    track.setAttribute('aria-valuenow', String(amount));
    fill.style.width = amount + '%';
    byId('progress-percent').textContent = amount + '%';
  }
}

function startTimer() {
  const label = byId('task-timer');
  taskStartedAt = Date.now();
  label.textContent = '00:00';
  timer = setInterval(() => {
    const seconds = Math.floor((Date.now() - taskStartedAt) / 1000);
    label.textContent = [Math.floor(seconds / 60), seconds % 60].map(n => String(n).padStart(2, '0')).join(':');
  }, 1000);
}

window.updateProgress = function (percent, message, done = false, path = '', outcome = '') {
  if (!taskRunning) return;
  if (!done) {
    if (percent !== null) setProgress(percent, percent === 0);
    if (!byId('btn-interrupt').disabled && message && !/^\s*(Traceback|\[錯誤\]|\[警告\])/.test(message)) {
      setStatus('running', tasks[runningTask].title, message);
    }
    return;
  }

  const finishedTask = runningTask;
  taskRunning = false;
  runningTask = '';
  clearInterval(timer);
  updateControls();
  outputPath = outcome === 'success' ? path : '';
  byId('btn-open-result').hidden = !outputPath;
  byId('task-metrics').hidden = outcome !== 'success';
  if (outcome === 'success') {
    if (finishedTask && finishedTask !== 'clean' && outputPath) {
      const pcode = finishedTask === 'bom' ? byId('pcode').value.trim()
        : (finishedTask === 'critical' ? byId('critical-project').value.trim() : '');
      lastFinishedRun = { taskId: finishedTask, path: outputPath, pcode };
      byId('btn-mail-handoff').hidden = false;
    }
    setProgress(100);
    setStatus('success', '已完成', message);
    playSuccessChime();
  } else if (outcome === 'cancelled') {
    setStatus('cancelled', '已取消', message);
  } else {
    setStatus('error', '執行失敗', message);
    seekTaskError = true;
    toggleDrawer(true);
    setConsoleFilter(true);
    if (!seekLatestError()) {
      const failedRun = taskLogStart;
      setTimeout(() => {
        if (seekTaskError && taskLogStart === failedRun) window.appendLogsBatch('[錯誤] ' + message + '\n');
      }, 160);
    }
  }
};

async function interruptTask() {
  if (!taskRunning || !bridge()?.trigger_interrupt) return;
  const button = byId('btn-interrupt');
  button.disabled = true;
  setStatus('running', '正在取消', '等待目前的 Excel 操作安全結束。');
  try {
    await bridge().trigger_interrupt();
  } catch {
    if (taskRunning) {
      button.disabled = false;
      setStatus('running', tasks[runningTask].title, '取消未送出，請再試一次。');
    }
  }
}

function toggleDrawer(open) {
  const drawer = byId('console-drawer');
  drawer.hidden = !open;
  byId('btn-status-drawer').setAttribute('aria-expanded', String(open));
  if (open && consoleAtBottom) scrollToBottom();
}

function scrollToBottom() {
  const scroll = byId('console-scroll');
  scroll.scrollTop = scroll.scrollHeight;
  consoleAtBottom = true;
  byId('new-msg-bubble').hidden = true;
}

function setConsoleFilter(warningsOnly) {
  byId('filter-all').setAttribute('aria-pressed', String(!warningsOnly));
  byId('filter-warn-err').setAttribute('aria-pressed', String(warningsOnly));
  byId('console-stream').classList.toggle('warnings-only', warningsOnly);
  if (consoleAtBottom) scrollToBottom();
}

function warningLines() {
  return Array.from(byId('console-stream').querySelectorAll('.log-line-error, .log-line-warn'));
}

function refreshLogCounts() {
  const lines = warningLines();
  const index = lines.indexOf(logCursor);
  byId('log-count-badge').textContent = logCount;
  byId('warn-err-count').textContent = lines.length;
  byId('btn-next-err').hidden = !lines.length;
  byId('err-jump-idx').textContent = index + 1;
  byId('err-jump-total').textContent = lines.length;
}

function selectLogLine(target) {
  logCursor?.classList.remove('log-line-highlight');
  logCursor = target;
  target.classList.add('log-line-highlight');
  if (byId('console-drawer').hidden) toggleDrawer(true);
  target.scrollIntoView({ block: 'center' });
  refreshLogCounts();
}

function seekLatestError() {
  const lines = warningLines().filter(line => Number(line.dataset.sequence) > taskLogStart);
  const firstError = lines.find(line => line.classList.contains('log-line-error'));
  if (!firstError) return false;
  seekTaskError = false;
  selectLogLine(firstError);
  return true;
}

function jumpToNextWarnOrError() {
  const lines = warningLines();
  if (lines.length) selectLogLine(lines[(lines.indexOf(logCursor) + 1) % lines.length]);
}

window.appendLogsBatch = function (raw) {
  const stream = byId('console-stream');
  const chunks = (logBuffer + raw).split('\n');
  logBuffer = chunks.pop();
  const fragment = document.createDocumentFragment();
  for (const chunk of chunks) {
    const line = chunk.replace(/\r/g, '').trimEnd();
    if (!line.trim() || (chunk.includes('\r') && (line.includes('█') || line.includes('%')))) continue;
    const element = document.createElement('div');
    element.dataset.sequence = ++logSequence;
    logCount++;
    if (/\[錯誤\]|Error|Traceback|❌/.test(line)) element.className = 'log-line-error';
    else if (/\[警告\]|Warning|⚠/.test(line)) element.className = 'log-line-warn';
    else if (/✓|完成|成功/.test(line)) element.className = 'log-line-success';
    element.textContent = line;
    fragment.append(element);
  }
  if (!fragment.childElementCount) return;
  stream.append(fragment);
  while (stream.childElementCount > 800) stream.firstElementChild.remove();
  if (logCursor && !logCursor.isConnected) logCursor = null;
  refreshLogCounts();
  if (seekTaskError && seekLatestError()) return;
  if (consoleAtBottom) scrollToBottom();
  else byId('new-msg-bubble').hidden = false;
};

function clearLogs() {
  byId('console-stream').replaceChildren();
  logCount = 0;
  logBuffer = '';
  logCursor = null;
  refreshLogCounts();
  scrollToBottom();
}

async function copyLogs() {
  const text = Array.from(byId('console-stream').children, child => child.textContent).join('\n');
  try {
    await navigator.clipboard.writeText(text);
    toast('已複製日誌。');
  } catch {
    toast('無法複製日誌。', 'warning');
  }
}

async function syncSettingsFromBackend() {
  if (!bridge()?.settings_get) return;
  try {
    const remote = await bridge().settings_get();
    if (!remote || typeof remote !== 'object') return;
    const migrate = {};
    if (remote.theme === 'dark' || remote.theme === 'light') {
      setTheme(remote.theme);
      try { localStorage.setItem('partvera.theme', remote.theme); } catch {}
    } else {
      const localTheme = preference('theme');
      if (localTheme === 'dark' || localTheme === 'light') migrate.theme = localTheme;
    }
    if (remote.sound === 'on' || remote.sound === 'off') {
      setSound(remote.sound !== 'off');
      try { localStorage.setItem('partvera.sound', remote.sound); } catch {}
    } else {
      const localSound = preference('sound');
      if (localSound === 'on' || localSound === 'off') migrate.sound = localSound;
    }
    if (remote.task && Object.hasOwn(tasks, remote.task)) {
      if (activeTask !== remote.task) activateTask(remote.task, { remember: false });
      try { localStorage.setItem('partvera.task', remote.task); } catch {}
    } else {
      const localTask = preference('task');
      if (localTask) migrate.task = localTask;
    }
    if (remote.mailDraft && typeof remote.mailDraft === 'object') {
      applyMailDraftObject(remote.mailDraft);
      try { localStorage.setItem('partvera.mailDraft', JSON.stringify(mailState.draft)); } catch {}
      renderMailCompose({ keepCurrentRcpt: true });
    } else {
      try {
        const raw = localStorage.getItem('partvera.mailDraft');
        if (raw) migrate.mailDraft = JSON.parse(raw);
      } catch {}
    }
    if (Object.keys(migrate).length && bridge()?.settings_save) {
      bridge().settings_save(migrate).catch(() => {});
    }
  } catch (err) {
    console.warn('同步系統設定失敗', err);
  }
}

function initializeBridge() {
  if (bridgeStarted || !bridge()) return;
  bridgeStarted = true;
  if (bridge().app_version) {
    bridge().app_version().then(version => {
      document.getElementById('app-version').textContent = 'v' + version;
    }).catch(console.warn);
  }
  syncSettingsFromBackend();
  autoDetect();
  loadMailData();
}

/* ==================== 郵件草稿與通訊錄模組 ==================== */
const mailState = {
  templates: [],
  presets: { '供應商': [] },
  contacts: {},
  subtab: 'compose',
  editingTplId: null,
  selectedPreset: '供應商',
  selectedVendor: null,
  contactQuery: '',
  draft: {
    templateId: '',
    vars: {},
    to: '',
    cc: '',
    attachments: [],
    lastVendorEmails: [],
    preserveSig: true,
  },
};

const EMAIL_FORMAT_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function splitRecipients(raw) {
  const seen = new Set();
  const out = [];
  for (const part of String(raw || '').split(/[;；,，、\r\n]+/)) {
    const addr = part.trim();
    if (!addr) continue;
    const key = addr.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      out.push(addr);
    }
  }
  return out;
}

function findInvalidEmails(raw) {
  return splitRecipients(raw).filter(addr => !EMAIL_FORMAT_RE.test(addr));
}

function applyMailDraftObject(saved) {
  if (!saved || typeof saved !== 'object') return;
  mailState.draft = {
    templateId: String(saved.templateId || ''),
    vars: saved.vars && typeof saved.vars === 'object' ? { ...saved.vars } : {},
    to: String(saved.to || ''),
    cc: String(saved.cc || ''),
    attachments: Array.isArray(saved.attachments) ? saved.attachments.filter(Boolean) : [],
    lastVendorEmails: Array.isArray(saved.lastVendorEmails) ? saved.lastVendorEmails : [],
    preserveSig: saved.preserveSig !== false,
  };
}

function saveMailDraftToStorage() {
  try {
    localStorage.setItem('partvera.mailDraft', JSON.stringify(mailState.draft));
  } catch {
    // 忽略停用儲存空間的情境
  }
  queueBackendSettingsSave({ mailDraft: { ...mailState.draft } });
}

function loadMailDraftFromStorage() {
  try {
    const raw = localStorage.getItem('partvera.mailDraft');
    if (!raw) return;
    applyMailDraftObject(JSON.parse(raw));
  } catch {
    // 忽略無效暫存
  }
}

function extractTemplateVars(tpl) {
  if (!tpl) return [];
  const combined = `${tpl.subject || ''} ${tpl.body || ''} ${tpl.to || ''} ${tpl.cc || ''}`;
  const seen = new Set();
  const result = [];
  for (const match of combined.matchAll(/\{([^{}]+)\}/g)) {
    const key = match[1].trim();
    if (key && !seen.has(key)) {
      seen.add(key);
      result.push(key);
    }
  }
  return result;
}

function substituteTemplate(text, vars) {
  return String(text || '').replace(/\{([^{}]+)\}/g, (full, key) => {
    const val = vars[key.trim()];
    return val !== undefined && val !== '' ? val : full;
  });
}

function enableDragReorder(container, onReorder) {
  let dragged = null;
  const clearIndicators = () => {
    for (const item of container.children) item.classList.remove('drag-over-top', 'drag-over-bottom');
  };
  container.addEventListener('dragstart', event => {
    const item = event.target.closest('.drag-item');
    if (!item || item.parentElement !== container) return;
    dragged = item;
    item.classList.add('dragging');
    event.dataTransfer.effectAllowed = 'move';
    event.dataTransfer.setData('text/plain', item.dataset.key || '');
  });
  container.addEventListener('dragover', event => {
    if (!dragged) return;
    const target = event.target.closest('.drag-item');
    if (!target || target === dragged || target.parentElement !== container) return;
    event.preventDefault();
    clearIndicators();
    const rect = target.getBoundingClientRect();
    target.classList.add(event.clientY < rect.top + rect.height / 2 ? 'drag-over-top' : 'drag-over-bottom');
  });
  container.addEventListener('drop', event => {
    if (!dragged) return;
    event.preventDefault();
    event.stopPropagation();
    const target = event.target.closest('.drag-item');
    if (target && target !== dragged && target.parentElement === container) {
      const rect = target.getBoundingClientRect();
      const after = event.clientY >= rect.top + rect.height / 2;
      container.insertBefore(dragged, after ? target.nextSibling : target);
      const keys = Array.from(container.querySelectorAll(':scope > .drag-item'), el => el.dataset.key);
      onReorder(keys);
    }
    clearIndicators();
  });
  container.addEventListener('dragend', () => {
    dragged?.classList.remove('dragging');
    dragged = null;
    clearIndicators();
  });
}

function switchMailSubtab(subtab) {
  mailState.subtab = subtab;
  for (const tab of document.querySelectorAll('.mail-subtab')) {
    tab.setAttribute('aria-selected', String(tab.dataset.subtab === subtab));
  }
  for (const name of ['compose', 'templates', 'presets', 'contacts']) {
    byId('mail-pane-' + name).hidden = name !== subtab;
  }
}

function currentMailTemplate() {
  return mailState.templates.find(t => t.id === mailState.draft.templateId) || mailState.templates[0] || null;
}

function applyVendorEmailsToTo(vendorName) {
  const newEmails = splitRecipients(mailState.contacts[vendorName] || '');
  const prevAuto = new Set(mailState.draft.lastVendorEmails.map(e => e.toLowerCase()));
  const kept = splitRecipients(mailState.draft.to).filter(addr => !prevAuto.has(addr.toLowerCase()));
  const merged = splitRecipients([...kept, ...newEmails].join('; '));
  mailState.draft.to = merged.join('; ');
  mailState.draft.lastVendorEmails = newEmails;
  byId('mail-compose-to').value = mailState.draft.to;
}

function renderMailComposeVars() {
  const container = byId('mail-vars-container');
  container.replaceChildren();
  const tpl = currentMailTemplate();
  const varNames = extractTemplateVars(tpl);
  for (const [idx, name] of varNames.entries()) {
    const wrap = document.createElement('div');
    wrap.className = 'mail-field mail-var-combo';
    const label = document.createElement('label');
    label.textContent = name;
    const input = document.createElement('input');
    input.id = `mail-var-${idx}`;
    label.htmlFor = input.id;
    input.type = 'text';
    input.className = 'mail-input';
    input.placeholder = `填入 ${name}`;
    input.value = mailState.draft.vars[name] || '';
    const options = mailState.presets[name] || [];
    if (options.length) {
      const select = document.createElement('select');
      select.setAttribute('aria-label', `${name} 常用清單`);
      select.add(new Option(`快速選取 ${name}…`, ''));
      for (const opt of options) select.add(new Option(opt, opt));
      if (options.includes(input.value)) select.value = input.value;
      select.addEventListener('change', () => {
        if (!select.value) return;
        input.value = select.value;
        mailState.draft.vars[name] = select.value;
        if (name === '供應商') applyVendorEmailsToTo(select.value);
        saveMailDraftToStorage();
        updateMailPreview();
      });
      wrap.append(label, select, input);
    } else {
      wrap.append(label, input);
    }
    input.addEventListener('input', () => {
      mailState.draft.vars[name] = input.value;
      if (name === '供應商' && mailState.contacts[input.value.trim()]) {
        applyVendorEmailsToTo(input.value.trim());
      }
      saveMailDraftToStorage();
      updateMailPreview();
    });
    container.append(wrap);
  }
}

function renderMailAttachments() {
  const list = byId('mail-attach-list');
  const summary = byId('mail-attach-summary');
  list.replaceChildren();
  const items = mailState.draft.attachments;
  summary.textContent = items.length ? `已附加 ${items.length} 個檔案` : '尚未附加檔案';
  for (const [idx, path] of items.entries()) {
    const li = document.createElement('li');
    li.className = 'mail-attach-item';
    const name = document.createElement('span');
    name.className = 'mail-attach-name';
    name.textContent = basename(path);
    name.title = path;
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.className = 'button button-icon drag-remove';
    remove.title = '移除附件';
    remove.setAttribute('aria-label', `移除附件 ${basename(path)}`);
    remove.append(makeGlyph('close'));
    remove.addEventListener('click', () => {
      mailState.draft.attachments.splice(idx, 1);
      saveMailDraftToStorage();
      renderMailAttachments();
      updateMailPreview();
    });
    li.append(name, remove);
    list.append(li);
  }
}

function addMailAttachments(paths) {
  let added = 0;
  for (const path of paths || []) {
    if (path && !mailState.draft.attachments.includes(path)) {
      mailState.draft.attachments.push(path);
      added++;
    }
  }
  if (added) {
    saveMailDraftToStorage();
    renderMailAttachments();
    updateMailPreview();
  }
}

function updateMailPreview() {
  const tpl = currentMailTemplate();
  if (!tpl) {
    byId('mail-preview-subject').textContent = '尚未建立範本';
    byId('mail-preview-body').textContent = '';
    byId('mail-preview-to').textContent = 'To: (無)';
    byId('mail-preview-cc').textContent = 'Cc: (無)';
    byId('mail-preview-att').textContent = `附件: ${mailState.draft.attachments.length} 個`;
    byId('mail-preview-stats').textContent = '0 字元';
    return;
  }
  const subj = substituteTemplate(tpl.subject, mailState.draft.vars);
  const body = substituteTemplate(tpl.body, mailState.draft.vars);
  const to = splitRecipients(mailState.draft.to).join('; ');
  const cc = splitRecipients(mailState.draft.cc).join('; ');
  byId('mail-preview-subject').textContent = subj || '(無主旨)';
  byId('mail-preview-body').textContent = body;
  byId('mail-preview-to').textContent = `To: ${to || '(無)'}`;
  byId('mail-preview-cc').textContent = `Cc: ${cc || '(無)'}`;
  byId('mail-preview-att').textContent = `附件: ${mailState.draft.attachments.length} 個`;
  byId('mail-preview-stats').textContent = `${body.length} 字元`;
}

function renderMailCompose({ keepCurrentRcpt = true } = {}) {
  const select = byId('mail-template-select');
  select.replaceChildren();
  for (const tpl of mailState.templates) select.add(new Option(tpl.name, tpl.id));
  const current = currentMailTemplate();
  if (current) {
    mailState.draft.templateId = current.id;
    select.value = current.id;
    if (!keepCurrentRcpt) {
      mailState.draft.to = current.to || '';
      mailState.draft.cc = current.cc || '';
      mailState.draft.lastVendorEmails = [];
      if (mailState.draft.vars['供應商']) applyVendorEmailsToTo(mailState.draft.vars['供應商']);
    }
  }
  byId('mail-compose-to').value = mailState.draft.to;
  byId('mail-compose-cc').value = mailState.draft.cc;
  byId('mail-preserve-sig').checked = mailState.draft.preserveSig;
  renderMailComposeVars();
  renderMailAttachments();
  updateMailPreview();
}

function renderMailTemplateList() {
  const list = byId('mail-tpl-list');
  list.replaceChildren();
  for (const tpl of mailState.templates) {
    const li = document.createElement('li');
    li.className = 'drag-item' + (tpl.id === mailState.editingTplId ? ' active' : '');
    li.draggable = true;
    li.dataset.key = tpl.id;
    const handle = document.createElement('span');
    handle.className = 'drag-handle';
    handle.textContent = '⠿';
    const label = document.createElement('span');
    label.className = 'drag-label';
    label.textContent = tpl.name;
    li.append(handle, label);
    li.addEventListener('click', () => loadTemplateToEditor(tpl.id));
    list.append(li);
  }
}

function loadTemplateToEditor(id) {
  const tpl = mailState.templates.find(t => t.id === id);
  mailState.editingTplId = tpl ? tpl.id : null;
  byId('mail-tpl-editor-title').textContent = tpl ? `編輯範本 · ${tpl.name}` : '新增範本';
  byId('mail-tpl-name').value = tpl?.name || '';
  byId('mail-tpl-subject').value = tpl?.subject || '';
  byId('mail-tpl-to').value = tpl?.to || '';
  byId('mail-tpl-cc').value = tpl?.cc || '';
  byId('mail-tpl-body').value = tpl?.body || '';
  byId('mail-tpl-dup').disabled = !tpl;
  byId('mail-tpl-del').disabled = !tpl;
  renderMailTemplateList();
}

function renderMailPresetList() {
  const list = byId('mail-preset-list');
  list.replaceChildren();
  const keys = Object.keys(mailState.presets);
  if (!keys.includes(mailState.selectedPreset)) mailState.selectedPreset = keys[0] || '供應商';
  for (const key of keys) {
    const li = document.createElement('li');
    li.className = 'drag-item' + (key === mailState.selectedPreset ? ' active' : '');
    li.dataset.key = key;
    const label = document.createElement('span');
    label.className = 'drag-label';
    label.textContent = key;
    const count = document.createElement('span');
    count.className = 'drag-badge';
    count.textContent = (mailState.presets[key] || []).length;
    li.append(label, count);
    li.addEventListener('click', () => {
      mailState.selectedPreset = key;
      renderMailPresetList();
      renderMailPresetItems();
    });
    list.append(li);
  }
}

function renderMailPresetItems() {
  const key = mailState.selectedPreset;
  byId('mail-preset-title').textContent = `${key} 清單項目`;
  byId('mail-preset-del').hidden = key === '供應商';
  const container = byId('mail-preset-items');
  container.replaceChildren();
  for (const value of mailState.presets[key] || []) {
    const li = document.createElement('li');
    li.className = 'drag-item';
    li.draggable = true;
    li.dataset.key = value;
    const handle = document.createElement('span');
    handle.className = 'drag-handle';
    handle.textContent = '⠿';
    const label = document.createElement('span');
    label.className = 'drag-label';
    label.textContent = value;
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.className = 'button button-icon drag-remove';
    remove.title = '移除項目';
    remove.setAttribute('aria-label', `移除項目 ${value}`);
    remove.append(makeGlyph('close'));
    remove.addEventListener('click', async event => {
      event.stopPropagation();
      const next = (mailState.presets[key] || []).filter(item => item !== value);
      await savePresetOptions(key, next);
    });
    li.append(handle, label, remove);
    container.append(li);
  }
}

async function savePresetOptions(key, options) {
  const clean = [];
  const seen = new Set();
  for (const opt of options) {
    const text = String(opt || '').trim();
    if (text && !seen.has(text)) {
      seen.add(text);
      clean.push(text);
    }
  }
  if (bridge()?.mail_set_preset_options) {
    let res;
    try {
      res = await bridge().mail_set_preset_options(key, clean);
    } catch {
      renderMailPresetItems();
      toast('儲存常用清單失敗，請確認本機檔案權限。', 'warning');
      return false;
    }
    if (res?.success === false) {
      renderMailPresetItems();
      toast('儲存常用清單失敗，請確認本機檔案權限。', 'warning');
      return false;
    }
  }
  mailState.presets[key] = clean;
  if (key === '供應商') {
    const orderedContacts = {};
    for (const v of clean) {
      if (v in mailState.contacts) orderedContacts[v] = mailState.contacts[v];
    }
    mailState.contacts = orderedContacts;
    renderMailContactList();
  }
  renderMailPresetList();
  renderMailPresetItems();
  renderMailComposeVars();
  return true;
}

function updateVendorCountStatus(raw, { unsaved = false } = {}) {
  const countEl = byId('mail-contact-count');
  const count = splitRecipients(raw).length;
  const invalid = findInvalidEmails(raw);
  countEl.classList.toggle('mail-contact-count-warn', invalid.length > 0);
  if (invalid.length) {
    countEl.textContent = `偵測到 ${invalid.length} 筆格式異常信箱（例：${invalid[0]}），請檢查 @ 與網域`;
  } else if (count) {
    countEl.textContent = unsaved ? `已輸入 ${count} 組收件信箱（尚未儲存）` : `已設定 ${count} 組收件信箱`;
  } else {
    countEl.textContent = unsaved ? '尚未設定信箱' : '尚未設定信箱（分號、逗號或換行分隔）';
  }
}

function renderMailContactList() {
  const list = byId('mail-contact-list');
  list.replaceChildren();
  const allVendors = mailState.presets['供應商'] || [];
  if (!allVendors.includes(mailState.selectedVendor)) mailState.selectedVendor = allVendors[0] || null;
  const query = mailState.contactQuery.trim().toLowerCase();
  const vendors = query
    ? allVendors.filter(v => v.toLowerCase().includes(query) || String(mailState.contacts[v] || '').toLowerCase().includes(query))
    : allVendors;
  for (const vendor of vendors) {
    const emails = splitRecipients(mailState.contacts[vendor] || '');
    const li = document.createElement('li');
    li.className = 'drag-item' + (vendor === mailState.selectedVendor ? ' active' : '');
    li.draggable = !query;
    li.dataset.key = vendor;
    const handle = document.createElement('span');
    handle.className = 'drag-handle';
    handle.textContent = query ? '·' : '⠿';
    if (query) handle.title = '清除搜尋後可拖移排序';
    const label = document.createElement('span');
    label.className = 'drag-label';
    label.textContent = vendor;
    const badge = document.createElement('span');
    badge.className = 'drag-badge' + (emails.length ? ' has-email' : '');
    badge.textContent = emails.length ? `${emails.length} 信箱` : '未設定';
    li.append(handle, label, badge);
    li.addEventListener('click', () => loadVendorContact(vendor));
    list.append(li);
  }
  if (mailState.selectedVendor) loadVendorContact(mailState.selectedVendor, { renderList: false });
  else {
    byId('mail-contact-vendor-title').textContent = '尚未新增供應商';
    byId('mail-contact-emails').value = '';
    byId('mail-contact-count').classList.remove('mail-contact-count-warn');
    byId('mail-contact-count').textContent = '請先新增供應商或於常用清單建立名冊';
  }
}

function loadVendorContact(vendor, { renderList = true } = {}) {
  mailState.selectedVendor = vendor;
  byId('mail-contact-vendor-title').textContent = vendor;
  const raw = mailState.contacts[vendor] || '';
  byId('mail-contact-emails').value = raw;
  updateVendorCountStatus(raw, { unsaved: false });
  if (renderList) renderMailContactList();
}

function applyLoadedMailData(data) {
  if (!data) return;
  mailState.templates = Array.isArray(data.templates) ? data.templates : [];
  mailState.presets = data.presets && typeof data.presets === 'object' ? data.presets : { '供應商': [] };
  if (!Array.isArray(mailState.presets['供應商'])) mailState.presets['供應商'] = [];
  mailState.contacts = data.contacts && typeof data.contacts === 'object' ? data.contacts : {};
  renderMailCompose({ keepCurrentRcpt: true });
  loadTemplateToEditor(mailState.editingTplId || mailState.templates[0]?.id || null);
  renderMailPresetList();
  renderMailPresetItems();
  renderMailContactList();
}

async function loadMailData() {
  if (!bridge()?.mail_get_data) return;
  try {
    const data = await bridge().mail_get_data();
    applyLoadedMailData(data);
  } catch (err) {
    console.warn('載入郵件設定失敗', err);
  }
}

async function handoffTaskToMail() {
  if (!lastFinishedRun) return;
  const { taskId, path, pcode } = lastFinishedRun;
  let pickedAttachments = [path];
  if (taskId === 'split') {
    if (!bridge()?.mail_browse_attachments) {
      toast('請在 Partvera Windows 視窗中選取拆分檔案。');
      return;
    }
    const chosen = await bridge().mail_browse_attachments(path);
    if (!chosen || !chosen.length) return;
    pickedAttachments = chosen;
  }

  let matchedTpl = null;
  if (taskId === 'critical') {
    matchedTpl = mailState.templates.find(t => /良率|關鍵/.test(t.name));
  } else {
    matchedTpl = mailState.templates.find(t => /test\s*plan/i.test(t.name) || /test\s*plan/i.test(t.subject));
  }
  if (matchedTpl) mailState.draft.templateId = matchedTpl.id;
  if (pcode) mailState.draft.vars['專案名稱'] = pcode;

  if (taskId === 'split') {
    const vendors = [...(mailState.presets['供應商'] || [])].sort((a, b) => b.length - a.length);
    for (const filePath of pickedAttachments) {
      const name = basename(filePath).toLowerCase();
      const hit = vendors.find(v => name.includes(v.toLowerCase()));
      if (hit) {
        mailState.draft.vars['供應商'] = hit;
        applyVendorEmailsToTo(hit);
        break;
      }
    }
  }
  addMailAttachments(pickedAttachments);
  saveMailDraftToStorage();
  renderMailCompose({ keepCurrentRcpt: true });
  activateTask('mail', { focus: true });
  switchMailSubtab('compose');
  toast('已帶入輸出檔案與專案資訊至郵件草稿。');
}

function initMailModule() {
  loadMailDraftFromStorage();
  for (const tab of document.querySelectorAll('.mail-subtab')) {
    tab.addEventListener('click', () => switchMailSubtab(tab.dataset.subtab));
  }
  byId('mail-template-select').addEventListener('change', event => {
    mailState.draft.templateId = event.target.value;
    renderMailCompose({ keepCurrentRcpt: false });
    saveMailDraftToStorage();
  });
  byId('mail-compose-to').addEventListener('input', event => {
    mailState.draft.to = event.target.value;
    saveMailDraftToStorage();
    updateMailPreview();
  });
  byId('mail-compose-cc').addEventListener('input', event => {
    mailState.draft.cc = event.target.value;
    saveMailDraftToStorage();
    updateMailPreview();
  });
  byId('mail-preserve-sig').addEventListener('change', event => {
    mailState.draft.preserveSig = event.target.checked;
    saveMailDraftToStorage();
  });
  byId('mail-clear-draft').addEventListener('click', () => {
    mailState.draft.vars = {};
    mailState.draft.to = '';
    mailState.draft.cc = '';
    mailState.draft.attachments = [];
    mailState.draft.lastVendorEmails = [];
    renderMailCompose({ keepCurrentRcpt: true });
    saveMailDraftToStorage();
    toast('已清空草稿內容。');
  });

  const browseAtt = async () => {
    if (!bridge()?.mail_browse_attachments) {
      toast('請在 Partvera Windows 視窗中選取附件。');
      return;
    }
    try {
      const files = await bridge().mail_browse_attachments();
      addMailAttachments(files);
    } catch {
      toast('選取附件失敗，請再試一次。', 'warning');
    }
  };
  byId('mail-attach-browse').addEventListener('click', browseAtt);
  const drop = byId('mail-attach-dropzone');
  drop.addEventListener('click', browseAtt);
  drop.addEventListener('dragover', event => {
    event.preventDefault();
    drop.classList.add('drag-over');
  });
  drop.addEventListener('dragleave', event => {
    if (!drop.contains(event.relatedTarget)) drop.classList.remove('drag-over');
  });
  drop.addEventListener('drop', async event => {
    event.preventDefault();
    event.stopPropagation();
    drop.classList.remove('drag-over');
    const files = Array.from(event.dataTransfer.files || []);
    if (!files.length) return;
    try {
      window.chrome?.webview?.postMessageWithAdditionalObjects?.('FilesDropped', event.dataTransfer.files);
    } catch {
      // 略過非 WebView2 環境
    }
    const resolved = [];
    for (const file of files) {
      const p = await bridge()?.resolve_dropped_file?.(file.name) || file.path;
      if (p) resolved.push(p);
    }
    if (resolved.length) addMailAttachments(resolved);
    else toast('無法解析拖放的附件路徑，請使用「加入附件」。', 'warning');
  });

  let mailCreating = false;
  byId('mail-btn-create').addEventListener('click', async () => {
    if (mailCreating) return;
    const tpl = currentMailTemplate();
    if (!tpl) {
      toast('請先建立或選擇信件範本。', 'warning');
      return;
    }
    if (!bridge()?.mail_create_draft) {
      toast('請在 Partvera Windows 視窗中建立 Outlook 草稿。');
      return;
    }
    const invalid = [...findInvalidEmails(mailState.draft.to), ...findInvalidEmails(mailState.draft.cc)];
    if (invalid.length) {
      toast(`提醒：偵測到疑似異常信箱（${invalid[0]}），仍將嘗試建立草稿。`, 'warning');
    }
    const btn = byId('mail-btn-create');
    const labelSpan = btn.querySelector('span:last-child') || btn;
    const origText = labelSpan.textContent;
    mailCreating = true;
    btn.disabled = true;
    labelSpan.textContent = '建立中…';
    try {
      const subject = substituteTemplate(tpl.subject, mailState.draft.vars);
      const body = substituteTemplate(tpl.body, mailState.draft.vars);
      const res = await bridge().mail_create_draft(
        subject, body, mailState.draft.to, mailState.draft.cc,
        mailState.draft.attachments, mailState.draft.preserveSig
      );
      if (res?.success) {
        prepareAudio();
        playSuccessChime();
        toast(res.message || '已建立 Outlook 草稿。');
      } else {
        toast(res?.message || '建立 Outlook 草稿失敗。', 'warning');
      }
    } catch (err) {
      toast(`建立 Outlook 草稿失敗：${err?.message || err}`, 'warning');
    } finally {
      mailCreating = false;
      btn.disabled = false;
      labelSpan.textContent = origText;
    }
  });

  byId('mail-copy-subject').addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(byId('mail-preview-subject').textContent);
      toast('已複製主旨。');
    } catch {
      toast('無法複製主旨。', 'warning');
    }
  });
  byId('mail-copy-body').addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(byId('mail-preview-body').textContent);
      toast('已複製內文。');
    } catch {
      toast('無法複製內文。', 'warning');
    }
  });

  // 範本管理與拖移排序
  enableDragReorder(byId('mail-tpl-list'), async orderedIds => {
    const byIdMap = new Map(mailState.templates.map(t => [t.id, t]));
    if (bridge()?.mail_reorder_templates) {
      let res;
      try {
        res = await bridge().mail_reorder_templates(orderedIds);
      } catch {
        renderMailTemplateList();
        toast('儲存範本排序失敗。', 'warning');
        return;
      }
      if (res?.success === false) {
        renderMailTemplateList();
        toast('儲存範本排序失敗。', 'warning');
        return;
      }
    }
    mailState.templates = orderedIds.map(id => byIdMap.get(id)).filter(Boolean);
    renderMailCompose({ keepCurrentRcpt: true });
    toast('已更新範本順序。');
  });
  byId('mail-tpl-new').addEventListener('click', () => loadTemplateToEditor(null));
  byId('mail-tpl-save').addEventListener('click', async () => {
    const name = byId('mail-tpl-name').value.trim();
    if (!name) {
      toast('請輸入範本名稱。', 'warning');
      byId('mail-tpl-name').focus();
      return;
    }
    const payload = [
      mailState.editingTplId, name, byId('mail-tpl-subject').value,
      byId('mail-tpl-body').value, byId('mail-tpl-to').value, byId('mail-tpl-cc').value
    ];
    if (bridge()?.mail_save_template) {
      const res = await bridge().mail_save_template(...payload);
      if (res?.success) {
        mailState.editingTplId = res.id;
        await loadMailData();
        toast('已儲存範本。');
      } else {
        toast('儲存範本失敗，請確認本機寫入權限。', 'warning');
      }
    }
  });
  byId('mail-tpl-dup').addEventListener('click', async () => {
    if (!mailState.editingTplId || !bridge()?.mail_duplicate_template) return;
    const res = await bridge().mail_duplicate_template(mailState.editingTplId);
    if (res?.success) {
      mailState.editingTplId = res.id;
      await loadMailData();
      toast('已複製範本。');
    } else {
      toast('複製範本失敗。', 'warning');
    }
  });
  byId('mail-tpl-del').addEventListener('click', async () => {
    if (!mailState.editingTplId || !bridge()?.mail_delete_template) return;
    const tpl = mailState.templates.find(item => item.id === mailState.editingTplId);
    const ok = await confirmAction({
      title: '刪除此信件範本？',
      message: '刪除後將從本機設定移除此範本內容。',
      name: tpl?.name || '未命名範本',
      detail: tpl?.subject || '',
      confirmText: '刪除範本',
    });
    if (!ok) return;
    const res = await bridge().mail_delete_template(mailState.editingTplId);
    if (res?.success) {
      mailState.editingTplId = null;
      await loadMailData();
      toast('已刪除範本。');
    } else {
      toast('刪除範本失敗。', 'warning');
    }
  });

  // 常用清單與拖移排序
  enableDragReorder(byId('mail-preset-items'), async orderedItems => {
    const ok = await savePresetOptions(mailState.selectedPreset, orderedItems);
    if (ok !== false) toast('已更新清單順序。');
  });
  byId('mail-preset-new').addEventListener('click', async () => {
    const input = byId('mail-preset-var-input');
    const clean = input.value.trim();
    if (!clean) {
      input.focus();
      return;
    }
    if (!(clean in mailState.presets)) await savePresetOptions(clean, []);
    input.value = '';
    mailState.selectedPreset = clean;
    renderMailPresetList();
    renderMailPresetItems();
  });
  byId('mail-preset-del').addEventListener('click', async () => {
    const key = mailState.selectedPreset;
    if (key === '供應商') return;
    const ok = await confirmAction({
      title: `刪除「${key}」常用清單？`,
      message: '將一併移除此變數底下所有預設選項。',
      confirmText: '刪除變數',
    });
    if (!ok) return;
    if (bridge()?.mail_delete_preset) {
      const res = await bridge().mail_delete_preset(key);
      if (res?.success === false) {
        toast('刪除常用清單失敗。', 'warning');
        return;
      }
    }
    delete mailState.presets[key];
    mailState.selectedPreset = '供應商';
    renderMailPresetList();
    renderMailPresetItems();
    renderMailComposeVars();
    toast(`已刪除「${key}」清單。`);
  });
  byId('mail-preset-add-btn').addEventListener('click', async () => {
    const input = byId('mail-preset-add-input');
    const lines = input.value.split(/[\r\n]+/).map(s => s.trim()).filter(Boolean);
    if (!lines.length) return;
    const key = mailState.selectedPreset;
    const ok = await savePresetOptions(key, [...(mailState.presets[key] || []), ...lines]);
    if (ok !== false) input.value = '';
  });

  // 供應商通訊錄與拖移排序（與常用清單「供應商」共用順序）
  enableDragReorder(byId('mail-contact-list'), async orderedVendors => {
    if (bridge()?.mail_reorder_vendors) {
      let res;
      try {
        res = await bridge().mail_reorder_vendors(orderedVendors);
      } catch {
        renderMailContactList();
        toast('儲存供應商排序失敗。', 'warning');
        return;
      }
      if (res?.success === false) {
        renderMailContactList();
        toast('儲存供應商排序失敗。', 'warning');
        return;
      }
    }
    mailState.presets['供應商'] = orderedVendors;
    renderMailPresetList();
    if (mailState.selectedPreset === '供應商') renderMailPresetItems();
    renderMailComposeVars();
    toast('已更新供應商排序。');
  });
  byId('mail-contact-search').addEventListener('input', event => {
    mailState.contactQuery = event.target.value;
    renderMailContactList();
  });
  byId('mail-contact-add-btn').addEventListener('click', async () => {
    const input = byId('mail-contact-add-input');
    const name = input.value.trim();
    if (!name) return;
    const ok = await savePresetOptions('供應商', [...(mailState.presets['供應商'] || []), name]);
    if (ok !== false) {
      input.value = '';
      loadVendorContact(name);
    }
  });
  byId('mail-contact-emails').addEventListener('input', event => {
    updateVendorCountStatus(event.target.value, { unsaved: true });
  });
  byId('mail-contact-save').addEventListener('click', async () => {
    const vendor = mailState.selectedVendor;
    if (!vendor) return;
    const raw = byId('mail-contact-emails').value;
    const normalized = splitRecipients(raw).join('; ');
    const invalid = findInvalidEmails(normalized);
    if (bridge()?.mail_set_vendor_contact) {
      const res = await bridge().mail_set_vendor_contact(vendor, normalized);
      if (res?.success === false) {
        toast('儲存收件信箱失敗，請確認本機寫入權限。', 'warning');
        return;
      }
    }
    mailState.contacts[vendor] = normalized;
    loadVendorContact(vendor);
    if (invalid.length) {
      toast(`已儲存「${vendor}」信箱，但「${invalid[0]}」格式疑有錯誤。`, 'warning');
    } else {
      toast(`已儲存「${vendor}」收件信箱。`);
    }
  });
  byId('mail-contact-clear').addEventListener('click', async () => {
    const vendor = mailState.selectedVendor;
    if (!vendor) return;
    if (bridge()?.mail_delete_vendor_contact) {
      const res = await bridge().mail_delete_vendor_contact(vendor);
      if (res?.success === false) {
        toast('清除收件信箱失敗。', 'warning');
        return;
      }
    }
    delete mailState.contacts[vendor];
    loadVendorContact(vendor);
    toast(`已清除「${vendor}」信箱設定。`);
  });

  // 匯入 / 匯出 JSON 設定
  byId('mail-btn-export').addEventListener('click', async () => {
    if (!bridge()?.mail_export_json) {
      toast('請在 Partvera Windows 視窗中匯出設定。');
      return;
    }
    try {
      const res = await bridge().mail_export_json();
      if (res?.cancelled) return;
      if (res?.success) toast('已匯出郵件設定檔。');
      else toast(res?.message || '匯出失敗。', 'warning');
    } catch {
      toast('匯出郵件設定失敗。', 'warning');
    }
  });
  byId('mail-btn-import').addEventListener('click', async () => {
    if (!bridge()?.mail_import_json) {
      toast('請在 Partvera Windows 視窗中匯入設定。');
      return;
    }
    try {
      const res = await bridge().mail_import_json();
      if (res?.cancelled) return;
      if (res?.success && res.data) {
        applyLoadedMailData(res.data);
        toast(res.message || '已匯入郵件設定。');
      } else {
        toast(res?.message || '匯入失敗。', 'warning');
      }
    } catch {
      toast('匯入郵件設定失敗。', 'warning');
    }
  });

  byId('btn-mail-handoff').addEventListener('click', handoffTaskToMail);
}

function initializeWorkspace() {
  renderWorkspace();
  initMailModule();
  setTheme(preference('theme') === 'dark' ? 'dark' : 'light');
  setSound(preference('sound') !== 'off');
  activateTask(preference('task') || 'bom', { remember: false });
  byId('btn-open-manual')?.addEventListener('click', async () => {
    if (!bridge()?.open_user_manual) {
      toast('請在 Partvera Windows 視窗中開啟使用說明書，或直接開啟 Partvera_使用說明書.html。');
      return;
    }
    try {
      const res = await bridge().open_user_manual();
      if (!res?.success) {
        toast(res?.message || '找不到使用說明書檔案（Partvera_使用說明書.html）。', 'warning');
      }
    } catch {
      toast('開啟使用說明書失敗，請直接開啟 Partvera_使用說明書.html。', 'warning');
    }
  });
  byId('btn-open-folder').addEventListener('click', () => openOutputFolder());
  byId('btn-open-result').addEventListener('click', () => openOutputFolder(outputPath));
  byId('btn-theme-toggle').addEventListener('click', () => {
    const theme = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
    setTheme(theme);
    preference('theme', theme);
  });
  byId('btn-sound-toggle').addEventListener('click', () => {
    setSound(!soundEnabled);
    preference('sound', soundEnabled ? 'on' : 'off');
    if (soundEnabled) {
      prepareAudio();
      playSuccessChime();
    }
  });
  byId('btn-status-drawer').addEventListener('click', () => toggleDrawer(byId('console-drawer').hidden));
  byId('btn-console-close').addEventListener('click', () => {
    toggleDrawer(false);
    byId('btn-status-drawer').focus();
  });
  byId('btn-interrupt').addEventListener('click', interruptTask);
  byId('filter-all').addEventListener('click', () => setConsoleFilter(false));
  byId('filter-warn-err').addEventListener('click', () => setConsoleFilter(true));
  byId('btn-next-err').addEventListener('click', jumpToNextWarnOrError);
  byId('btn-clear-logs').addEventListener('click', clearLogs);
  byId('btn-copy-logs').addEventListener('click', copyLogs);
  byId('new-msg-bubble').addEventListener('click', scrollToBottom);
  byId('console-scroll').addEventListener('scroll', event => {
    const scroll = event.currentTarget;
    consoleAtBottom = scroll.scrollHeight - scroll.scrollTop - scroll.clientHeight <= 20;
    if (consoleAtBottom) byId('new-msg-bubble').hidden = true;
  });
  document.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !byId('console-drawer').hidden && !byId('confirm-dialog')?.open) {
      toggleDrawer(false);
      byId('btn-status-drawer').focus();
    }
  });
  document.addEventListener('dragover', event => event.preventDefault());
  document.addEventListener('drop', event => event.preventDefault());
  initializeBridge();
}

window.addEventListener('pywebviewready', initializeBridge, { once: true });
initializeWorkspace();
