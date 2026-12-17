# Partvera 設計系統與 UI/UX 健檢規範 (`DESIGN_SYSTEM.md`)

> 本文件結合 `Partvera v4.0.0` 已定案之霧透（Glassmorphism）視覺語彙與 `ui-ux-pro-max` 設計規範健檢結果整理而成，作為後續新增功能頁與元件樣式的單一設計基準（Single Source of Truth）。

---

## 1. 視覺定調與色彩 Token

Partvera 採用**雙主題霧透玻璃桌面工作台（Frosted Glass Desktop Workbench）**風格：以三層徑向光暈（Halo）作為畫布底景，搭配 `backdrop-filter: blur(20px) saturate(128%)` 與雙層玻璃高光邊框（`--glass-edge` 外框 + `--glass-shine` 內高光）。

### 核心 Token 摘要（定義於 `web/style.css`）

| 語意分類 | Token | 淺色模式 (`light`) | 深色模式 (`dark`) | 用途說明 |
|---|---|---|---|---|
| **畫布與光暈** | `--canvas` | `#edf2fb` | `#101623` | 主視窗底色（深灰藍取代純黑以降低壓迫感） |
| | `--halo-blue` / `aqua` / `violet` | `#b5c9f2` / `#b6e4eb` / `#ddd2f2` | `#203760` / `#164453` / `#36294b` | 背景三層徑向光暈 |
| **霧透層級** | `--chrome` | `#fbfdff84` | `#121a2c9e` | 頂列、側欄、狀態列與次頁籤容器（含 `--glass`） |
| | `--surface` / `--surface-solid` | `#ffffffc9` / `#f8fbff` | `#212d41c4` / `#202b3f` | 工作卡片與彈窗／下拉背景 |
| | `--subtle` | `#f1f5fcaf` | `#101a2d9e` | 輸入框、拖放區與次級區塊底色 |
| | `--glass-edge` / `--glass-shine` | `#ffffffde` / `#ffffffb8` | `#c1d6ff32` / `#b7d1ff15` | 玻璃反光邊界與 1px 頂部高光 |
| **文字階層** | `--ink` / `--muted` / `--quiet` | `#142440` / `#435570` / `#526681` | `#f0f5ff` / `#becbe0` / `#a8b9d2` | 主標題／說明文字／輔助標籤（維持 ≥ 4.5:1 對比） |
| **品牌強調** | `--accent` / `--accent-ink` | `#2757bd` / `#1e4aab` | `#89b4ff` / `#bad4ff` | 主互動色、焦點外框與選取指示 |
| | `--primary` | `152deg #3465cc → #204ba9` | `152deg #bbd8ff → #8bb7fb` | 主要執行按鈕漸層 |
| **語意狀態** | `--success` / `--warning` / `--danger` | `#13744d` / `#85520f` / `#aa3039` | `#8de2b4` / `#f7c77d` / `#ffadb4` | 狀態圓點、Toast 警示與日誌分級 |

### 字型與圖示
- **UI 字型**：`"Segoe UI Variable Text", "Segoe UI", "Microsoft JhengHei UI", "Microsoft JhengHei", sans-serif`（離線系統原生字型，基準 `14px`）。
- **等寬日誌字型**：`"Cascadia Mono", Consolas, "Microsoft JhengHei UI", monospace`（`12px` / `line-height: 1.65`）。
- **圖示系統**：`Segoe Fluent Icons` / `Segoe MDL2 Assets`（透過 `.glyph[data-icon]` 載入，並標記 `aria-hidden="true"`）。

---

## 2. 排版格線與元件規範

- **App 骨架**：`#app` 使用 3 列 Grid（`72px` Header + `minmax(0, 1fr)` Workspace + `56px` Status Bar），`--gutter: clamp(14px, 2vw, 27px)`、`--nav-width: 226px`、`--radius: 18px`。
- **Hero 表頭（`.task-header`）**：三欄 Grid（51×51 `.task-mark` 圖示框 + 標題描述 + 右側動作鈕），右上角以 `--hero-rim` 與 `--orbit-shadow` 疊加同心軌道弧線裝飾。
- **工作卡片（`.work-card` / `.mail-card`）**：圓角 `var(--radius)`，保留 `--glass-edge` 邊框與 `--shadow` 內高光；預計輸出區（`.output-card`）使用 `--output` 淡藍漸層與 `--accent-line` 區分。
- **按鈕家族（`.button`）**：
  - `button-primary`（`44px` 高）：保留漸層質感與陰影回饋，Hover 透過微提亮與陰影加深而非跳色為純平底；Active 帶 `1px` 下沉回饋。
  - `button-secondary`（`35px` 高）：玻璃表面 + `--glass-shine` 內高光。
  - `button-quiet` / `button-icon`：透明背景、Hover 顯示 `--accent-tint`。
  - `button-danger` / `button-danger-outline`：用於破壞性操作（清理原檔、刪除範本／清單／通訊錄）。
- **郵件草稿模組（`.mail-*`）**：
  - `.mail-subtabs`：分段頁籤列（套用 `--chrome` 與 `backdrop-filter: var(--glass)`）。
  - `.mail-input` / `.mail-textarea` / `.mail-var-combo select`：圓角 `9px`（select 為 `8px`），具備 `--glass-shine` 內高光與統一 Hover/Focus 過渡。
  - `.mail-drag-list` / `.drag-item`：支援拖曳手把（`grab` / `grabbing` 游標）與上下邊界 `2px` 插入提示線。
- **執行日誌抽屜與確認彈窗**：`.console-drawer` 浮動於工作區右下，`<dialog id="confirm-dialog">` 使用模糊背景遮罩與安全確認按鈕組。

---

## 3. `ui-ux-pro-max` 設計健檢結論與微調項目

依據 `ui-ux-pro-max` 檢索之 UX 與 Glassmorphism 準則（`Focus Appearance`、`Color Contrast`、`Form Labels`、`Hover States`、`Submit Button Not Pre-Disabled`、`glassmorphism` checklist），對 `web/index.html` 與 `web/style.css` 進行健檢結果如下：

### 已符合項目
- **霧透與對比度**：淺色 `#142440`／深色 `#f0f5ff` 主文字與次級文字（`--muted` / `--quiet`）在對應卡片底色下皆具備充足對比，且暗色採用深灰藍 `#101623` 避免純黑壓迫。
- **無障礙基礎與動態偏好**：所有工具列純圖示按鈕皆具 `title` 與 `aria-label`、動態欄位皆配對 `<label for>`、`prefes-reduced-motion: reduce` 已關閉動畫，且送出按鈕保持可點擊並在點擊時即時驗證、執行期間才鎖定狀態。

### 本輪針對性精修（已落實於 `web/style.css`）
1. **補齊表單焦點與字型繼承**：將 `:focus-visible`、`font: inherit` 與 `scrollbar-color` 統一擴展至 `textarea` 與 `select`，確保郵件草稿下拉選單與多行編輯區具備 `2px solid var(--focus)` 鍵盤焦點外框（WCAG Focus Appearance）。
2. **微互動過渡與主按鈕漸層層次**：補齊 `.button`、`.nav-item` 與 `.mail-subtab` 的背景／邊框／色彩過渡，加入 `.button:not(:disabled):active` 按壓感，並將 `.button-primary:hover` 改為保留漸層微亮與陰影提升。
3. **郵件模組與原分頁質感對齊**：為 `.mail-subtabs` 補上 `backdrop-filter: var(--glass)`，為 `.settings-grid input`、`.mail-input`、`.mail-textarea`、`.mail-var-combo select` 與 `.mail-preview-box` 補上統一的內高光與 Hover／Focus 回饋，同時強化 `.drag-handle` 與 `.drag-item.dragging` 拖曳游標與指示線質感。

---

## 4. 後續擴充守則（Guardrails）

1. **禁止引入外部字型 CDN 或前端建置鏈**：Partvera 為離線打包桌面應用（`pywebview`），須維持零外部 CDN、零打包依賴的原生 HTML/CSS/JS 架構。
2. **禁止硬編碼顏色**：所有新增元件須直接使用 `style.css` `:root` 與 `:root[data-theme="dark"]` 的語意變數，不得寫死色碼。
3. **維持玻璃層級一致性**：浮動／導覽區域使用 `--chrome` + `var(--glass)`；內容卡片使用 `--surface` + `--glass-edge`；表單與次級區塊使用 `--subtle`。
4. **RWD 與動態降級**：新分頁須同步檢視 `@media (max-width: 1050px / 920px / 640px)` 與 `prefers-reduced-motion: reduce` 下的表現。
