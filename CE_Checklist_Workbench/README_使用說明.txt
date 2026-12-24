CE Design Review 工作台（資料庫檢索與 BOM 風險核對）— 使用說明
================================================================

1. 啟動方式
   - 直接雙擊執行 `CE_Checklist_Workbench.exe`，無需安裝 Python。
   - 若環境無法開啟內建視窗（WebView2），會自動改用系統預設瀏覽器開啟。

2. 資料夾結構（請整包解壓縮使用，勿單獨移出 .exe）
   - `CE_Checklist_Workbench.exe`：主程式
   - `Checklist\CE Design Review Checklist -Material Application_T.xlsx`：正式版 SSOT 資料庫（Rev T，共 119 筆）
   - `exports\`：報告匯出預設輸出位置（首次匯出時自動建立）
   - `_internal\`：程式執行環境與離線備援資料（請勿修改）

3. 如何更新資料庫（Excel → 工作台）
   - 用 Excel 開啟 `Checklist\CE Design Review Checklist -Material Application_T.xlsx`。
   - 於 `Checklist_DB` 分頁表格最末列直接新增或編輯條目，存檔後關閉 Excel。
   - 回到工作台右上角點擊「重新載入資料庫」圖示（↻），即可即時載入最新內容。
   - 若 Excel 正被鎖定或暫時移除，系統會自動降級載入內建離線快取並於右上角顯示黃色提醒。

4. 核心功能
   - Page 1（資料庫檢索）：依分類、應用場景、材質、製程、責任 RD、風險等級、工業標準或參考型號全文檢索。
   - Page 2（BOM 核對與摘要）：匯入 ME BOM（選填 Rel. Test Plan），比對命中風險與測試覆蓋缺口；支援人工勾選 Highlight、排除誤報料件、調整風險等級與責任 RD，並匯出離線 HTML（含縮圖）、Excel、CSV 或直接複製 Email/Teams 摘要文字。

5. 注意事項
   - 上傳暫存檔置於本機 `%LOCALAPPDATA%\CE_Checklist_Workbench\tmp_uploads\`，關閉程式時會自動清理。
   - 本工具完全離線運作，不會對外傳送任何 BOM 或專案資料。
