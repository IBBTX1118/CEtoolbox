# Riskora · Design Review Workbench

Riskora 與 Partvera 共用桌面設計原則，兩者可獨立執行。參考規範見 [Partvera](../Partvera/DESIGN_SYSTEM.md)。

## 視覺規範

- 沿用 Segoe UI、微軟正黑體、14px 基準字級、18px 卡片圓角、20px 霧透背景和三層光暈。所有資源可離線載入。
- 品牌採青綠色。淺色模式的強調色為 #007369，深色為 #66e1cd。High、Medium、Info 保留紅、琥珀、藍色與等級文字。樣式定義於 web/style.css。
- web/riskora.svg 是盾牌勾選標誌原稿，用於標題列與瀏覽器。更新時同步產生 web/app_icon.ico，供 Windows 打包使用，含 16、20、24、32、40、48、64、128、256 像素。

## 互動與驗收

- 資料庫頁依物料分類、審查項目、風險詳情排列。寬度 1120px 以下改用橫向分類列。搜尋結果為零時應清空舊詳情。按 / 聚焦搜尋框，離開輸入框後按上下鍵切換項目。
- BOM 與 Test Plan 至少選一份。更換檔案時可返回上次核對結果，成功重新核對後才替換舊結果。驗收時檢查條目、料件、Highlight 與匯出內容。
- 打包後確認 Riskora.exe 的圖示、視窗標題、兩種主題、Excel 重載與離線備援。原始碼目錄與本機暫存目錄沿用 CE_Checklist_Workbench，正式資料庫 Excel 檔名保持不變。
