# CE Toolbox

| 產品 | 目錄 | 程式入口 | 版本紀錄 |
|---|---|---|---|
| Partvera | Partvera | gui_app.py | [CHANGELOG](Partvera/CHANGELOG.md) |
| Riskora | CE_Checklist_Workbench | app.py | [CHANGELOG](CE_Checklist_Workbench/CHANGELOG.md) |

兩個目錄可分開複製、執行和打包。Riskora 保留原始碼目錄名稱，方便沿用匯入路徑及既有資料。Partvera 的 Excel 自動化和郵件草稿功能分別需要桌面版 Excel 與傳統 Outlook。

## Windows 開發與發行

準備 Python 3.12 x64、Python Launcher、WebView2 與 PowerShell。在選定的產品目錄執行以下指令。

~~~powershell
.\setup_env.ps1
.\build_release.ps1
~~~

首次安裝或相依套件改版時執行 setup。它會建立或沿用該目錄的 .venv、安裝 requirements.txt 並執行 pip check。沒有 py 啟動器時可用 setup 的 -Python 指定基礎直譯器。打包腳本的 -Python 則指定已備妥相依套件的直譯器。Partvera 也保留原有的 -PackagePath。

直接從原始碼啟動時，在各自目錄使用下列對應指令。

~~~powershell
# Partvera
.\.venv\Scripts\python.exe gui_app.py

# Riskora
.\.venv\Scripts\python.exe app.py
~~~

每次打包在 dist/releases/ 下產生「產品名-v版本-時間戳」資料夾與同名 ZIP。請完整解壓，保留 _internal、使用說明與該產品的 templates 或 Checklist 目錄。兩套程式可獨立交付。升級前備份自行修改的 Excel 公版及 Checklist。

## 維護規則

- 每套程式以自己的 VERSION 為版本來源，採用 major.minor.patch。發版時同步在 CHANGELOG.md 新增同名二級標題。介面、Windows 檔案資訊與 ZIP 名稱會自動帶入版號。Windows 第四段固定為 0。
- 各自保留 web/foundation.css，離線載入字型、間距、圓角、焦點與版本標籤規格。共通變更同步套用兩份。品牌色和產品專屬元件留在各自的 style.css。詳見 [Partvera](Partvera/DESIGN_SYSTEM.md) 與 [Riskora](CE_Checklist_Workbench/DESIGN_SYSTEM.md)。
- 在儲存庫根目錄執行 python tools/check_alignment.py 可檢查兩份基準、環境腳本、版本、發行資源與共用套件版本。此檢查只供維護使用，產品執行與打包皆無須 tools 目錄。
- Windows 發版驗收時，分別在乾淨目錄解壓 ZIP，核對 EXE 檔案版本、標題列、主題切換及公版載入。Partvera 測試 Excel 轉檔與 Outlook 草稿，Riskora 測試資料庫重載、BOM 核對與報告匯出。部分歷史回歸測試另外需要未納入 Git 的 workbooks 與 Checklist/archive。
