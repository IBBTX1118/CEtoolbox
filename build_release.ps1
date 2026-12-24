param(
    [string]$Python = (Join-Path (Split-Path $PSScriptRoot -Parent) 'Partvera\clean_env\Scripts\python.exe')
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$project = $PSScriptRoot
$dbFile = Join-Path $project 'Checklist\CE Design Review Checklist -Material Application_T.xlsx'
if (-not (Test-Path -LiteralPath $dbFile -PathType Leaf)) {
    throw "Official SSOT database not found: $dbFile"
}
$jsonCache = Join-Path $project 'data\checklist.json'
if (-not (Test-Path -LiteralPath $jsonCache -PathType Leaf)) {
    throw "Fallback checklist.json not found: $jsonCache"
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$work = Join-Path $project "build\$stamp"
$release = Join-Path $project "dist\releases\$stamp"
if (Test-Path -LiteralPath $release) { throw "Release path already exists: $release" }
New-Item -ItemType Directory -Path $work, $release -Force | Out-Null

$pyInstallerArgs = @(
    '--onedir', '--windowed', '--noupx', '--name', 'CE_Checklist_Workbench',
    '--icon', (Join-Path $project 'web\app_icon.ico'),
    '--version-file', (Join-Path $project 'file_version_info.txt'),
    '--distpath', $release, '--workpath', $work, '--specpath', $work,
    '--paths', $project,
    '--hidden-import', 'core.checklist_repo',
    '--hidden-import', 'core.bom_parser',
    '--hidden-import', 'core.risk_matcher',
    '--hidden-import', 'core.report_exporter',
    '--hidden-import', 'bottle',
    '--hidden-import', 'openpyxl',
    '--hidden-import', 'lxml.etree',
    '--hidden-import', 'PIL.Image',
    '--hidden-import', 'webview',
    '--add-data', ((Join-Path $project 'web\index.html') + ';web'),
    '--add-data', ((Join-Path $project 'web\app.js') + ';web'),
    '--add-data', ((Join-Path $project 'web\style.css') + ';web'),
    '--add-data', ((Join-Path $project 'web\app_icon.ico') + ';web'),
    '--add-data', ((Join-Path $project 'assets\img_1_2_pogo_deflection.png') + ';assets'),
    '--add-data', ((Join-Path $project 'assets\img_1_11_ni_release.png') + ';assets'),
    '--add-data', ((Join-Path $project 'data\checklist.json') + ';data')
)

$previousCache = $env:PYINSTALLER_CONFIG_DIR
try {
    $env:PYINSTALLER_CONFIG_DIR = Join-Path $project 'build\pyinstaller-cache'
    & $Python -m PyInstaller @pyInstallerArgs (Join-Path $project 'app.py')
    if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed with exit code $LASTEXITCODE." }
}
finally {
    $env:PYINSTALLER_CONFIG_DIR = $previousCache
}

$app = Join-Path $release 'CE_Checklist_Workbench'
if (-not (Test-Path -LiteralPath (Join-Path $app 'CE_Checklist_Workbench.exe') -PathType Leaf)) {
    throw "Packaged CE_Checklist_Workbench.exe was not found in $app."
}

$appChecklist = Join-Path $app 'Checklist'
New-Item -ItemType Directory -Path $appChecklist | Out-Null
Copy-Item -LiteralPath $dbFile -Destination $appChecklist

$manuals = Get-ChildItem -LiteralPath $project -File -Filter '*.html'
foreach ($mn in $manuals) {
    Copy-Item -LiteralPath $mn.FullName -Destination $app
}

$readmes = Get-ChildItem -LiteralPath $project -File -Filter 'README_*.txt'
foreach ($rm in $readmes) {
    Copy-Item -LiteralPath $rm.FullName -Destination $app
}

$archive = Join-Path $release "CE_Checklist_Workbench-$stamp.zip"
Compress-Archive -LiteralPath $app -DestinationPath $archive -Force
Write-Output $archive
