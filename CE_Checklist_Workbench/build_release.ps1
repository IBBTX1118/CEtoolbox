param(
    [string]$Python = (Join-Path $PSScriptRoot '.venv/Scripts/python.exe')
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$project = $PSScriptRoot
$product = 'Riskora'
$version = (Get-Content -LiteralPath (Join-Path $project 'VERSION') -Raw).Trim()
if ($version -notmatch '^(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)$') { throw 'VERSION must be major.minor.patch.' }
foreach ($part in $version.Split('.')) {
    if ([int]$part -gt 65535) { throw 'Windows version components must be <= 65535.' }
}
if (-not (Get-Command $Python -ErrorAction SilentlyContinue)) { throw 'Run setup_env.ps1 or specify -Python.' }
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$buildId = "$product-v$version-$stamp"
$work = Join-Path $project "build/$buildId"
$release = Join-Path $project "dist/releases/$buildId"

$dbFile = Join-Path $project 'Checklist\CE Design Review Checklist -Material Application_T.xlsx'
if (-not (Test-Path -LiteralPath $dbFile -PathType Leaf)) {
    throw "Official SSOT database not found: $dbFile"
}
$jsonCache = Join-Path $project 'data\checklist.json'
if (-not (Test-Path -LiteralPath $jsonCache -PathType Leaf)) {
    throw "Fallback checklist.json not found: $jsonCache"
}

if (Test-Path -LiteralPath $release) { throw "Release path already exists: $release" }
New-Item -ItemType Directory -Path $work, $release -Force | Out-Null

$versionFile = Join-Path $work 'file_version_info.txt'
$template = Get-Content -LiteralPath (Join-Path $project 'file_version_info.template') -Raw -Encoding UTF8
$quad = "$version.0"
$metadata = $template.Replace('@VERSION_QUAD@', $quad).Replace('@VERSION_TUPLE@', $quad.Replace('.', ', '))
[IO.File]::WriteAllText($versionFile, $metadata, [Text.UTF8Encoding]::new($false))
$pyInstallerArgs = @(
    '--add-data', ((Join-Path $project 'web/foundation.css') + ';web'),
    '--add-data', ((Join-Path $project 'VERSION') + ';.'),
    '--onedir', '--windowed', '--noupx', '--name', $product,
    '--icon', (Join-Path $project 'web\app_icon.ico'),
    '--version-file', $versionFile,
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
    '--add-data', ((Join-Path $project 'web\riskora.svg') + ';web'),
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

$app = Join-Path $release $product
if (-not (Test-Path -LiteralPath (Join-Path $app 'Riskora.exe') -PathType Leaf)) {
    throw "Packaged Riskora.exe was not found in $app."
}

$appChecklist = Join-Path $app 'Checklist'
New-Item -ItemType Directory -Path $appChecklist | Out-Null
Copy-Item -LiteralPath $dbFile -Destination $appChecklist

foreach ($file in @('VERSION', 'CHANGELOG.md', 'CE_Checklist_Workbench_使用說明書.html', 'README_使用說明.txt')) {
    Copy-Item -LiteralPath (Join-Path $project $file) -Destination $app
}
$archive = Join-Path $release "$buildId.zip"
Compress-Archive -LiteralPath $app -DestinationPath $archive
Write-Output $archive
