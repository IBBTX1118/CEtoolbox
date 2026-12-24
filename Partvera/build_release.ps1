param(
    [string]$Python = (Join-Path $PSScriptRoot '.venv/Scripts/python.exe'),
    [string[]]$PackagePath
)

$ErrorActionPreference = 'Stop'
$project = $PSScriptRoot
$product = 'Partvera'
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

$templates = Get-ChildItem -LiteralPath (Join-Path $project 'templates') -File -Filter '*.xlsx' |
    Where-Object { -not $_.Name.StartsWith('~$') -and -not ($_.Attributes -band [IO.FileAttributes]::ReparsePoint) }
if (-not $templates) { throw 'The templates folder must contain at least one .xlsx workbook.' }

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
    '--icon', (Join-Path $project 'web/partvera.ico'),
    '--version-file', $versionFile,
    '--distpath', $release, '--workpath', $work, '--specpath', $work
)
foreach ($asset in 'index.html', 'app.js', 'style.css', 'partvera.png', 'partvera.ico') {
    $pyInstallerArgs += @('--add-data', ((Join-Path $project "web/$asset") + ';web'))
}
$pythonArgs = @('-m', 'PyInstaller')
if ($PackagePath) {
    $PackagePath = @($PackagePath | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })
    foreach ($path in $PackagePath) {
        $pyInstallerArgs += @('--paths', $path)
    }
    $bootstrap = 'import os,site,sys; paths=sys.argv[1].split(os.pathsep); [site.addsitedir(path) for path in paths]; import PyInstaller.__main__; PyInstaller.__main__.run(sys.argv[2:])'
    $pythonArgs = @('-s', '-S', '-c', $bootstrap, ($PackagePath -join [IO.Path]::PathSeparator))
}
$previousUserBase = $env:PYTHONUSERBASE
$previousCache = $env:PYINSTALLER_CONFIG_DIR
try {
    $env:PYTHONUSERBASE = Join-Path $work 'python-user'
    $env:PYINSTALLER_CONFIG_DIR = Join-Path $project 'build/pyinstaller-cache'
    & $Python @pythonArgs @pyInstallerArgs (Join-Path $project 'gui_app.py')
    if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed with exit code $LASTEXITCODE." }
}
finally {
    $env:PYTHONUSERBASE = $previousUserBase
    $env:PYINSTALLER_CONFIG_DIR = $previousCache
}

$app = Join-Path $release $product
if (-not (Test-Path -LiteralPath (Join-Path $app 'Partvera.exe') -PathType Leaf)) {
    throw "Packaged Partvera.exe was not found in $app."
}
$appTemplates = Join-Path $app 'templates'
New-Item -ItemType Directory -Path $appTemplates | Out-Null
foreach ($template in $templates) {
    Copy-Item -LiteralPath $template.FullName -Destination $appTemplates
}
foreach ($file in @('VERSION', 'CHANGELOG.md', 'Partvera_使用說明書.html', 'README.txt')) {
    Copy-Item -LiteralPath (Join-Path $project $file) -Destination $app
}
$archive = Join-Path $release "$buildId.zip"
Compress-Archive -LiteralPath $app -DestinationPath $archive
Write-Output $archive
