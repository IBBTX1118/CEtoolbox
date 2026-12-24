param(
    [string]$Python = (Join-Path $PSScriptRoot 'clean_env/Scripts/python.exe'),
    [string[]]$PackagePath
)

$ErrorActionPreference = 'Stop'
$project = $PSScriptRoot
$templates = Get-ChildItem -LiteralPath (Join-Path $project 'templates') -File -Filter '*.xlsx' |
    Where-Object { -not $_.Name.StartsWith('~$') -and -not ($_.Attributes -band [IO.FileAttributes]::ReparsePoint) }
if (-not $templates) { throw 'The templates folder must contain at least one .xlsx workbook.' }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$work = Join-Path $project "build/$stamp"
$release = Join-Path $project "dist/releases/$stamp"
if (Test-Path -LiteralPath $release) { throw "Release path already exists: $release" }
New-Item -ItemType Directory -Path $work, $release -Force | Out-Null
$pyInstallerArgs = @(
    '--onedir', '--windowed', '--noupx', '--name', 'Partvera',
    '--icon', (Join-Path $project 'web/partvera.ico'),
    '--version-file', (Join-Path $project 'file_version_info.txt'),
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

$app = Join-Path $release 'Partvera'
if (-not (Test-Path -LiteralPath (Join-Path $app 'Partvera.exe') -PathType Leaf)) {
    throw "Packaged Partvera.exe was not found in $app."
}
$appTemplates = Join-Path $app 'templates'
New-Item -ItemType Directory -Path $appTemplates | Out-Null
foreach ($template in $templates) {
    Copy-Item -LiteralPath $template.FullName -Destination $appTemplates
}
$manual = Join-Path $project 'Partvera_使用說明書.html'
if (Test-Path -LiteralPath $manual -PathType Leaf) {
    Copy-Item -LiteralPath $manual -Destination $app
}
$archive = Join-Path $release "Partvera-$stamp.zip"
Compress-Archive -LiteralPath $app -DestinationPath $archive
Write-Output $archive
