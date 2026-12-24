param([string]$Python)
$ErrorActionPreference = 'Stop'
$venv = Join-Path $PSScriptRoot '.venv'
$exe = Join-Path $venv 'Scripts/python.exe'
if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) {
    if ($Python) { & $Python -m venv $venv }
    else { & py -3.12 -m venv $venv }
    if ($LASTEXITCODE -ne 0) { throw 'Could not create the local Python environment.' }
}
& $exe -I -c "import sys,struct; sys.exit(0 if sys.version_info[:2] == (3,12) and struct.calcsize('P') == 8 and sys.prefix != sys.base_prefix else 1)"
if ($LASTEXITCODE -ne 0) { throw 'Use a Python 3.12 x64 virtual environment.' }
& $exe -I -m pip install -r (Join-Path $PSScriptRoot 'requirements.txt')
if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed.' }
& $exe -I -m pip check
if ($LASTEXITCODE -ne 0) { throw 'Dependency check failed.' }
