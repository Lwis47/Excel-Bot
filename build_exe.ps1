$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$Python = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
$EntryPoint = Join-Path $ProjectRoot "main.py"

if (-not (Test-Path -LiteralPath $Python)) {
    throw "Project virtual environment not found. Create .venv and install requirements-build.txt first."
}

& $Python -m PyInstaller --noconfirm --clean --onefile --windowed --distpath $ProjectRoot --name "Cyfix turtlle" $EntryPoint
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller failed with exit code $LASTEXITCODE."
}

$BuiltExe = Join-Path $ProjectRoot "Cyfix turtlle.exe"
if (-not (Test-Path -LiteralPath $BuiltExe)) {
    throw "Expected executable was not created: $BuiltExe"
}
Write-Host "Created $BuiltExe"
