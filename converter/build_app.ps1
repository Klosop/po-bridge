Set-StrictMode -Version Latest

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$BuildPython = Join-Path $Root ".venv-build\Scripts\python.exe"
if (-not (Test-Path -LiteralPath $BuildPython)) {
    $BuildPython = "python"
}
Push-Location $Root

try {
    $pyinstaller = & $BuildPython -c "import importlib.util as u; print('yes' if u.find_spec('PyInstaller') else 'no')"
    if ($pyinstaller.Trim() -ne "yes") {
        Write-Host "PyInstaller is not installed."
        Write-Host "Install it with: python -m venv .venv-build"
        Write-Host "Then: .\.venv-build\Scripts\python.exe -m pip install pyinstaller"
        exit 1
    }

    & $BuildPython -m PyInstaller `
        --noconfirm `
        --clean `
        --onefile `
        --windowed `
        --name Accurate5ConverterPrototype `
        --paths "$Root" `
        --add-data "scripts;scripts" `
        accurate5_converter\app.py

    Write-Host ""
    Write-Host "Built: dist\Accurate5ConverterPrototype.exe"
}
finally {
    Pop-Location
}
