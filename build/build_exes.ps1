Param(
    [switch]$Windowed
)

$ErrorActionPreference = "Stop"

if (-not (Get-Command pyinstaller -ErrorAction SilentlyContinue)) {
    Write-Host "PyInstaller non está instalado en este environment. Instálalo con: pip install pyinstaller" -ForegroundColor Yellow
    exit 1
}

$mode = "--console"
if ($Windowed) {
    $mode = "--windowed"
}

pyinstaller --noconfirm --clean $mode --name Centralino_GeneraRevisione src\generate_review_app.py
pyinstaller --noconfirm --clean $mode --name Centralino_ConfermaEReport src\confirm_and_report_app.py

Write-Host "Build completata. Revisa la carpeta dist\." -ForegroundColor Green
