Param(
    [switch]$Windowed
)

$ErrorActionPreference = "Stop"

$mode = "--console"
if ($Windowed) {
    $mode = "--windowed"
}

# Verifica que PyInstaller sea invocable como módulo
py -m PyInstaller --version | Out-Null

# GeneraRevisione
py -m PyInstaller --noconfirm --clean --onefile $mode `
    --name Centralino_GeneraRevisione `
    src\generate_review_app.py

# ConfermaEReport
py -m PyInstaller --noconfirm --clean --onefile $mode `
    --name Centralino_ConfermaEReport `
    --hidden-import win32com.client `
    --hidden-import pythoncom `
    --hidden-import pywintypes `
    src\confirm_and_report_app.py

Write-Host "Build completata. Revisa la carpeta dist\." -ForegroundColor Green