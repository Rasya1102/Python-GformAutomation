# PowerShell Launcher untuk Excel -> Google Form Auto Tester
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $ScriptDir

if (-not (Test-Path ".\.venv\Scripts\python.exe")) {
    Write-Host "[ERROR] Virtual environment .venv tidak ditemukan!" -ForegroundColor Red
    Write-Host "Jalankan: python -m venv .venv" -ForegroundColor Yellow
    Write-Host "Lalu: .\.venv\Scripts\pip install -r requirements.txt" -ForegroundColor Yellow
    exit 1
}

Write-Host "Mengaktifkan .venv dan menjalankan aplikasi..." -ForegroundColor Cyan
& ".\.venv\Scripts\python.exe" "main.py"
