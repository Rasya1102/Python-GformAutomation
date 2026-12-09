@echo off
title Excel to Google Form Auto Tester
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Virtual environment .venv tidak ditemukan!
    echo Silakan jalankan: python -m venv .venv
    echo Lalu: .\.venv\Scripts\pip install -r requirements.txt
    pause
    exit /b 1
)

echo Mengaktifkan virtual environment (.venv)...
call .\.venv\Scripts\activate.bat

echo Menjalankan aplikasi Excel to Google Form Auto Tester...
python main.py

pause
