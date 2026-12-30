@echo off
chcp 65001 >nul
title منسق وورد الذكي - تشغيل على ويندوز 11
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [1/2] جاري إنشاء بيئة التشغيل لأول مرة...
    where py >nul 2>&1
    if %errorlevel%==0 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
    if %errorlevel% neq 0 (
        echo خطأ: تأكد من تثبيت Python 3.10+ مع تفعيل خيار Add Python to PATH.
        pause
        exit /b 1
    )
    echo [2/2] جاري تثبيت المكتبات المطلوبة...
    .venv\Scripts\python.exe -m pip install --upgrade pip
    .venv\Scripts\python.exe -m pip install -r requirements.txt
)

start "" .venv\Scripts\pythonw.exe app.py %*
