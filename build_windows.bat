@echo off
chcp 65001 >nul
title بناء ملف EXE لويندوز 11 - منسق وورد الذكي
cd /d "%~dp0"

echo [1/3] تجهيز البيئة الافتراضية وتثبيت المكتبات...
if not exist ".venv\Scripts\python.exe" (
    where py >nul 2>&1
    if %errorlevel%==0 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
)

.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install -r requirements.txt pyinstaller

echo [2/3] جاري تحويل الأداة إلى ملف EXE مستقل لويندوز 11...
.venv\Scripts\pyinstaller.exe ^
    --noconfirm ^
    --clean ^
    --windowed ^
    --onefile ^
    --name "SmartWordFormatter" ^
    --collect-all customtkinter ^
    --collect-all tkinterdnd2 ^
    --hidden-import win32com.client ^
    --hidden-import pythoncom ^
    --hidden-import docx ^
    --hidden-import lxml._elementpath ^
    app.py

echo [3/3] تم الانتهاء!
if exist "dist\SmartWordFormatter.exe" (
    echo الملف جاهز في: %~dp0dist\SmartWordFormatter.exe
) else (
    echo حدث خطأ أثناء البناء، راجع الرسائل أعلاه.
)
pause
