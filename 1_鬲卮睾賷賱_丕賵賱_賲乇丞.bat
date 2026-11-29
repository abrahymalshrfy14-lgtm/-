@echo off
chcp 65001 >nul
title نظام ميزان الشاحنات - تشغيل أول مرة
cd /d "%~dp0"

echo ════════════════════════════════════════════════
echo   نظام ميزان الشاحنات - إبن يحيى للموازين
echo   تشغيل أول مرة - تثبيت المتطلبات
echo ════════════════════════════════════════════════
echo.

REM فحص وجود Python
where python >nul 2>&1
if errorlevel 1 (
    echo [خطأ] Python غير مثبت على هذا الجهاز
    echo.
    echo حمل Python من: https://www.python.org/downloads/
    echo مهم: فعّل خيار "Add Python to PATH" أثناء التثبيت
    echo.
    pause
    exit /b 1
)

echo [1/3] فحص Python...
python --version
echo.

echo [2/3] تثبيت المكتبات المطلوبة...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo [خطأ] فشل تثبيت بعض المكتبات
    echo حاول مرة أخرى أو ثبّتها يدوياً:
    echo   pip install pywebview pyodbc openpyxl reportlab arabic-reshaper python-bidi python-docx
    pause
    exit /b 1
)
echo.

echo [3/3] تشغيل البرنامج...
echo.
echo ════════════════════════════════════════════════
echo   الدخول: admin / 1234
echo   قاعدة البيانات: eScalesDB.mdb
echo ════════════════════════════════════════════════
echo.

python main.py

if errorlevel 1 (
    echo.
    echo [خطأ] حدث خطأ أثناء تشغيل البرنامج
    pause
)
