@echo off
chcp 65001 >nul
title نظام ميزان الشاحنات
cd /d "%~dp0"

echo ════════════════════════════════════════════════
echo   نظام ميزان الشاحنات - إبن يحيى للموازين
echo   برنامج لابتوب مستقل (بدون متصفح)
echo ════════════════════════════════════════════════
echo   الدخول: admin / 1234
echo   قاعدة البيانات: eScalesDB.mdb
echo ════════════════════════════════════════════════
echo.

REM فحص بايثون
where python >nul 2>&1
if errorlevel 1 (
    echo [خطأ] Python غير مثبت أو ليس في PATH
    echo حمل Python من: https://www.python.org/downloads/
    echo مهم: فعّل "Add Python to PATH" أثناء التثبيت
    echo.
    pause
    exit /b 1
)

REM فحص المكتبات
python -c "import webview" 2>nul
if errorlevel 1 (
    echo [تنبيه] مكتبة pywebview غير مثبتة
    echo جاري التثبيت تلقائياً...
    pip install pywebview pyodbc openpyxl reportlab arabic-reshaper python-bidi python-docx
    echo.
)

REM تشغيل البرنامج
python main.py

REM لو فيه خطأ، الكونسول يبقى مفتوح
if errorlevel 1 (
    echo.
    echo ════════════════════════════════════════════════
    echo   [حدث خطأ] - انظر الرسالة فوق
    echo ════════════════════════════════════════════════
    echo.
    echo أسباب شائعة:
    echo   1. Microsoft Edge WebView2 غير مثبت
    echo      تحميل: https://developer.microsoft.com/microsoft-edge/webview2/
    echo   2. المكتبات ناقصة - شغل 1_تشغيل_اول_مرة.bat
    echo   3. تعارض مع كرت الشاشة - جرب: set WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=--disable-gpu
    echo.
    pause
)
