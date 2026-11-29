@echo off
chcp 65001 >nul
title نظام ميزان الشاحنات - وضع التصحيح
cd /d "%~dp0"

echo ════════════════════════════════════════════════
echo   وضع التصحيح (Debug Mode)
echo   هذا الوضع يظهر كل الأخطاء التفصيلية
echo ════════════════════════════════════════════════
echo.

REM فحص بايثون
python --version
echo.

REM فحص المكتبات المثبتة
echo [1] فحص المكتبات...
python -c "import webview; print('  pywebview:', webview.__version__)"
python -c "import pyodbc; print('  pyodbc:', pyodbc.version)"
python -c "import openpyxl; print('  openpyxl:', openpyxl.__version__)"
python -c "import reportlab; print('  reportlab:', reportlab.Version)"
python -c "import arabic_reshaper; print('  arabic-reshaper: OK')"
python -c "from bidi.algorithm import get_display; print('  python-bidi: OK')"
python -c "import docx; print('  python-docx: OK')"
echo.

REM فحص Edge WebView2
echo [2] فحص Edge WebView2...
reg query "HKLM\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A5E8C5}" /v pv 2>nul
if errorlevel 1 (
    reg query "HKLM\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A5E8C5}" /v pv 2>nul
    if errorlevel 1 (
        reg query "HKCU\Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A5E8C5}" /v pv 2>nul
        if errorlevel 1 (
            echo   [تحذير] WebView2 غير مكتشف - قد يكون سبب المشكلة
        )
    )
)
echo.

REM فحص ملفات المشروع
echo [3] فحص ملفات المشروع...
if exist "main.py" (echo   main.py: OK) else (echo   main.py: MISSING)
if exist "api.py" (echo   api.py: OK) else (echo   api.py: MISSING)
if exist "database.py" (echo   database.py: OK) else (echo   database.py: MISSING)
if exist "templates\index.html" (echo   templates\index.html: OK) else (echo   templates\index.html: MISSING)
if exist "assets\banner.jpg" (echo   assets\banner.jpg: OK) else (echo   assets\banner.jpg: MISSING)
if exist "assets\logo.jpg" (echo   assets\logo.jpg: OK) else (echo   assets\logo.jpg: MISSING)
echo.

echo [4] تشغيل البرنامج في وضع التصحيح...
echo.
echo ════════════════════════════════════════════════
echo   لو فيه خطأ، انسخ كل اللي يطلع هنا وابعته لي
echo ════════════════════════════════════════════════
echo.

python main.py

echo.
echo ════════════════════════════════════════════════
echo   انتهى التشغيل - انظر الرسائل فوق
echo   لو فيه خطأ، انسخ كل المحتوى وابعته لي
echo ════════════════════════════════════════════════
pause
