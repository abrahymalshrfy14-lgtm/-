@echo off
chcp 65001 >nul
title إنشاء اختصار سطح المكتب
cd /d "%~dp0"

echo ════════════════════════════════════════════════
echo   إنشاء اختصار على سطح المكتب
echo ════════════════════════════════════════════════
echo.

set "DESKTOP=%USERPROFILE%\Desktop"
set "TARGET=%~dp02_تشغيل_سريع.bat"
set "SHORTCUT=%DESKTOP%\نظام ميزان الشاحنات.lnk"

powershell -NoProfile -Command ^
  "$ws = New-Object -ComObject WScript.Shell; " ^
  "$sc = $ws.CreateShortcut('%SHORTCUT%'); " ^
  "$sc.TargetPath = '%TARGET%'; " ^
  "$sc.WorkingDirectory = '%~dp0'; " ^
  "$sc.IconLocation = 'shell32.dll,13'; " ^
  "$sc.Description = 'نظام ميزان الشاحنات - إبن يحيى للموازين'; " ^
  "$sc.Save(); " ^
  "Write-Host '[OK] تم إنشاء الاختصار على سطح المكتب'"

if exist "%SHORTCUT%" (
    echo.
    echo ════════════════════════════════════════════════
    echo   تم! تجد الأيقونة على سطح المكتب:
    echo   "نظام ميزان الشاحنات"
    echo ════════════════════════════════════════════════
) else (
    echo [خطأ] لم يتم إنشاء الاختصار
)

echo.
pause
