@echo off
setlocal
set "viewOption="
if /i "%~1"=="--no-open" set "viewOption=-NoOpen"
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%~dp0app\workers\diagnose-autocad.ps1" %viewOption%
exit /b %errorlevel%
