@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tools\buat_rilis_inti.ps1"
set "RC=%ERRORLEVEL%"
echo.
pause
exit /b %RC%
