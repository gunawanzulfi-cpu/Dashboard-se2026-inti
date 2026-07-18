@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tools\build_mapping.ps1"
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" (
  echo Mapping belum siap. Periksa pesan validasi di atas.
) else (
  echo Mapping selesai dibuat.
)
pause
exit /b %RC%
