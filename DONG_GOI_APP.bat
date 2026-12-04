@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\build-windows.ps1" %*
set "RC=%ERRORLEVEL%"
if "%RC%"=="0" (
  echo Build complete. Open RELEASE folder.
  start "" explorer.exe "%~dp0RELEASE"
) else (
  echo Build failed. Check build-logs and README.md.
)
pause
exit /b %RC%
