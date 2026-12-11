@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\build-macos-ci.ps1"
set "RC=%ERRORLEVEL%"
if "%RC%"=="0" start "" explorer.exe "%~dp0RELEASE"
pause
exit /b %RC%
