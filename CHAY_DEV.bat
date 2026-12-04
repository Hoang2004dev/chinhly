@echo off
setlocal
cd /d "%~dp0"
set "PATH=%USERPROFILE%\.cargo\bin;%PATH%"
node scripts/check-source.mjs
if errorlevel 1 goto fail
if not exist node_modules\@tauri-apps\cli\package.json (
  call npm ci --no-audit --no-fund
  if errorlevel 1 goto fail
)
call npm run desktop:dev
if errorlevel 1 goto fail
exit /b 0
:fail
echo Development launch failed. See README.md.
pause
exit /b 1
