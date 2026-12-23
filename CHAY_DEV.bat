@echo off
setlocal
cd /d "%~dp0"
set "PATH=%USERPROFILE%\.cargo\bin;%PATH%"
node scripts/check-source.mjs
if errorlevel 1 goto fail
call npm ls --all --include=dev >nul 2>&1
if errorlevel 1 (
  call npm ci --include=dev --no-audit --no-fund
  if errorlevel 1 goto fail
)
call npm run desktop:dev
if errorlevel 1 goto fail
exit /b 0
:fail
echo Development launch failed. See README.md.
pause
exit /b 1
