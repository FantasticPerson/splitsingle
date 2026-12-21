@echo off
setlocal
cd /d "%~dp0"

where node >nul 2>nul
if errorlevel 1 (
  echo Node.js was not found. Please install Node.js 22 or 24 LTS first.
  echo.
  pause
  exit /b 1
)

node scripts\install-offline.mjs
if errorlevel 1 (
  echo.
  pause
  endlocal & exit /b 1
)

endlocal & exit /b 0
