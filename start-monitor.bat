@echo off
setlocal EnableExtensions
cd /d "%~dp0"

if not exist "accounts.json" (
  echo accounts.json not found. Copy accounts.example.json to accounts.json and fill clientId/refreshToken first.
  pause
  exit /b 1
)

where py >nul 2>nul
if not errorlevel 1 (
  py -3 ms_code_monitor.py %*
  exit /b %errorlevel%
)

where python >nul 2>nul
if not errorlevel 1 (
  python ms_code_monitor.py %*
  exit /b %errorlevel%
)

echo Python 3 was not found.
pause
exit /b 1
