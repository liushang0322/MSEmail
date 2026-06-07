@echo off
setlocal EnableExtensions
cd /d "%~dp0"

where py >nul 2>nul
if not errorlevel 1 (
  py -3 web_monitor.py %*
  exit /b %errorlevel%
)

where python >nul 2>nul
if not errorlevel 1 (
  python web_monitor.py %*
  exit /b %errorlevel%
)

echo Python 3 was not found.
pause
exit /b 1
