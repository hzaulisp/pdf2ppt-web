@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo ============================================
echo   PDF to Editable PPT - Web Edition
echo ============================================
echo.

set "PY="
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not defined PY (
  where python >nul 2>nul && set "PY=python"
)
if not defined PY (
  where py >nul 2>nul && set "PY=py -3"
)
if not defined PY (
  echo [ERROR] Python 3 was not found. Install Python 3 and add it to PATH.
  pause
  exit /b 1
)

echo Starting local server...
echo Browser will open automatically. Close this window to stop the server.
echo.
%PY% -X utf8 web_app.py
echo.
echo Server stopped.
pause
