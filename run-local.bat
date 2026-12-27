@echo off
setlocal
cd /d "%~dp0"

echo ==================================================
echo JobHunter AI - Local Launcher
echo ==================================================
echo Working folder: "%CD%"
echo.

if not exist "24dec_1157.py" (
    echo [ERROR] 24dec_1157.py was not found in "%CD%".
    pause
    exit /b 1
)

set "PY_CMD="
where python >nul 2>nul && set "PY_CMD=python"
if not defined PY_CMD (
    where py >nul 2>nul && set "PY_CMD=py"
)

if not defined PY_CMD (
    echo [ERROR] Python is not installed or not in PATH.
    pause
    exit /b 1
)

echo Using Python:
%PY_CMD% --version
echo.

set "PYTHONUNBUFFERED=1"
set "PORT=8000"

start "" "http://127.0.0.1:8000/"
%PY_CMD% -u "24dec_1157.py"

echo.
echo [INFO] Process exited with code %errorlevel%.
pause