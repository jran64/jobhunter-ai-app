@echo off
setlocal
cd /d "%~dp0"

set "PORT=8000"
set "PYTHON_EXE=python"

where python >nul 2>&1
if errorlevel 1 (
    if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set "PYTHON_EXE=%LocalAppData%\Programs\Python\Python312\python.exe"
    if exist "%LocalAppData%\Programs\Python\Python311\python.exe" set "PYTHON_EXE=%LocalAppData%\Programs\Python\Python311\python.exe"
)

"%PYTHON_EXE%" -c "import requests" >nul 2>&1
if errorlevel 1 (
    echo Installing required package: requests...
    "%PYTHON_EXE%" -m pip install -q requests
)

echo Starting JobHunter AI App on port %PORT%...
"%PYTHON_EXE%" "jobhunter_app.py"

if errorlevel 1 (
    echo.
    echo JobHunter AI App exited with an error.
    pause
)
endlocal
