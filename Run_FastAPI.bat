@echo off
title VMS Submissions Data Cleanser - FastAPI Server
echo ======================================================================
echo           VMS Submissions Data Cleanser - FastAPI Server
echo ======================================================================
echo.

:: Detect Python
set PYTHON_CMD=python
py --version >nul 2>&1
if %ERRORLEVEL% equ 0 (
    set PYTHON_CMD=py
)

echo [1/3] Checking dependencies...
%PYTHON_CMD% -m pip install -r "%~dp0requirements.txt"
if %ERRORLEVEL% neq 0 (
    echo [ERROR] Failed to install dependencies. Please ensure Python and pip are installed.
    pause
    exit /b 1
)

echo.
echo [2/3] Starting FastAPI server on http://127.0.0.1:8000 ...
echo [3/3] Opening application in your default browser...
start "" "http://127.0.0.1:8000"

%PYTHON_CMD% -m uvicorn main:app --app-dir "%~dp0" --host 127.0.0.1 --port 8000 --reload

pause
