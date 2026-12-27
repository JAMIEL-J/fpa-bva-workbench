@echo off
setlocal
cd /d "%~dp0"

set "PY="
if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else if exist "venv\Scripts\python.exe" (
    set "PY=venv\Scripts\python.exe"
) else (
    where py >nul 2>&1
    if not errorlevel 1 (
        set "PY=py -3"
    ) else (
        where python >nul 2>&1
        if not errorlevel 1 (
            set "PY=python"
        )
    )
)

if "%PY%"=="" (
    echo Python 3 was not found. Install Python 3.10+ and run:
    echo   pip install -r requirements.txt
    pause
    exit /b 1
)

%PY% -c "import flask, waitress, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Required packages are missing for %PY%.
    echo Install them with:
    echo   %PY% -m pip install -r requirements.txt
    pause
    exit /b 1
)

%PY% web.py
if errorlevel 1 pause
