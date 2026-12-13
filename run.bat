@echo off
setlocal
cd /d "%~dp0"

echo ==================================================
echo   Thomas More ECTS Course Scraper
echo ==================================================
echo.

set "PY_CMD="
python --version >nul 2>&1
if not errorlevel 1 (
    set "PY_CMD=python"
) else (
    py -3 --version >nul 2>&1
    if not errorlevel 1 (
        set "PY_CMD=py -3"
    )
)

if "%PY_CMD%"=="" (
    echo [ERROR] Python was not found on your computer.
    echo Please install Python from https://www.python.org/downloads/
    echo IMPORTANT: Check the box "Add python.exe to PATH" during installation!
    echo.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo First-time setup: creating virtual environment...
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Could not create virtual environment.
        pause
        exit /b 1
    )
    echo Installing required packages...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERROR] Failed to install packages from requirements.txt.
        pause
        exit /b 1
    )
    echo Setup complete!
    echo.
)

".venv\Scripts\python.exe" scrape_courses.py
echo.
echo Done! Check the "exports" folder for your Word (.docx), Markdown (.md), and JSON files.
pause
