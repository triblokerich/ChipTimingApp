@echo off
title Swim Timing Launcher

rem Go to the folder containing the application
cd /d "%~dp0"

rem Create virtual environment if it doesn't exist
if not exist venv\Scripts\activate.bat (
    python -m venv venv
    if errorlevel 1 (
        echo Python was not found. Install it from python.org and tick "Add python.exe to PATH".
        pause
        exit /b 1
    )
)

rem Activate virtual environment
call venv\Scripts\activate.bat

rem Check and install required package
python -c "import openpyxl" 2>nul
if errorlevel 1 (
    echo Installing openpyxl...
    python -m pip install openpyxl
)

rem Start the application in a separate CMD window
start "Swim Timing Server" cmd /k python start_app.py

rem Give the server time to start
timeout /t 3 /nobreak >nul

rem Open Chrome at the application address
rem start "" chrome "http://localhost:8081"

rem Close this launcher window
exit
