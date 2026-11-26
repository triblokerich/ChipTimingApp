@echo off
rem Run from the folder containing ipico_timing.py and the workbook.
cd /d "%~dp0"

rem Create the virtual environment if it does not exist yet
if not exist venv\Scripts\activate.bat (
    python -m venv venv
    if errorlevel 1 (
        echo Python was not found. Install it from python.org and tick "Add python.exe to PATH".
        pause
        exit /b 1
    )
)
call venv\Scripts\activate.bat

rem Install openpyxl if it is missing (checked every run)
python -c "import openpyxl" 2>nul
if errorlevel 1 (
    echo Installing openpyxl...
    python -m pip install openpyxl
)

rem Install pyserial (for the USB chip reader on the Chips screen) if it is missing
python -c "import serial" 2>nul
if errorlevel 1 (
    echo Installing pyserial...
    python -m pip install pyserial
)

echo Menu: http://localhost:8080   Announcer: http://localhost:8080/announcer
rem Start the timing server in the background so this script can open the browser
start "" /b python ipico_timing.py --xlsx Ipico_Real_Time_Results.xlsx

rem Give the server a moment to start, then open the menu in the default browser
timeout /t 3 /nobreak >nul
start "" "http://localhost:8080"

pause
