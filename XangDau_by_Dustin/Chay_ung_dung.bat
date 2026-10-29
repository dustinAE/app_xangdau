@echo off
chcp 65001 >nul
cd /d "%~dp0"
if exist "release\Windows\XangDau_by_Dustin\XangDau_by_Dustin.exe" (
    start "" "release\Windows\XangDau_by_Dustin\XangDau_by_Dustin.exe"
    exit /b 0
)
where py >nul 2>nul
if errorlevel 1 (
    echo Can cai Python 3.11 hoac moi hon tu python.org. Bat tuy chon Add Python to PATH.
    pause
    exit /b 1
)
if not exist ".venv\Scripts\python.exe" py -3 -m venv .venv
if errorlevel 1 goto :failed
".venv\Scripts\python.exe" -c "import customtkinter, openpyxl, lxml" >nul 2>nul
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto :failed
)
".venv\Scripts\python.exe" app.py
if errorlevel 1 goto :failed
exit /b 0
:failed
echo Khong the khoi dong. Vui long xem loi ben tren.
pause
exit /b 1
