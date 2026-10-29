@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
    echo Can cai Python 3.11 hoac moi hon tu python.org.
    pause
    exit /b 1
)
if not exist ".venv\Scripts\python.exe" py -3 -m venv .venv
if errorlevel 1 goto :failed
".venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :failed
".venv\Scripts\python.exe" build.py
if errorlevel 1 goto :failed
echo Da tao ban chay Windows trong release\Windows\XangDau_by_Dustin
echo Copy ca folder nay sang may khac. May nhan khong can cai Python.
pause
exit /b 0
:failed
echo Dong goi that bai. Vui long xem loi ben tren.
pause
exit /b 1
