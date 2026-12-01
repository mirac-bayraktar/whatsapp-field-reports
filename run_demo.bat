@echo off
cd /d "%~dp0"
echo Installing requirements...
python -m pip install -r requirements.txt
echo.
python field_report.py samples\chat_export
echo.
start "" "output\reports"
start "" "output\field_log.xlsx"
pause
