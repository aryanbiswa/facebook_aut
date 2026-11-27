@echo off
rem Double-click to start the DM dashboard. Keep this window open while you use it.
cd /d "%~dp0"
python dashboard.py
echo.
echo The dashboard stopped. If there's an error above, send it over.
pause
