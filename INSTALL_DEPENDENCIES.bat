@echo off
setlocal
cd /d "%~dp0"
echo Installing RedBus dependencies for Python 3.14...
py -3.14 -m pip install playwright openpyxl customtkinter
if errorlevel 1 (
  echo Python 3.14 install failed. Trying default Python...
  py -m pip install playwright openpyxl customtkinter
)
echo Installing Chromium browser...
py -3.14 -m playwright install chromium
if errorlevel 1 py -m playwright install chromium
echo Setup command finished. Check any errors above.
pause
