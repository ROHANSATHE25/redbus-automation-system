@echo off
setlocal
set PYTHONDONTWRITEBYTECODE=1
cd /d "%~dp0"
title RedBus Automation Control Panel
echo ================================================================
echo   RedBus Automation Control Panel
echo ================================================================
if not exist "%~dp0control_panel.py" (
  echo ERROR: control_panel.py missing from %~dp0
  pause
  exit /b 2
)
where py >nul 2>nul
if %errorlevel%==0 (
  py -3.14 "%~dp0control_panel.py"
  if not errorlevel 1 goto :end
  echo Python 3.14 launch failed; trying default Python...
  py "%~dp0control_panel.py"
  if not errorlevel 1 goto :end
)
python "%~dp0control_panel.py"
if errorlevel 1 pause
:end
endlocal
