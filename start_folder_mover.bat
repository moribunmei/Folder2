@echo off
cd /d "%~dp0"
where pyw >nul 2>nul
if %errorlevel%==0 (
  start "" pyw folder_mover.py
  exit /b
)
where pythonw >nul 2>nul
if %errorlevel%==0 (
  start "" pythonw folder_mover.py
  exit /b
)
where py >nul 2>nul
if %errorlevel%==0 (
  start "" py folder_mover.py
  exit /b
)
echo Python was not found on this PC.
echo Install Python from https://www.python.org/downloads/
echo and check "Add python.exe to PATH" in the installer.
pause
