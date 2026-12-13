@echo off
REM Launch the Runbook / Change Implementation Plan Creator (local only)
cd /d "%~dp0"
python runbook_gui.py
if errorlevel 1 (
  echo.
  echo ERROR: app exited with code %errorlevel%
  echo If a module is missing, run:  pip install -r requirements.txt
  pause
)
