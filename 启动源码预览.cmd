@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" bom_web.py
) else (
py -3 bom_web.py
)
if errorlevel 1 pause
