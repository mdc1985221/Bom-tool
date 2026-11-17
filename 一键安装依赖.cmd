@echo off
cd /d "%~dp0"
py -3 -m venv .venv
if errorlevel 1 goto fail
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto fail
echo Dependencies installed. Run start script next.
pause
exit /b 0
:fail
echo Installation failed. Check Python and the error message above.
pause
exit /b 1
