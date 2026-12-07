@echo off
cd /d "%~dp0"

echo Creating virtual environment...
if not exist .venv\Scripts\python.exe python -m venv .venv
if errorlevel 1 goto err

echo installing dependencies...
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto err
echo Starting program...
@echo on
start "" pythonw dictation.py
exit /b
:err
echo install error.
pause
