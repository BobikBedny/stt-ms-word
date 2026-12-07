@echo off
setlocal
cd /d "%~dp0"

if not exist model\am (
    echo [ERROR] Vosk model not found in folder "model".
    goto err
)

if not exist .venv\Scripts\python.exe (
    echo Creating virtual environment...
    python -m venv .venv
    if errorlevel 1 goto err
)

rem install dependencies only when requirements.txt changed
fc /b requirements.txt .venv\requirements.installed >nul 2>&1
if errorlevel 1 (
    echo Installing dependencies...
    .venv\Scripts\python.exe -m pip install -r requirements.txt
    if errorlevel 1 goto err
    copy /y requirements.txt .venv\requirements.installed >nul
)

echo Starting program...
rem python.exe (with console) so errors are visible; use pythonw.exe for silent start
.venv\Scripts\python.exe dictate.py
if errorlevel 1 goto err
exit /b 0

:err
echo.
echo Error. See messages above.
pause
exit /b 1
