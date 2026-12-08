@echo off
setlocal
cd /d "%~dp0"

if not exist app.ico ( echo [ERROR] app.ico not found. & goto err )
if not exist model\am ( echo [ERROR] Vosk model not found in folder "model". & goto err )
if not exist dictate.py ( echo [ERROR] dictate.py not found. & goto err )

echo [1/3] Creating virtual environment...
if not exist .venv\Scripts\python.exe (
    python -m venv .venv
    if errorlevel 1 goto err
)

echo [2/3] Installing dependencies...
.venv\Scripts\python.exe -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto err

echo [3/3] Building...
.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --onedir --windowed ^
  --name Dictate --icon app.ico --add-data "app.ico;." ^
  --collect-all pymorphy3 --collect-all pymorphy3_dicts_ru ^
  --collect-all sounddevice --collect-all _sounddevice_data ^
  --collect-all vosk ^
  --collect-all rus2num --collect-all natasha --collect-all yargy --collect-all razdel ^
  --collect-all pymorphy2 --collect-all pymorphy2_dicts_ru --collect-all pymorphy2_dicts ^
  --collect-all dawg_python --collect-all navec --collect-all slovnet --collect-all ipymarkup ^
  --hidden-import win32com --hidden-import win32com.client ^
  --hidden-import pythoncom --hidden-import pywintypes ^
  --add-data "model;model" dictate.py
if errorlevel 1 goto err

copy /y install.bat dist\ >nul
if errorlevel 1 goto err
copy /y uninstall.bat dist\ >nul
if errorlevel 1 goto err
xcopy /E /I /Y word_module dist\word_module >nul
if errorlevel 1 goto err

echo.
echo Done: dist\Dictate\Dictate.exe
if not defined NOPAUSE pause
exit /b 0

:err
echo.
echo Build error.
if not defined NOPAUSE pause
exit /b 1
