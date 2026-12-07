@echo off
setlocal
cd /d "%~dp0"
echo Installing Dictation...

set "PROGRAM_DIR=%LOCALAPPDATA%\Dictation"
set "STARTUP_DIR=%APPDATA%\Microsoft\Word\STARTUP"

tasklist /fi "imagename eq winword.exe" 2>nul | find /i "winword.exe" >nul
if not errorlevel 1 (
    echo [ERROR] Word is running. Close Word and run install again.
    goto error
)

rem --- locate program folder (onedir build) ---
set "SRC_DIR="
if exist "Dictate\Dictate.exe" set "SRC_DIR=Dictate"
if not defined SRC_DIR if exist "dist\Dictate\Dictate.exe" set "SRC_DIR=dist\Dictate"
if not defined SRC_DIR (
    if exist build_windows.bat (
        echo Building...
        set "NOPAUSE=1"
        call build_windows.bat
        if errorlevel 1 goto error
        if exist "dist\Dictate\Dictate.exe" set "SRC_DIR=dist\Dictate"
    )
)
if not defined SRC_DIR (
    echo [ERROR] Dictate\Dictate.exe not found.
    goto error
)

rem --- locate template ---
set "TEMPLATE_FILE="
if exist "word_module\dictation.dotm" set "TEMPLATE_FILE=word_module\dictation.dotm"
if not defined TEMPLATE_FILE if exist "dist\word_module\dictation.dotm" set "TEMPLATE_FILE=dist\word_module\dictation.dotm"
if not defined TEMPLATE_FILE (
    echo [ERROR] dictation.dotm not found.
    goto error
)

echo Copying program to %PROGRAM_DIR% ...
if exist "%PROGRAM_DIR%" rmdir /s /q "%PROGRAM_DIR%"
mkdir "%PROGRAM_DIR%"
if errorlevel 1 goto error
xcopy /E /I /Y /Q "%SRC_DIR%\*" "%PROGRAM_DIR%\" >nul
if errorlevel 1 goto error

echo Copying Word template...
if not exist "%STARTUP_DIR%" (
    mkdir "%STARTUP_DIR%"
    if errorlevel 1 goto error
)
copy /y "%TEMPLATE_FILE%" "%STARTUP_DIR%\" >nul
if errorlevel 1 goto error
powershell -NoProfile -Command "Unblock-File -LiteralPath '%STARTUP_DIR%\dictation.dotm'" >nul 2>&1

echo.
echo Installation completed. Start Word to see the Dictation button.
pause
exit /b 0

:error
echo.
echo Installation error.
pause
exit /b 1
