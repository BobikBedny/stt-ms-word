@echo off

set "PROGRAM_DIR=%LOCALAPPDATA%\Dictation"
set "STARTUP=%APPDATA%\Microsoft\Word\STARTUP\dictation.dotm"

echo Deleting word module...
rmdir /s /q "%PROGRAM_DIR%"
del /q "%STARTUP%"
if errorlevel 1 goto error

echo.
echo All components removed.
pause
exit /b 0

:error
echo.
echo Failed to uninstall components.
pause
exit /b 1
