@echo off
setlocal
title DSS Tools Local Installer Build
cd /d "%~dp0"

echo Building DSS Tools local installer...
echo This window will remain open when the build finishes.
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "tools\build_local_installer.ps1" -Clean
set "EXIT_CODE=%ERRORLEVEL%"

echo.
if not "%EXIT_CODE%"=="0" (
    echo Build failed with exit code %EXIT_CODE%.
    echo Review the messages above for the failed build step.
) else (
    echo Build complete.
    echo Installer: "%CD%\.local-updater\installer\DSSToolsSetup.exe"
)
echo.
echo Press any key to close this build window.
pause >nul
exit /b %EXIT_CODE%
