@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Uninstall-OutlookBridge.ps1" %*
set "RC=%ERRORLEVEL%"
echo.
pause
exit /b %RC%
