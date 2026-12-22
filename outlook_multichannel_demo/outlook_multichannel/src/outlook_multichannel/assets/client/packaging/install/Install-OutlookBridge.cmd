@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-OutlookBridge.ps1" %*
set "RC=%ERRORLEVEL%"
echo.
pause
exit /b %RC%
