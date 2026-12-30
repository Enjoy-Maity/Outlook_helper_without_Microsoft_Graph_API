@echo off
rem Launch the Outlook Bridge installer (GUI by default).
rem Pass --silent for an unattended install, e.g.:
rem   outlook_bridge_installer.cmd --silent --browsers chrome,edge
setlocal
python "%~dp0outlook_bridge_installer.py" %*
if errorlevel 1 pause
