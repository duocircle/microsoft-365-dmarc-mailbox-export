@echo off
setlocal

set /p MAILBOX=Enter mailbox email address: 
set /p START_DATE=Enter start date, for example 2025-01-01: 

set SCRIPT_DIR=%~dp0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Export-DmarcAttachmentsWithGraph.ps1" -Mailbox "%MAILBOX%" -StartDate "%START_DATE%"

echo.
pause
