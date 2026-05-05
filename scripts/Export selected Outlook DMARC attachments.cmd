@echo off
setlocal

set SCRIPT_DIR=%~dp0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Save-DmarcAttachmentsFromClassicOutlook.ps1"

echo.
pause
