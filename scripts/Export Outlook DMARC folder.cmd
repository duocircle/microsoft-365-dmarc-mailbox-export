@echo off
setlocal

set /p SOURCE_FOLDER=Enter Outlook folder path, for example Mailbox - Alex Example\Inbox\DMARC Reports: 

set SCRIPT_DIR=%~dp0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Save-DmarcAttachmentsFromClassicOutlook.ps1" -SourceFolderPath "%SOURCE_FOLDER%" -Recurse

echo.
pause
