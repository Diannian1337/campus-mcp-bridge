@echo off
setlocal
if exist "%~dp0..\MailSyncHost.exe" (
    start "" "%~dp0..\MailSyncHost.exe"
) else (
    start "" pyw "%~dp0mail_sync_host.py"
)
