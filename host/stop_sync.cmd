@echo off
setlocal
if exist "%~dp0..\MailSyncHost.exe" (
    start "" /wait "%~dp0..\MailSyncHost.exe" --stop
) else (
    py "%~dp0mail_sync_host.py" --stop
)
