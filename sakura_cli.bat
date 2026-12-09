@echo off
rem Run without window (for Task Scheduler)
rem usage: sakura_cli.bat [profile name]
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0sakura_cli.ps1" -Profile "%~1"
exit /b %ERRORLEVEL%
