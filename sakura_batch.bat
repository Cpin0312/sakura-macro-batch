@echo off
rem Sakura macro batch runner - starts sakura_batch.ps1 in the same folder
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0sakura_batch.ps1"
