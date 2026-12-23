@echo off
rem Removes only what the Hanabiz helper installer added.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0files\uninstall.ps1"
pause
