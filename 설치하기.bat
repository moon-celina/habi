@echo off
rem Hanabiz helper installer. No admin rights needed. Safe to run again.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0files\install.ps1"
pause
