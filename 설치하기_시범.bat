@echo off
rem Hanabiz helper installer for pilot members (gets new versions first). No admin rights needed.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0files\install.ps1" -Channel pilot
pause
