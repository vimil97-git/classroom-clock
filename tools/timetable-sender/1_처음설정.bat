@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0send-timetable.ps1" -Setup
pause
