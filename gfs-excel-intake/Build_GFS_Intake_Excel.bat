@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Build_GFS_Intake_Excel.ps1"
echo.
pause
