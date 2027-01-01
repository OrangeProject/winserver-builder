@echo off
if "%~1"=="" (echo Drop design sheet .xlsx files on this file.& pause & exit /b 1)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0New-BuildScript.ps1" %*
pause
