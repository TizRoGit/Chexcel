@echo off
rem Removes Chexcel for the current Windows user. Settings are kept.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup.ps1" uninstall
echo.
pause
