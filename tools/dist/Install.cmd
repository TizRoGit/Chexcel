@echo off
rem Installs Chexcel for the current Windows user. No administrator rights needed.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup.ps1" install
echo.
pause
