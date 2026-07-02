@echo off
title Build Otipaymsowin
cd /d "%~dp0"
echo.
echo Building Run Otipaymsowin.exe and Install Otipaymsowin.exe ...
echo Output goes in this same folder.
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build_app.ps1" -Installer
echo.
pause
