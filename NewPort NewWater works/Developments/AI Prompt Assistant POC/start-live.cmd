@echo off
rem AI Prompt Assistant POC with a REAL SCv2 test tenant. Works only on this computer. Nothing typed here is saved.
title AI Prompt Assistant POC - test tenant
cd /d "%~dp0"
where node >nul 2>nul || (echo Node.js is missing. Install it from nodejs.org & pause & exit /b 1)
echo.
echo  Use a test tenant and fictitious data only. Do not open port 8091 to the internet.
echo  Keep the service key file OUTSIDE the project folder.
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0start.ps1" -Live
pause
