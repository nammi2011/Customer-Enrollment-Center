@echo off
rem AI Prompt Assistant POC - simulated (fictitious) data. Optional: SAP Generative AI Hub. Works only on this computer.
title AI Prompt Assistant POC - simulated
cd /d "%~dp0"
where node >nul 2>nul || (echo Node.js is missing. Install it from nodejs.org & pause & exit /b 1)
echo.
echo  Press Enter at the key question to use the offline rules instead of the AI Hub.
echo  Keep the service key file OUTSIDE the project folder.
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0start.ps1"
pause
