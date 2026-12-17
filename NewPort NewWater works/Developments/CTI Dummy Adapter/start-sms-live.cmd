@echo off
rem SMS to case with REAL cases in a test tenant. Works only on this computer. The password is not saved.
title SMS to case - test tenant
cd /d "%~dp0"
where node >nul 2>nul || (echo Node.js is missing. Install it from nodejs.org & pause & exit /b 1)
echo.
echo  Use a test tenant only. Do not open port 8090 to the internet.
echo.
powershell -NoProfile -Command "$env:SCV2_URL = Read-Host 'Tenant address, for example https://my1000000.de1.demo.crm.cloud.sap'; $env:SCV2_USER = Read-Host 'User name'; $p = Read-Host 'Password (stays hidden)' -AsSecureString; $env:SCV2_PASSWORD = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($p)); Start-Process 'http://localhost:8090/sms.html'; node server.js"
pause
