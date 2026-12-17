@echo off
rem Starts the dummy adapter and a temporary public address for it. Close the window or press Ctrl+C to stop.
title Dummy contact center adapter
cd /d "%~dp0"
set "CF=%ProgramFiles(x86)%\cloudflared\cloudflared.exe"
if not exist "%CF%" set "CF=cloudflared"
where node >nul 2>nul || (echo Node.js is missing. Install it from nodejs.org & pause & exit /b 1)
"%CF%" --version >nul 2>nul || (echo The tunnel program is missing. Enter: winget install --id Cloudflare.cloudflared & pause & exit /b 1)
curl -s -o nul http://localhost:8080/index.html || start "Dummy adapter - keep open" /min node server.js
echo.
echo  Look for the line that ends in .trycloudflare.com
echo  Provider URL in SAP = that address + /index.html
echo  The page is public while this window is open.
echo.
"%CF%" tunnel --url http://localhost:8080 --no-autoupdate
pause
