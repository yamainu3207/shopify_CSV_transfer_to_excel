@echo off
rem Shopify cart CSV -> Excel order sheet transfer launcher
rem Double-click to run. Pulls cart.csv from the Downloads folder (or the latest YYMMDD folder).
chcp 65001 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0transfer_to_order.ps1"
echo.
pause
