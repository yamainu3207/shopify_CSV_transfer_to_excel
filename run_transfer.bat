@echo off
rem Shopify cart CSV -> Excel order sheet transfer launcher
rem Double-click to run. Uses the latest YYMMDD folder's cart.csv.
chcp 65001 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0transfer_to_order.ps1"
echo.
pause
