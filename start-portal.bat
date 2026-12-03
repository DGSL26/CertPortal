@echo off
echo =========================================
echo Starting GA1 Portal Server
echo =========================================

:: Navigate to project folder
cd /d %~dp0

:: Start server in new CMD window
start cmd /k "node server.js"

:: Open portal in Chrome
start chrome http://localhost:3000

echo =========================================
echo Server started. Portal should be open in Chrome.
echo =========================================
pause
