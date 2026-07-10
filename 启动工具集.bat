@echo off
title 建筑师工具集合

echo === Stopping old server ===
taskkill /F /IM python.exe >nul 2>&1
taskkill /F /IM python3.exe >nul 2>&1
timeout /t 1 /nobreak >nul

echo === Starting server ===
start "Server" python server.py
timeout /t 2 /nobreak >nul

echo === Opening browser (incognito, no cache) ===
start chrome --incognito --disable-cache http://localhost:8080

echo.
echo === Done! ===
echo Close this window to stop server.
pause
