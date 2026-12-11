@echo off
title ShipProgress Presentasi - Server Lokal
echo Menjalankan aplikasi presentasi progress kapal...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1"
pause
