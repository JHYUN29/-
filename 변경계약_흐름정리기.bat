@echo off
setlocal
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\server.ps1" -OpenBrowser
if errorlevel 1 pause
