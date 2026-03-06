@echo off
cd /d "%~dp0.."
powershell -ExecutionPolicy Bypass -File "%~dp0daily_push_to_github.ps1"
pause
