@echo off
title SlideFinder: set Claude API key
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0set-key.ps1"
echo.
pause
