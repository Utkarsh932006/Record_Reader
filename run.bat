@echo off
title Haier Uptime Report Generator
echo ===================================================
echo       Haier Uptime Report Generator (Windows)
echo ===================================================
echo.

python main.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERROR] Script encountered an error (code %ERRORLEVEL%).
)

echo.
pause
