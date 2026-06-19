@echo off
title Spare Parts Manager
color 0B

where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python was not found on this computer.
    echo.
    echo Please install Python first:
    echo   1. Go to https://www.python.org/downloads/
    echo   2. Download and run the installer
    echo   3. IMPORTANT: tick the box "Add Python to PATH"
    echo   4. Then double-click this file again.
    echo.
    pause
    exit /b
)

python -c "import openpyxl, reportlab" >nul 2>nul
if errorlevel 1 (
    echo Setting up the app for the first time, please wait...
    python -m pip install --upgrade pip --quiet
    python -m pip install openpyxl reportlab --quiet
)

python spare_parts_manager.py
