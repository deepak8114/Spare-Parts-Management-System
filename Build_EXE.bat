@echo off
title Spare Parts Manager - EXE Builder
color 0B
echo ================================================================
echo   SPARE PARTS MANAGER - One-Click EXE Builder
echo ================================================================
echo.
echo This will turn spare_parts_manager.py into a single file called
echo SparePartsManager.exe that you can copy to ANY Windows computer
echo and double-click to run - no Python needed on that computer.
echo.
echo This only needs to be run ONCE, on ANY Windows computer that
echo has Python installed.
echo ----------------------------------------------------------------
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python was not found on this computer.
    echo.
    echo Please install Python first:
    echo   1. Go to https://www.python.org/downloads/
    echo   2. Download and run the installer
    echo   3. IMPORTANT: tick the box "Add Python to PATH"
    echo   4. Then run this file again.
    echo.
    pause
    exit /b
)

echo [1/3] Installing required tools (openpyxl, reportlab, pyinstaller)...
echo       This may take 1-2 minutes the first time.
python -m pip install --upgrade pip --quiet
python -m pip install openpyxl reportlab pyinstaller --quiet

echo.
echo [2/3] Building SparePartsManager.exe ...
echo       Please wait, this can take a minute...
python -m PyInstaller --onefile --windowed --noconfirm --name "SparePartsManager" spare_parts_manager.py

echo.
echo [3/3] Finishing up...

if exist dist\SparePartsManager.exe (
    echo.
    echo ================================================================
    echo   SUCCESS!
    echo ================================================================
    echo.
    echo   Your app is ready here:
    echo       dist\SparePartsManager.exe
    echo.
    echo   Copy that ONE file anywhere you like - your desktop, a USB
    echo   drive, or any other employee's computer - and just double
    echo   click it to open the app. No Python or installation needed
    echo   on those other computers.
    echo.
    echo   The first time it runs, it will create a file called
    echo   "spare_parts_data.db" next to it - that's where all your
    echo   entries are stored.
    echo ================================================================
) else (
    echo.
    echo [ERROR] The build did not finish successfully.
    echo Please scroll up to see the error message, or share it for help.
)

echo.
pause
