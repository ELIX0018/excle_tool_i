@echo off
title GUI Data Converter Build Script

echo ================================
echo GUI Data Converter Build Script
echo ================================

echo.
echo Checking Python environment...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo Error: Python environment not found, please install Python 3.x first
    pause
    exit /b 1
)

echo.
echo Installing required Python packages...
pip install pandas openpyxl xlrd>=2.0.1 pyinstaller
if %errorlevel% neq 0 (
    echo Error: Failed to install required packages
    pause
    exit /b 1
)

echo.
echo Building GUI Python program into exe file...
pyinstaller --onefile --windowed --hidden-import=xlrd gui_converter.py
if %errorlevel% neq 0 (
    echo Error: Build failed
    pause
    exit /b 1
)

echo.
echo Build completed!
echo The exe file is located in the dist folder: dist\gui_converter.exe

echo.
echo Press any key to exit...
pause >nul