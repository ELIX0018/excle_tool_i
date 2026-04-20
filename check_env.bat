@echo off
title Environment Check and Setup

echo ================================
echo Data Converter Environment Setup
echo ================================

echo.
echo Checking system architecture...
wmic os get osarchitecture | findstr /C:"64" >nul
if %errorlevel% equ 0 (
    echo System: 64-bit
) else (
    echo System: 32-bit
)

echo.
echo Checking Python installation...
python --version >nul 2>&1
if %errorlevel% equ 0 (
    echo Python is installed
    for /f "tokens=*" %%i in ('python --version') do set PYTHON_VERSION=%%i
    echo %PYTHON_VERSION%
    
    echo.
    echo Checking pip installation...
    python -m pip --version >nul 2>&1
    if %errorlevel% equ 0 (
        echo pip is installed
        python -m pip --version
    ) else (
        echo pip is not installed, trying to install...
        python -m ensurepip --upgrade
        if %errorlevel% equ 0 (
            echo pip installed successfully
        ) else (
            echo Failed to install pip
            echo Please download and install Python from https://www.python.org/downloads/
            goto end
        )
    )
    
    echo.
    echo Upgrading pip...
    python -m pip install --upgrade pip
    
    echo.
    echo Installing required packages...
    echo Installing pandas...
    python -m pip install pandas
    if %errorlevel% neq 0 (
        echo Failed to install pandas
        goto end
    )
    
    echo Installing openpyxl...
    python -m pip install openpyxl
    if %errorlevel% neq 0 (
        echo Failed to install openpyxl
        goto end
    )
    
    echo Installing xlrd for xls support...
    python -m pip install xlrd>=2.0.1
    if %errorlevel% neq 0 (
        echo Failed to install xlrd
        goto end
    )
    
    echo Installing pyinstaller...
    python -m pip install pyinstaller
    if %errorlevel% neq 0 (
        echo Failed to install pyinstaller
        goto end
    )
    
    echo.
    echo All packages installed successfully!
    echo.
    echo You can now run:
    echo 1. run_converter.bat for command line version
    echo 2. run_gui.bat for GUI version
    echo 3. build_exe.bat to package command line version as exe
    echo 4. build_gui_exe.bat to package GUI version as exe
    echo.
    echo Note: For .xls files, xlrd library has been installed
    echo For .xlsx files, openpyxl library has been installed
) else (
    echo Python is not installed or not in PATH
    echo.
    echo Please download and install Python 3.x from:
    echo https://www.python.org/downloads/
    echo.
    echo During installation, make sure to check:
    echo "Add Python to PATH" option
)

:end
echo.
echo Press any key to exit...
pause >nul