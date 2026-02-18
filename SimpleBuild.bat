@echo off
echo ========================================
echo Excel Manager - Simple Build
echo ========================================
echo.
echo Checking Python...
python --version
if %errorlevel% neq 0 (
    echo.
    echo ERROR: Python not installed!
    echo Download: https://www.python.org/downloads/
    pause
    exit /b 1
)

echo.
echo Step 1: Installing packages...
python -m pip install --upgrade pip
python -m pip install PyQt5 openpyxl pandas python-docx reportlab pyinstaller

echo.
echo Step 2: Building EXE...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
python -m PyInstaller --clean excel_manager.spec

echo.
if exist "dist\ExcelManager.exe" (
    echo SUCCESS! File: dist\ExcelManager.exe
    explorer dist
) else (
    echo FAILED! Check errors above
)
pause
