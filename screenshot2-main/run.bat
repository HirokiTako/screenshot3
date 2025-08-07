@echo off
echo ================================================
echo   Screenshot to Excel App - Launcher
echo ================================================
echo.
echo Starting Screenshot to Excel App...
echo.

REM Check if Python is available
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo Error: Python is not installed or not in PATH
    echo Please install Python first or run install.bat
    pause
    exit /b 1
)

REM Run the application
python main.py

REM Check exit code
if %errorlevel% neq 0 (
    echo.
    echo Application exited with error code: %errorlevel%
    echo.
    echo If you see import errors, please run install.bat first
)

echo.
pause
