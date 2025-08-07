@echo off
echo ================================================
echo   Screenshot to Excel App - Dependency Installer
echo ================================================
echo.

echo [1/4] Upgrading pip...
python.exe -m pip install --upgrade pip
if %errorlevel% neq 0 (
    echo Warning: pip upgrade failed, continuing anyway...
)
echo.

echo [2/4] Installing dependencies (Method 1: Standard)...
pip install pillow keyboard pyautogui openpyxl pywin32 numpy
if %errorlevel% equ 0 (
    echo Standard installation successful!
    goto :success
)

echo.
echo Method 1 failed. Trying Method 2: Binary-only packages...
pip install --only-binary=all pillow keyboard pyautogui openpyxl pywin32 numpy
if %errorlevel% equ 0 (
    echo Binary-only installation successful!
    goto :success
)

echo.
echo Method 2 failed. Trying Method 3: Individual package installation...
set "install_failed=0"

echo Installing Pillow...
pip install --only-binary=all pillow
if %errorlevel% neq 0 set "install_failed=1"

echo Installing keyboard...
pip install keyboard
if %errorlevel% neq 0 set "install_failed=1"

echo Installing pyautogui...
pip install pyautogui
if %errorlevel% neq 0 set "install_failed=1"

echo Installing openpyxl...
pip install openpyxl
if %errorlevel% neq 0 set "install_failed=1"

echo Installing pywin32...
pip install pywin32
if %errorlevel% neq 0 set "install_failed=1"

echo Installing numpy...
pip install numpy
if %errorlevel% neq 0 set "install_failed=1"

if "%install_failed%"=="0" (
    echo Individual installation successful!
    goto :success
)

echo.
echo [3/4] All methods failed. Checking for conda...
where conda >nul 2>nul
if %errorlevel% equ 0 (
    echo Conda found! Trying conda installation...
    conda install -c conda-forge pillow keyboard pyautogui openpyxl numpy -y
    pip install pywin32
    if %errorlevel% equ 0 (
        echo Conda installation successful!
        goto :success
    )
)

echo.
echo [4/4] Installation troubleshooting...
echo All automatic installation methods failed.
echo.
echo Possible solutions:
echo 1. Install Python 3.8-3.12 (current Python 3.13 may have compatibility issues)
echo 2. Install Microsoft Visual C++ Build Tools
echo 3. Try running this script as Administrator
echo 4. Install Anaconda/Miniconda and run: conda install pillow keyboard pyautogui openpyxl
echo.
echo For more help, see README.md
goto :end

:success
echo.
echo ================================================
echo   Installation completed successfully!
echo ================================================
echo.
echo [Verification] Checking installed packages...
python -c "import pillow; print('✓ Pillow installed')" 2>nul || echo "✗ Pillow check failed"
python -c "import keyboard; print('✓ Keyboard installed')" 2>nul || echo "✗ Keyboard check failed"
python -c "import pyautogui; print('✓ PyAutoGUI installed')" 2>nul || echo "✗ PyAutoGUI check failed"
python -c "import openpyxl; print('✓ OpenPyXL installed')" 2>nul || echo "✗ OpenPyXL check failed"
python -c "import win32com.client; print('✓ PyWin32 installed')" 2>nul || echo "✗ PyWin32 check failed"
python -c "import numpy; print('✓ NumPy installed')" 2>nul || echo "✗ NumPy check failed"
echo.
echo To run the application:
echo   • Double-click run.bat
echo   • Or run: python main.py
echo.

:end
pause
