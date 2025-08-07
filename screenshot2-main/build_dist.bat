@echo off
echo Creating distribution-ready executable...
echo Installing PyInstaller if not already installed...
pip install pyinstaller
echo.
echo Building executable with enhanced compatibility...
pyinstaller --onefile --windowed --icon=app_icon.ico --name="ScreenshotToExcel" --hidden-import=win32timezone --hidden-import=pywintypes --add-data="app_icon.ico;." main.py
echo.
echo Distribution-ready executable created in dist folder!
echo File: dist/ScreenshotToExcel.exe
echo.
echo This executable can be distributed to other Windows computers.
pause
