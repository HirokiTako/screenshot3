@echo off
echo Installing PyInstaller...
pip install pyinstaller
echo.
echo Creating executable file...
pyinstaller --onefile --windowed --icon=app_icon.ico --name="ScreenshotToExcel" main.py
echo.
echo Executable created in dist folder!
echo You can now run dist/ScreenshotToExcel.exe
pause
