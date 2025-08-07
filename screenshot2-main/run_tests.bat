@echo off
echo ================================================
echo   Screenshot App - Position Test Runner
echo ================================================
echo.

echo Running position tests...
python test_position_standalone.py

echo.
echo If tests fail, check main.py position calculation logic.
echo Pay special attention to paste_screenshot_to_excel function.
pause
