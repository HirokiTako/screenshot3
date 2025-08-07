@echo off
echo Tacoshot - 簡単ビルド
echo.
echo PyInstallerでアプリケーションをビルドしています...

pyinstaller --onefile --windowed --icon=app_icon.ico --name="Tacoshot" main.py

if exist "dist\Tacoshot.exe" (
    echo.
    echo ✓ ビルド成功！
    echo 実行ファイル: dist\Tacoshot.exe
    echo.
) else (
    echo.
    echo ✗ ビルドに失敗しました。
)

pause
