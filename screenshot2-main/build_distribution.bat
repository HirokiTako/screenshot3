@echo off
echo ========================================
echo    Screenshot to Excel App - 配布版作成
echo ========================================
echo.

REM 前回のビルドファイルを削除
if exist "dist" (
    echo 古いビルドファイルを削除しています...
    rmdir /s /q dist
)
if exist "build" (
    rmdir /s /q build
)

REM PyInstallerがインストールされているかチェック
echo PyInstallerの確認中...
python -c "import PyInstaller" 2>nul
if errorlevel 1 (
    echo PyInstallerがインストールされていません。インストールしています...
    pip install pyinstaller
    if errorlevel 1 (
        echo PyInstallerのインストールに失敗しました。
        pause
        exit /b 1
    )
)

echo.
echo ========================================
echo    実行ファイルを作成しています...
echo ========================================

REM 最も安定した設定でexeファイルを作成
pyinstaller ^
    --onefile ^
    --windowed ^
    --icon=app_icon.ico ^
    --name="ScreenshotToExcel" ^
    --hidden-import=win32timezone ^
    --hidden-import=pywintypes ^
    --hidden-import=pythoncom ^
    --add-data="app_icon.ico;." ^
    main.py

REM ビルド結果をチェック
if exist "dist\ScreenshotToExcel.exe" (
    echo.
    echo ========================================
    echo    ✅ 配布用ファイルの作成が完了しました！
    echo ========================================
    echo.
    echo 📁 配布ファイル: dist\ScreenshotToExcel.exe
    echo.
    echo 📋 配布方法:
    echo   1. dist\ScreenshotToExcel.exe をコピー
    echo   2. このファイル1つだけで動作します
    echo   3. 配布先にはMicrosoft Excelが必要です
    echo.
    echo 💡 ヒント:
    echo   - ZIP圧縮して配布することもできます
    echo   - ファイルサイズ: 
    for %%I in ("dist\ScreenshotToExcel.exe") do echo     %%~zI bytes
    echo.
) else (
    echo.
    echo ========================================
    echo    ❌ ビルドに失敗しました
    echo ========================================
    echo.
    echo 考えられる原因:
    echo   - アンチウイルスソフトの干渉
    echo   - 必要なライブラリの不足
    echo   - 権限の問題
    echo.
    echo 対処法:
    echo   1. 管理者権限でこのバッチファイルを実行
    echo   2. アンチウイルスソフトを一時的に無効化
    echo   3. install.bat を先に実行してライブラリを確認
    echo.
)

pause
