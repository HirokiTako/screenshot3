@echo off
echo 🌮 Tacoshot - 配布パッケージ作成
echo.

REM ビルドが完了しているかチェック
if not exist "dist\Tacoshot.exe" (
    echo ❌ Tacoshot.exe が見つかりません。
    echo まず build_simple.bat または build_exe.bat を実行してください。
    pause
    exit /b 1
)

REM 配布フォルダを作成
if exist "distribution" rmdir /s /q distribution
mkdir distribution

REM ファイルをコピー
echo 📦 配布ファイルを準備中...
copy "dist\Tacoshot.exe" "distribution\"
copy "DISTRIBUTION_README.txt" "distribution\README.txt"

REM ZIP圧縮（PowerShellを使用）
echo 🗜️ ZIP圧縮中...
powershell -Command "Compress-Archive -Path 'distribution\*' -DestinationPath 'Tacoshot_v1.0.zip' -Force"

echo.
echo ✅ 配布パッケージが完成しました！
echo.
echo 📁 配布方法:
echo   方法1: distribution\Tacoshot.exe を単体で配布
echo   方法2: Tacoshot_v1.0.zip を配布（推奨）
echo.
echo 📋 配布先の要件:
echo   - Windows 10/11
echo   - Microsoft Excel
echo.

pause
