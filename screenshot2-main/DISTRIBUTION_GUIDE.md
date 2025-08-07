# 配布用実行ファイル作成手順

## 🎯 簡単3ステップ

### 1️⃣ 準備
```bash
install.bat
```
（依存関係を自動インストール）

### 2️⃣ 配布用ファイル作成
```bash
build_distribution.bat
```
（実行ファイルを自動作成）

### 3️⃣ 配布
`dist\ScreenshotToExcel.exe` をコピーして配布

## ✅ 完了！

- **配布ファイル**: 1つのexeファイルのみ
- **配布先要件**: Windows + Microsoft Excel
- **サイズ**: 約50-80MB
- **ZIP圧縮**: 可能（推奨）

## 🔧 エラー時の対処

**ビルドエラー:**
- 管理者権限で実行
- アンチウイルスソフトを一時無効化

**実行エラー:**
- Microsoft Visual C++ Redistributable をインストール
