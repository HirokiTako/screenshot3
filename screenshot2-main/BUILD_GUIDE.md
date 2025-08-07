# 🌮 Tacoshot アプリ化完全ガイド

## 📋 概要

このガイドでは、TacoshotをWindows用実行ファイル（.exe）に変換する手順を詳しく説明します。

## 🎯 完了後の成果物

- `Tacoshot.exe` - スタンドアロン実行ファイル
- 🌮 アイコン付きのアプリケーション
- Microsoft Excelと連携するスクリーンショットアプリ

## 🚀 手順1: 環境準備

### 1.1 必要なソフトウェア
- Python 3.8-3.12（推奨）
- Microsoft Excel
- Git（オプション）

### 1.2 プロジェクトファイルの確認
```
tacoshot/
├── main.py              ✓ メインアプリケーション
├── requirements.txt     ✓ 依存関係
├── app_icon.ico        ✓ アプリアイコン
├── tacoshot.spec       ✓ PyInstaller設定
├── build_exe.bat       ✓ ビルドスクリプト（詳細）
├── build_simple.bat    ✓ ビルドスクリプト（簡単）
└── install.bat         ✓ 依存関係インストール
```

## 🛠️ 手順2: 依存関係のインストール

### 2.1 自動インストール（推奨）
```bash
install.bat
```

### 2.2 手動インストール
```bash
pip install -r requirements.txt
pip install pyinstaller
```

## 🎯 手順3: アプリケーションのビルド

### 3.1 簡単ビルド（推奨）
```bash
build_simple.bat
```

### 3.2 詳細ビルド
```bash
build_exe.bat
```

### 3.3 手動ビルド
```bash
pyinstaller tacoshot.spec
```

## ✅ 手順4: 完成確認

### 4.1 ファイル確認
以下のファイルが生成されていることを確認：
```
dist/
└── Tacoshot.exe  ← これが配布用ファイル
```

### 4.2 動作テスト
1. `dist/Tacoshot.exe` をダブルクリック
2. 設定画面が表示されることを確認
3. Excelが起動することを確認
4. スクリーンショット機能が動作することを確認

## 📦 手順5: 配布準備

### 5.1 配布ファイルの準備
- `dist/Tacoshot.exe` をコピー
- 必要に応じてREADME.mdも同梱

### 5.2 配布先の要件
- Windows 10/11
- Microsoft Excel（2016以上推奨）
- Microsoft Visual C++ Redistributable（通常は自動インストール済み）

## 🔧 トラブルシューティング

### エラー1: PyInstallerが見つからない
```bash
pip install pyinstaller
```

### エラー2: ビルドに失敗する
1. 管理者権限でコマンドプロンプトを起動
2. `build_exe.bat` を再実行

### エラー3: 実行時にエラーが発生
1. Microsoft Visual C++ Redistributableをインストール
2. アンチウイルスソフトの例外設定を確認

### エラー4: Excelに接続できない
1. Microsoft Excelが正しくインストールされているか確認
2. 他のExcelプロセスを終了してから実行

## 🎨 カスタマイズ

### アイコンの変更
`app_icon.ico` を別のアイコンファイルに置き換え

### アプリ名の変更
`tacoshot.spec` ファイルの `name='Tacoshot'` を変更

### 画像サイズの調整
`main.py` の `resize_image` 関数の `base_width` 値を変更（885行目付近）

**現在の設定**: 832ピクセル（ExcelのA列からM列の幅）

## 📄 ファイル詳細説明

### tacoshot.spec
PyInstallerの設定ファイル。アイコン、名前、オプションを指定。

### build_exe.bat
自動ビルドスクリプト。環境チェックとエラーハンドリングを含む。

### build_simple.bat
シンプルなビルドスクリプト。基本的なビルドのみ。

## 🎯 成功の指標

✅ `dist/Tacoshot.exe` が生成される  
✅ 実行時にアイコンが表示される  
✅ Excelとの連携が正常に動作する  
✅ 1-5キーのホットキーが機能する  
✅ スクリーンショットが正常に貼り付けられる  

## 🎉 完了！

お疲れ様でした！これで Tacoshot の実行ファイルが完成しました。

配布する際は `dist/Tacoshot.exe` を使用してください。
