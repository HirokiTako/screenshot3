#!/usr/bin/env python3
"""
スクリーンショット撮影テスト（黒画面問題の確認用）
"""

import os
import tempfile
import time
try:
    import pyautogui
    from PIL import Image
    print("✓ pyautogui, PIL imported successfully")
except ImportError as e:
    print(f"✗ Import error: {e}")
    print("このテストはWindowsでのみ動作します")
    exit(1)

def test_screenshot():
    """スクリーンショット撮影テスト"""
    print("スクリーンショット撮影テスト開始...")
    
    # 3秒後にスクリーンショット撮影
    print("3秒後にスクリーンショットを撮影します...")
    time.sleep(3)
    
    try:
        # 全画面スクリーンショット
        screenshot = pyautogui.screenshot()
        print(f"スクリーンショット撮影成功: {screenshot.width}x{screenshot.height}")
        
        # 一時ファイルに保存してテスト
        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
        screenshot.save(temp_file.name, 'PNG')
        temp_file.close()
        
        print(f"一時ファイル保存成功: {temp_file.name}")
        
        # ファイルサイズ確認
        file_size = os.path.getsize(temp_file.name)
        print(f"ファイルサイズ: {file_size} bytes")
        
        if file_size < 1000:
            print("⚠️ ファイルサイズが小さすぎます（黒画面の可能性）")
        else:
            print("✓ ファイルサイズ正常")
        
        # 画像をリサイズテスト
        base_width = 1144
        scale = 0.5  # 50%スケール
        target_width = int(base_width * scale)
        aspect_ratio = screenshot.height / screenshot.width
        target_height = int(target_width * aspect_ratio)
        
        resized_image = screenshot.resize((target_width, target_height), Image.Resampling.LANCZOS)
        print(f"リサイズ成功: {screenshot.width}x{screenshot.height} → {resized_image.width}x{resized_image.height}")
        
        # リサイズ後の画像も保存
        temp_file2 = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
        resized_image.save(temp_file2.name, 'PNG')
        temp_file2.close()
        
        file_size2 = os.path.getsize(temp_file2.name)
        print(f"リサイズ後ファイルサイズ: {file_size2} bytes")
        
        # 一時ファイル削除
        os.unlink(temp_file.name)
        os.unlink(temp_file2.name)
        print("一時ファイル削除完了")
        
        return True
        
    except Exception as e:
        print(f"✗ エラー発生: {e}")
        return False

if __name__ == "__main__":
    success = test_screenshot()
    if success:
        print("\n✓ スクリーンショット撮影テスト成功")
    else:
        print("\n✗ スクリーンショット撮影テスト失敗")
