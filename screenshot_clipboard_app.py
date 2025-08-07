import tkinter as tk
from tkinter import ttk, messagebox
import pyautogui
from PIL import Image
import io
import subprocess

class ScreenshotClipboardApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("スクリーンショット → クリップボード")
        self.root.geometry("300x150")
        self.root.resizable(False, False)
        self.create_widgets()
        self.root.mainloop()

    def create_widgets(self):
        frame = ttk.Frame(self.root, padding=20)
        frame.pack(fill="both", expand=True)
        ttk.Button(frame, text="スクリーンショットを撮ってクリップボードへ", command=self.screenshot_to_clipboard).pack(fill="x", pady=10)

    def screenshot_to_clipboard(self):
        try:
            # 画面全体のスクリーンショット取得
            img = pyautogui.screenshot()
            # Pillow Image型に変換
            img = img.convert("RGB")
            # 幅800pxにリサイズ（縦横比維持）
            base_width = 800
            w_percent = (base_width / float(img.size[0]))
            h_size = int((float(img.size[1]) * float(w_percent)))
            img = img.resize((base_width, h_size), Image.LANCZOS)
            # PNGバイトデータに変換
            output = io.BytesIO()
            img.save(output, format="PNG")
            png_data = output.getvalue()
            # xclipでクリップボードに画像をセット
            proc = subprocess.Popen(['xclip', '-selection', 'clipboard', '-t', 'image/png', '-i'], stdin=subprocess.PIPE)
            proc.communicate(png_data)
            messagebox.showinfo("完了", "画像をクリップボードにコピーしました。Ctrl+Vで貼り付けできます。")
        except Exception as e:
            messagebox.showerror("エラー", f"クリップボードへのコピーに失敗しました: {e}")

if __name__ == "__main__":
    ScreenshotClipboardApp()
