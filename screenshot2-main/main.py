import sys
import os
import tempfile
import time
from typing import Optional, Tuple
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import keyboard
import pyautogui
from PIL import Image, ImageGrab, ImageTk
import win32com.client as win32
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
import threading
import pythoncom


class ScreenshotApp:
    def __init__(self):
        self.settings = {
            'top_margin': 4,
            'row_spacing': 4,
            'col_spacing': 4,
            'image_scale': 100
        }
        self.excel_app = None
        self.workbook = None
        self.worksheet = None
        self.current_row = 1
        self.current_col = 1
        self.excel_file_path = None
        self.main_window = None
        self.is_new_file = True
        
        # 前回の画像情報を記録（F2での適切な配置のため）
        self.last_image_width = 0  # 前回画像の幅（F2位置計算用）
        self.last_image_col = 1    # 前回画像の列（F2位置計算用）
        
        # 最後に実行された操作を記録（行移動の判定用）
        self.last_operation = None  # 'F1', 'F2', 'F4' のいずれか
        
        # 前回のF1/F4画像の高さを記録（次回F1/F4での行計算用）
        self.last_f1_image_height = 0
        
        # デバッグモード（より詳細なログ出力）
        self.debug_mode = False
        
        # スクリーンショット選択用の変数
        self.selection_window = None
        self.start_x = 0
        self.start_y = 0
        self.end_x = 0
        self.end_y = 0
        self.is_selecting = False
        
        # アプリが起動したモニターを記録
        self.app_monitor = self.get_current_monitor()
        
    def get_current_monitor(self):
        """現在のモニター情報を取得"""
        try:
            import win32api
            import win32gui
            
            # 全モニター情報を取得
            monitors = win32api.EnumDisplayMonitors()
            
            # マウスカーソル位置を取得
            cursor_pos = win32gui.GetCursorPos()
            
            for monitor in monitors:
                monitor_info = win32api.GetMonitorInfo(monitor[0])
                rect = monitor_info['Monitor']
                if (rect[0] <= cursor_pos[0] < rect[2] and 
                    rect[1] <= cursor_pos[1] < rect[3]):
                    return {
                        'left': rect[0],
                        'top': rect[1],
                        'width': rect[2] - rect[0],
                        'height': rect[3] - rect[1]
                    }
        except:
            pass
        
        # デフォルトは画面全体
        screen_width, screen_height = pyautogui.size()
        return {
            'left': 0,
            'top': 0,
            'width': screen_width,
            'height': screen_height
        }
    
    def show_settings_dialog(self):
        """詳細設定画面を表示"""
        dialog = tk.Toplevel()
        dialog.title("詳細設定")
        dialog.geometry("400x450")
        dialog.resizable(False, False)
        dialog.grab_set()  # モーダルダイアログにする
        
        # 中央に配置
        dialog.transient()
        dialog.geometry("+%d+%d" % (dialog.winfo_screenwidth()//2 - 200,
                                  dialog.winfo_screenheight()//2 - 225))
        
        # ファイル選択フレーム
        file_frame = ttk.LabelFrame(dialog, text="Excelファイル", padding=10)
        file_frame.pack(fill="x", padx=10, pady=5)
        
        file_var = tk.StringVar(value="新規作成")
        ttk.Radiobutton(file_frame, text="新規作成", variable=file_var, 
                       value="新規作成").pack(anchor="w")
        ttk.Radiobutton(file_frame, text="既存ファイルを選択", variable=file_var, 
                       value="既存ファイル").pack(anchor="w")
        
        # 設定フレーム
        settings_frame = ttk.LabelFrame(dialog, text="貼り付け設定", padding=10)
        settings_frame.pack(fill="x", padx=10, pady=5)
        
        # 設定1: 最上部の行数
        ttk.Label(settings_frame, text="最上部の空き行数:").grid(row=0, column=0, sticky="w", pady=2)
        top_margin_var = tk.StringVar(value=str(self.settings['top_margin']))
        top_margin_combo = ttk.Combobox(settings_frame, textvariable=top_margin_var, 
                                       values=[str(i) for i in range(1, 10)], 
                                       state="readonly", width=10)
        top_margin_combo.grid(row=0, column=1, padx=(10, 0), pady=2)
        
        # 設定2: 行間隔
        ttk.Label(settings_frame, text="行間隔:").grid(row=1, column=0, sticky="w", pady=2)
        row_spacing_var = tk.StringVar(value=str(self.settings['row_spacing']))
        row_spacing_combo = ttk.Combobox(settings_frame, textvariable=row_spacing_var, 
                                        values=[str(i) for i in range(1, 10)], 
                                        state="readonly", width=10)
        row_spacing_combo.grid(row=1, column=1, padx=(10, 0), pady=2)
        
        # 設定3: 列間隔
        ttk.Label(settings_frame, text="列間隔:").grid(row=2, column=0, sticky="w", pady=2)
        col_spacing_var = tk.StringVar(value=str(self.settings['col_spacing']))
        col_spacing_combo = ttk.Combobox(settings_frame, textvariable=col_spacing_var, 
                                        values=[str(i) for i in range(1, 10)], 
                                        state="readonly", width=10)
        col_spacing_combo.grid(row=2, column=1, padx=(10, 0), pady=2)
        
        # 設定4: 画像サイズ
        ttk.Label(settings_frame, text="画像サイズ:").grid(row=3, column=0, sticky="w", pady=2)
        scale_var = tk.StringVar(value=f"{self.settings['image_scale']}%")
        scale_combo = ttk.Combobox(settings_frame, textvariable=scale_var, 
                                  values=["25%", "50%", "75%", "100%", "150%", "200%"], 
                                  state="readonly", width=10)
        scale_combo.grid(row=3, column=1, padx=(10, 0), pady=2)
        
        # ボタンフレーム
        button_frame = ttk.Frame(dialog)
        button_frame.pack(fill="x", padx=10, pady=10)
        
        def on_ok():
            try:
                # 設定値を更新
                self.settings['top_margin'] = int(top_margin_var.get())
                self.settings['row_spacing'] = int(row_spacing_var.get())
                self.settings['col_spacing'] = int(col_spacing_var.get())
                self.settings['image_scale'] = int(scale_var.get().replace('%', ''))
                
                # ファイル処理
                if file_var.get() == "新規作成":
                    self.is_new_file = True
                    self.excel_file_path = None
                else:
                    file_path = filedialog.askopenfilename(
                        title="Excelファイルを選択",
                        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
                    )
                    if not file_path:
                        return
                    
                    self.is_new_file = False
                    self.excel_file_path = file_path
                
                dialog.destroy()
                self.setup_excel()
                
            except Exception as e:
                messagebox.showerror("エラー", f"設定の保存に失敗しました: {str(e)}")
        
        def on_cancel():
            dialog.destroy()
            sys.exit()
        
        ttk.Button(button_frame, text="OK", command=on_ok).pack(side="right", padx=(5, 0))
        ttk.Button(button_frame, text="キャンセル", command=on_cancel).pack(side="right")
        
        dialog.wait_window()
    
    def setup_excel(self):
        """Excelを設定・起動"""
        try:
            # Excel アプリケーションを起動
            self.excel_app = win32.gencache.EnsureDispatch('Excel.Application')
            self.excel_app.Visible = True
            
            if self.is_new_file:
                # 新規ワークブック作成
                self.workbook = self.excel_app.Workbooks.Add()
                self.worksheet = self.workbook.ActiveSheet
            else:
                # 既存ファイルを開く
                try:
                    self.workbook = self.excel_app.Workbooks.Open(self.excel_file_path)
                    self.worksheet = self.workbook.Worksheets(1)  # 最初のシートを使用
                except Exception as e:
                    if "already open" in str(e).lower() or "使用中" in str(e):
                        messagebox.showwarning("警告", 
                                             "選択されたファイルは他のプロセスで使用中です。\n"
                                             "ファイルを閉じてから再試行してください。")
                        self.excel_app.Quit()
                        self.show_settings_dialog()
                        return
                    else:
                        raise e
            
            # 初期位置を設定
            self.current_row = self.settings['top_margin']
            self.current_col = 1
            
            # 前回の画像情報をリセット
            self.last_image_width = 0
            self.last_image_col = 1
            
            print(f"Excel初期化完了: 開始位置=行{self.current_row},列{self.current_col}")
            print(f"設定値: top_margin={self.settings['top_margin']}, row_spacing={self.settings['row_spacing']}, col_spacing={self.settings['col_spacing']}")
            
            # メインウィンドウを表示
            self.show_main_window()
            
        except Exception as e:
            messagebox.showerror("エラー", f"Excelの起動に失敗しました: {str(e)}")
            sys.exit()
    
    def show_main_window(self):
        """メインウィンドウ（ポップアップ）を表示"""
        self.main_window = tk.Tk()
        self.main_window.title("スクリーンショットアプリ")
        self.main_window.geometry("400x350")
        self.main_window.resizable(False, False)
        
        # 常に最前面
        self.main_window.attributes('-topmost', True)
        
        # ボタンフレーム
        button_frame = ttk.Frame(self.main_window, padding=10)
        button_frame.pack(fill="both", expand=True)
        
        ttk.Button(button_frame, text="全画面スクリーンショット [1]", 
                  command=self.take_fullscreen_screenshot).pack(fill="x", pady=2)
        ttk.Button(button_frame, text="右へ全画面スクリーンショット [2]", 
                  command=self.take_right_screenshot).pack(fill="x", pady=2)
        ttk.Button(button_frame, text="新しいシートへ [3]", 
                  command=self.create_new_sheet).pack(fill="x", pady=2)
        ttk.Button(button_frame, text="範囲選択スクリーンショット [4]", 
                  command=self.take_selection_screenshot).pack(fill="x", pady=2)
        ttk.Button(button_frame, text="右へ範囲選択スクリーンショット [5]", 
                  command=self.take_right_selection_screenshot).pack(fill="x", pady=2)
        
        # デバッグモードのチェックボックス
        self.debug_var = tk.BooleanVar(value=self.debug_mode)
        debug_checkbox = ttk.Checkbutton(button_frame, text="デバッグモード（詳細ログ出力）", 
                                      variable=self.debug_var, 
                                      command=self.toggle_debug_mode)
        debug_checkbox.pack(fill="x", pady=2)
        
        # ウィンドウが閉じられた時の処理
        self.main_window.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # ホットキーを設定
        self.setup_hotkeys()
        
        # メインループ開始
        self.main_window.mainloop()
    
    def setup_hotkeys(self):
        """ホットキーを設定"""
        def hotkey_thread():
            try:
                # ホットキーコールバック関数をメインスレッドで実行するためのラッパー
                def make_hotkey_callback(func):
                    def wrapper():
                        if self.main_window:
                            self.main_window.after(0, func)
                    return wrapper
                
                keyboard.add_hotkey('1', make_hotkey_callback(self.take_fullscreen_screenshot))
                keyboard.add_hotkey('2', make_hotkey_callback(self.take_right_screenshot))
                keyboard.add_hotkey('3', make_hotkey_callback(self.create_new_sheet))
                keyboard.add_hotkey('4', make_hotkey_callback(self.take_selection_screenshot))
                keyboard.add_hotkey('5', make_hotkey_callback(self.take_right_selection_screenshot))
                keyboard.wait()
            except Exception as e:
                print(f"ホットキー設定エラー: {e}")
                # メインスレッドでエラーダイアログを表示
                error_msg = str(e)
                if self.main_window:
                    self.main_window.after(0, lambda: messagebox.showwarning("警告", 
                        f"ホットキーの設定に失敗しました: {error_msg}\n\n"
                        "ボタンクリックでの操作は可能です。\n"
                        "管理者権限で実行するとホットキーが有効になる場合があります。"))
        
        # 別スレッドでホットキーを監視
        thread = threading.Thread(target=hotkey_thread, daemon=True)
        thread.start()
    
    def hide_main_window(self):
        """メインウィンドウを一時的に隠す"""
        if self.main_window:
            self.main_window.withdraw()
    
    def show_main_window_back(self):
        """メインウィンドウを再表示"""
        if self.main_window:
            self.main_window.deiconify()
            self.main_window.attributes('-topmost', True)
    
    def take_fullscreen_screenshot(self):
        """全画面スクリーンショットを撮影（1キー）"""
        def screenshot_main_thread():
            # COMオブジェクト初期化
            pythoncom.CoInitialize()
            
            try:
                self.hide_main_window()
                time.sleep(0.1)  # ウィンドウが隠れるまで少し待つ
                
                # アプリが起動したモニターのスクリーンショットを撮影
                monitor = self.app_monitor
                screenshot = pyautogui.screenshot(region=(
                    monitor['left'], monitor['top'], 
                    monitor['width'], monitor['height']
                ))
                
                # スクリーンショットの品質チェック
                if self.is_screenshot_valid(screenshot):
                    print(f"✓ スクリーンショット撮影成功: {screenshot.width}x{screenshot.height}")
                else:
                    error_msg = f"スクリーンショットが黒画面または無効です。サイズ: {screenshot.width}x{screenshot.height}"
                    print(f"✗ {error_msg}")
                    self.show_main_window_back()
                    messagebox.showerror("黒画面エラー", error_msg + "\n\n対処法:\n• ウィンドウを最小化してから再試行\n• 少し待ってから再試行\n• アプリを管理者権限で実行")
                    return
                
                self.show_main_window_back()
                
                # A列に貼り付け、次の行に移動
                self.paste_screenshot_to_excel(screenshot, move_to_next_row=True)
                
            except Exception as e:
                self.show_main_window_back()
                # メインスレッドでエラーダイアログを表示
                error_msg = str(e)
                messagebox.showerror("エラー", f"スクリーンショットの撮影に失敗しました: {error_msg}")
            finally:
                pythoncom.CoUninitialize()
        
        # メインスレッドで実行
        self.main_window.after(0, screenshot_main_thread)
    
    def take_right_screenshot(self):
        """右の列にスクリーンショットを貼り付け（2キー）"""
        def screenshot_main_thread():
            # COMオブジェクト初期化
            pythoncom.CoInitialize()
            
            try:
                self.hide_main_window()
                time.sleep(0.1)
                
                monitor = self.app_monitor
                screenshot = pyautogui.screenshot(region=(
                    monitor['left'], monitor['top'], 
                    monitor['width'], monitor['height']
                ))
                
                # スクリーンショットの品質チェック
                if self.is_screenshot_valid(screenshot):
                    print(f"✓ F2スクリーンショット撮影成功: {screenshot.width}x{screenshot.height}")
                else:
                    error_msg = f"F2スクリーンショットが黒画面または無効です。サイズ: {screenshot.width}x{screenshot.height}"
                    print(f"✗ {error_msg}")
                    self.show_main_window_back()
                    messagebox.showerror("黒画面エラー", error_msg + "\n\n対処法:\n• ウィンドウを最小化してから再試行\n• 少し待ってから再試行")
                    return
                
                self.show_main_window_back()
                
                # 右の列に貼り付け
                self.paste_screenshot_to_excel(screenshot, move_to_right=True)
                
            except Exception as e:
                self.show_main_window_back()
                # メインスレッドでエラーダイアログを表示
                error_msg = str(e)
                messagebox.showerror("エラー", f"スクリーンショットの撮影に失敗しました: {error_msg}")
            finally:
                pythoncom.CoUninitialize()
        
        # メインスレッドで実行
        self.main_window.after(0, screenshot_main_thread)
    
    def create_new_sheet(self):
        """新しいシートを作成（3キー）"""
        def create_sheet_main_thread():
            # COMオブジェクト初期化
            pythoncom.CoInitialize()
            
            try:
                print(f"\n=== 新しいシート作成 ===")
                print(f"作成前状態: 行={self.current_row}, 列={self.current_col}")
                
                # 現在のアクティブシートの後ろに新しいシートを作成
                current_sheet = self.worksheet
                new_sheet = self.workbook.Worksheets.Add(After=current_sheet)
                new_sheet.Activate()
                self.worksheet = new_sheet
                
                # 位置をリセット
                self.current_row = self.settings['top_margin']
                self.current_col = 1
                
                # 前回の画像情報をリセット
                self.last_image_width = 0
                self.last_image_col = 1
                
                # 操作履歴をリセット
                self.last_operation = None
                
                # F1画像高さをリセット
                self.last_f1_image_height = 0
                
                print(f"新しいシート作成完了: 初期位置=行{self.current_row},列{self.current_col}")
                print(f"画像情報リセット: 幅={self.last_image_width}, 列={self.last_image_col}")
                print("=== シート作成完了 ===\n")
                
            except Exception as e:
                print(f"シート作成エラー: {str(e)}")
                # メインスレッドでエラーダイアログを表示
                error_msg = str(e)
                messagebox.showerror("エラー", f"新しいシートの作成に失敗しました: {error_msg}")
            finally:
                pythoncom.CoUninitialize()
        
        # メインスレッドで実行
        self.main_window.after(0, create_sheet_main_thread)
    
    def take_selection_screenshot(self):
        """範囲選択スクリーンショット（F4）"""
        try:
            self.hide_main_window()
            time.sleep(0.1)
            
            # 範囲選択UIを表示
            self.show_selection_overlay()
            
        except Exception as e:
            self.show_main_window_back()
            # メインスレッドでエラーダイアログを表示
            error_msg = str(e)
            self.main_window.after(0, lambda: messagebox.showerror("エラー", f"範囲選択スクリーンショットに失敗しました: {error_msg}"))
    
    def show_selection_overlay(self):
        """範囲選択用のオーバーレイを表示"""
        self.selection_window = tk.Toplevel()
        self.selection_window.attributes('-fullscreen', True)
        self.selection_window.attributes('-alpha', 0.3)
        self.selection_window.configure(bg='black')
        self.selection_window.attributes('-topmost', True)
        
        # キャンバスを作成
        canvas = tk.Canvas(self.selection_window, highlightthickness=0)
        canvas.pack(fill="both", expand=True)
        
        # マウスイベントをバインド
        self.is_selecting = False
        
        def start_selection(event):
            self.is_selecting = True
            self.start_x = event.x_root
            self.start_y = event.y_root
        
        def update_selection(event):
            if self.is_selecting:
                canvas.delete("selection")
                self.end_x = event.x_root
                self.end_y = event.y_root
                
                # 選択範囲を描画
                x1, y1 = min(self.start_x, self.end_x), min(self.start_y, self.end_y)
                x2, y2 = max(self.start_x, self.end_x), max(self.start_y, self.end_y)
                
                canvas.create_rectangle(
                    x1 - self.selection_window.winfo_rootx(),
                    y1 - self.selection_window.winfo_rooty(),
                    x2 - self.selection_window.winfo_rootx(),
                    y2 - self.selection_window.winfo_rooty(),
                    outline='red', width=2, tags="selection"
                )
        
        def end_selection(event):
            if self.is_selecting:
                self.is_selecting = False
                self.end_x = event.x_root
                self.end_y = event.y_root
                
                # 選択範囲のスクリーンショットを撮影
                self.capture_selected_area()
        
        def cancel_selection(event):
            self.selection_window.destroy()
            self.show_main_window_back()
        
        canvas.bind("<Button-1>", start_selection)
        canvas.bind("<B1-Motion>", update_selection)
        canvas.bind("<ButtonRelease-1>", end_selection)
        canvas.bind("<Escape>", cancel_selection)
        canvas.focus_set()
    
    def capture_selected_area(self):
        """選択された範囲のスクリーンショットを撮影"""
        def capture_main_thread():
            # COMオブジェクト初期化
            pythoncom.CoInitialize()
            
            try:
                # 選択ウィンドウを閉じる
                self.selection_window.destroy()
                time.sleep(0.1)
                
                # 選択範囲を正規化
                x1, y1 = min(self.start_x, self.end_x), min(self.start_y, self.end_y)
                x2, y2 = max(self.start_x, self.end_x), max(self.start_y, self.end_y)
                
                # 範囲が十分な大きさかチェック
                if abs(x2 - x1) < 10 or abs(y2 - y1) < 10:
                    self.show_main_window_back()
                    return
                
                # スクリーンショットを撮影
                screenshot = pyautogui.screenshot(region=(x1, y1, x2 - x1, y2 - y1))
                
                # スクリーンショットの品質チェック
                if self.is_screenshot_valid(screenshot):
                    print(f"✓ 範囲選択スクリーンショット撮影成功: {screenshot.width}x{screenshot.height}")
                else:
                    error_msg = f"範囲選択スクリーンショットが黒画面または無効です。サイズ: {screenshot.width}x{screenshot.height}"
                    print(f"✗ {error_msg}")
                    self.show_main_window_back()
                    messagebox.showerror("黒画面エラー", error_msg + "\n\n対処法:\n• 選択範囲を再度指定\n• ウィンドウを最小化してから再試行")
                    return
                
                self.show_main_window_back()
                
                # A列に貼り付け、次の行に移動
                self.paste_screenshot_to_excel(screenshot, move_to_next_row=True)
                
            except Exception as e:
                self.show_main_window_back()
                # メインスレッドでエラーダイアログを表示
                error_msg = str(e)
                messagebox.showerror("エラー", f"選択範囲のスクリーンショット撮影に失敗しました: {error_msg}")
            finally:
                pythoncom.CoUninitialize()
        
        # メインスレッドで実行
        self.main_window.after(0, capture_main_thread)
    
    def take_right_selection_screenshot(self):
        """右の列に範囲選択スクリーンショットを貼り付け（5キー）"""
        try:
            self.hide_main_window()
            time.sleep(0.1)
            
            # 範囲選択UIを表示（F4と同じ）
            self.show_selection_overlay_for_right()
            
        except Exception as e:
            self.show_main_window_back()
            # メインスレッドでエラーダイアログを表示
            error_msg = str(e)
            self.main_window.after(0, lambda: messagebox.showerror("エラー", f"右側範囲選択スクリーンショットに失敗しました: {error_msg}"))
    
    def show_selection_overlay_for_right(self):
        """右の列用の範囲選択オーバーレイを表示"""
        self.selection_window = tk.Toplevel()
        self.selection_window.attributes('-fullscreen', True)
        self.selection_window.attributes('-alpha', 0.3)
        self.selection_window.configure(bg='black')
        self.selection_window.attributes('-topmost', True)
        
        # キャンバスを作成
        canvas = tk.Canvas(self.selection_window, highlightthickness=0)
        canvas.pack(fill="both", expand=True)
        
        # マウスイベントをバインド
        self.is_selecting = False
        
        def start_selection(event):
            self.is_selecting = True
            self.start_x = event.x_root
            self.start_y = event.y_root
        
        def update_selection(event):
            if self.is_selecting:
                canvas.delete("selection")
                self.end_x = event.x_root
                self.end_y = event.y_root
                
                # 選択範囲を描画
                x1, y1 = min(self.start_x, self.end_x), min(self.start_y, self.end_y)
                x2, y2 = max(self.start_x, self.end_x), max(self.start_y, self.end_y)
                
                canvas.create_rectangle(
                    x1 - self.selection_window.winfo_rootx(),
                    y1 - self.selection_window.winfo_rooty(),
                    x2 - self.selection_window.winfo_rootx(),
                    y2 - self.selection_window.winfo_rooty(),
                    outline='red', width=2, tags="selection"
                )
        
        def end_selection(event):
            if self.is_selecting:
                self.is_selecting = False
                self.end_x = event.x_root
                self.end_y = event.y_root
                
                # 選択範囲のスクリーンショットを撮影（右の列に配置）
                self.capture_selected_area_for_right()
        
        def cancel_selection(event):
            self.selection_window.destroy()
            self.show_main_window_back()
        
        canvas.bind("<Button-1>", start_selection)
        canvas.bind("<B1-Motion>", update_selection)
        canvas.bind("<ButtonRelease-1>", end_selection)
        canvas.bind("<Escape>", cancel_selection)
        canvas.focus_set()
    
    def capture_selected_area_for_right(self):
        """選択された範囲のスクリーンショットを撮影（右の列に配置）"""
        def capture_main_thread():
            # COMオブジェクト初期化
            pythoncom.CoInitialize()
            
            try:
                # 選択ウィンドウを閉じる
                self.selection_window.destroy()
                time.sleep(0.1)
                
                # 選択範囲を正規化
                x1, y1 = min(self.start_x, self.end_x), min(self.start_y, self.end_y)
                x2, y2 = max(self.start_x, self.end_x), max(self.start_y, self.end_y)
                
                # 範囲が十分な大きさかチェック
                if abs(x2 - x1) < 10 or abs(y2 - y1) < 10:
                    self.show_main_window_back()
                    return
                
                # スクリーンショットを撮影
                screenshot = pyautogui.screenshot(region=(x1, y1, x2 - x1, y2 - y1))
                
                # スクリーンショットの品質チェック
                if self.is_screenshot_valid(screenshot):
                    print(f"✓ 右側範囲選択スクリーンショット撮影成功: {screenshot.width}x{screenshot.height}")
                else:
                    error_msg = f"右側範囲選択スクリーンショットが黒画面または無効です。サイズ: {screenshot.width}x{screenshot.height}"
                    print(f"✗ {error_msg}")
                    self.show_main_window_back()
                    messagebox.showerror("黒画面エラー", error_msg + "\n\n対処法:\n• 選択範囲を再度指定\n• ウィンドウを最小化してから再試行")
                    return
                
                self.show_main_window_back()
                
                # 右の列に貼り付け（F2と同じロジック）
                self.paste_screenshot_to_excel(screenshot, move_to_right=True)
                
            except Exception as e:
                self.show_main_window_back()
                # メインスレッドでエラーダイアログを表示
                error_msg = str(e)
                messagebox.showerror("エラー", f"右側選択範囲のスクリーンショット撮影に失敗しました: {error_msg}")
            finally:
                pythoncom.CoUninitialize()
        
        # メインスレッドで実行
        self.main_window.after(0, capture_main_thread)
    
    def paste_screenshot_to_excel(self, screenshot: Image, move_to_next_row=False, move_to_right=False):
        """スクリーンショットをExcelに貼り付け"""
        try:
            # デバッグ用：現在の状態を出力
            print(f"\n=== 貼り付け処理開始 ===")
            print(f"処理前状態: 行={self.current_row}, 列={self.current_col}")
            print(f"前回画像情報: 幅={self.last_image_width}, 列={self.last_image_col}")
            print(f"フラグ: move_to_next_row={move_to_next_row}, move_to_right={move_to_right}")
            
            # 画像をリサイズ
            resized_image = self.resize_image(screenshot)
            print(f"リサイズ後画像: 幅={resized_image.width}, 高さ={resized_image.height}")
            
            # 一時ファイルに保存
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
            resized_image.save(temp_file.name, 'PNG')
            temp_file.close()
            
            # 一時ファイルのサイズチェック
            file_size = os.path.getsize(temp_file.name)
            if file_size < 1000:  # 1KB未満の場合は問題がある可能性
                error_msg = f"保存された画像ファイルが小さすぎます: {file_size} bytes"
                print(f"✗ {error_msg}")
                os.unlink(temp_file.name)  # 一時ファイル削除
                self.main_window.after(0, lambda: messagebox.showerror("画像保存エラー", error_msg + "\n\n画像の撮影に問題がある可能性があります。"))
                return
            
            print(f"✓ 一時ファイル保存成功: {temp_file.name} ({file_size} bytes)")
            
            # 貼り付け位置を決定
            paste_row = self.current_row
            paste_col = self.current_col
            
            if move_to_next_row:
                # F1またはF4の場合：前回F1/F4画像の下の行に移動
                if self.last_f1_image_height > 0:
                    # 前回F1/F4画像がある場合：その下の行に移動
                    # アプローチ1: 安全な行高計算
                    excel_row_height = 20  # より小さい値で安全マージンを確保
                    occupied_rows = max(1, int((self.last_f1_image_height + excel_row_height - 1) / excel_row_height))  # 切り上げ
                    calculated_row = self.current_row + occupied_rows + self.settings['row_spacing']
                    
                    # アプローチ2: 実際のExcelセル高さを使用した計算（より正確）
                    try:
                        # 前画像の開始セルの位置を取得
                        start_cell = self.worksheet.Cells(self.current_row, 1)
                        start_pos = start_cell.Top
                        
                        # 前画像の下端位置を計算
                        image_bottom_pos = start_pos + self.last_f1_image_height
                        
                        # 画像の下端より下のセルを探す
                        search_row = self.current_row + 1
                        while search_row <= calculated_row + 10:  # 計算値+余裕分まで検索
                            test_cell = self.worksheet.Cells(search_row, 1)
                            if test_cell.Top >= image_bottom_pos:
                                # 画像の下端を超えたセルが見つかった
                                self.current_row = search_row + self.settings['row_spacing'] - 1
                                print(f"F1/F4処理（Excel位置ベース）: 前画像下端{image_bottom_pos:.1f} → 行{search_row} → 間隔後行{self.current_row}")
                                break
                            search_row += 1
                        else:
                            # 見つからない場合は従来の計算を使用
                            self.current_row = calculated_row
                            print(f"F1/F4処理（計算ベース）: 前画像高さ{self.last_f1_image_height}px → 占有行{occupied_rows}")
                            print(f"計算: 前画像行{self.current_row} + 占有行{occupied_rows} + 間隔{self.settings['row_spacing']} = 行{self.current_row}")
                            
                    except Exception as e:
                        # Excel操作でエラーが発生した場合は従来の計算を使用
                        self.current_row = calculated_row
                        print(f"F1/F4処理（計算ベース・フォールバック）: Excel位置計算エラー {e}")
                        print(f"前画像高さ{self.last_f1_image_height}px → 占有行{occupied_rows}")
                        print(f"計算: 前画像行 + 占有行{occupied_rows} + 間隔{self.settings['row_spacing']} = 行{self.current_row}")
                
                paste_row = self.current_row
                paste_col = 1
                print(f"F1/F4処理: A列({paste_col})、行{paste_row}に配置")
                
                # 現在の列位置を1（A列）に更新
                self.current_col = 1
                
                # F1/F4画像情報を記録（F2での位置計算とF1での行計算に使用）
                self.last_image_width = resized_image.width  # F2での位置計算用
                self.last_image_col = 1  # A列
                self.last_f1_image_height = resized_image.height  # 次回F1での行計算用
                
                # 操作を記録
                self.last_operation = 'F1'  # F4も同じ扱い
                
                print(f"F1/F4完了: 現在位置=行{self.current_row},列{self.current_col}, 画像情報(幅={self.last_image_width},列={self.last_image_col},高さ={self.last_f1_image_height})")
                
            elif move_to_right:
                # F2の場合：同じ行の右の列に貼り付け
                paste_row = self.current_row  # 行は絶対に変更しない
                
                if self.last_image_width > 0:
                    # 前の画像がある場合：その右側に配置
                    # アプローチ1: 安全な列幅計算
                    excel_col_width = 50  # より小さい値で安全マージンを確保
                    occupied_cols = max(1, int((self.last_image_width + excel_col_width - 1) / excel_col_width))  # 切り上げ
                    calculated_col = self.last_image_col + occupied_cols + self.settings['col_spacing']
                    
                    # アプローチ2: 実際のExcelセル幅を使用した計算（より正確）
                    try:
                        # 前画像の開始セルの位置を取得
                        start_cell = self.worksheet.Cells(self.current_row, self.last_image_col)
                        start_pos = start_cell.Left
                        
                        # 前画像の右端位置を計算
                        image_right_pos = start_pos + self.last_image_width
                        
                        # 画像の右端より右のセルを探す
                        search_col = self.last_image_col + 1
                        while search_col <= calculated_col + 5:  # 計算値+余裕分まで検索
                            test_cell = self.worksheet.Cells(self.current_row, search_col)
                            if test_cell.Left >= image_right_pos:
                                # 画像の右端を超えたセルが見つかった
                                paste_col = search_col + self.settings['col_spacing'] - 1
                                print(f"F2処理（Excel位置ベース）: 前画像右端{image_right_pos:.1f} → 列{search_col} → 間隔後列{paste_col}")
                                break
                            search_col += 1
                        else:
                            # 見つからない場合は従来の計算を使用
                            paste_col = calculated_col
                            print(f"F2処理（計算ベース）: 前画像幅{self.last_image_width}px → 占有列{occupied_cols}")
                            print(f"計算: 前画像列{self.last_image_col} + 占有列{occupied_cols} + 間隔{self.settings['col_spacing']} = 列{paste_col}")
                            
                    except Exception as e:
                        # Excel操作でエラーが発生した場合は従来の計算を使用
                        paste_col = calculated_col
                        print(f"F2処理（計算ベース・フォールバック）: Excel位置計算エラー {e}")
                        print(f"前画像幅{self.last_image_width}px → 占有列{occupied_cols}")
                        print(f"計算: 前画像列{self.last_image_col} + 占有列{occupied_cols} + 間隔{self.settings['col_spacing']} = 列{paste_col}")
                else:
                    # 前の画像がない場合：現在位置から間隔分右に移動
                    paste_col = self.current_col + self.settings['col_spacing']
                    
                    print(f"F2処理（前画像なし）: 現在列{self.current_col} + 間隔{self.settings['col_spacing']} = 列{paste_col}")
                
                # 状態を更新（行は変更しない、列のみ更新）
                self.current_col = paste_col
                
                # 画像情報を更新
                self.last_image_width = resized_image.width
                self.last_image_col = paste_col
                
                # 操作を記録
                self.last_operation = 'F2'
                
                print(f"F2完了: 位置=行{self.current_row},列={self.current_col}, 画像情報更新(幅={self.last_image_width},列={self.last_image_col})")
            
            else:
                # 通常の貼り付け（位置変更なし）
                print(f"通常貼り付け: 行{paste_row}, 列{paste_col}")
            
            print(f"最終貼り付け位置: 行={paste_row}, 列={paste_col}")
            
            # セルを選択
            cell = self.worksheet.Cells(paste_row, paste_col)
            cell.Select()
            
            # 画像を挿入
            shapes = self.worksheet.Shapes
            picture = shapes.AddPicture(
                temp_file.name,
                False,  # LinkToFile
                True,   # SaveWithDocument
                cell.Left,
                cell.Top,
                resized_image.width,
                resized_image.height
            )
            
            print(f"画像挿入完了: セル({paste_row},{paste_col})")
            print(f"処理後状態: 行={self.current_row}, 列={self.current_col}")
            print(f"画像情報: 幅={self.last_image_width}, 列={self.last_image_col}")
            print("=== 貼り付け処理完了 ===\n")
            
            # 一時ファイルを削除
            os.unlink(temp_file.name)
            
        except Exception as e:
            print(f"エラー発生: {str(e)}")
            # メインスレッドでエラーダイアログを表示
            error_msg = str(e)
            self.main_window.after(0, lambda: messagebox.showerror("エラー", f"Excelへの貼り付けに失敗しました: {error_msg}"))
    
    def resize_image(self, image: Image) -> Image:
        """画像をリサイズ"""
        # 基準幅を832ピクセルとする（ExcelのA列からM列の幅、100%時）
        base_width = 832
        scale = self.settings['image_scale'] / 100
        target_width = int(base_width * scale)
        
        # アスペクト比を維持してリサイズ
        aspect_ratio = image.height / image.width
        target_height = int(target_width * aspect_ratio)
        
        print(f"画像リサイズ: {image.width}x{image.height} → {target_width}x{target_height} (スケール{self.settings['image_scale']}%)")
        
        return image.resize((target_width, target_height), Image.Resampling.LANCZOS)
    
    def on_closing(self):
        """アプリ終了時の処理"""
        try:
            # ホットキーを無効化
            keyboard.unhook_all()
            
            # Excelアプリケーションの参照を削除（ファイルは開いたまま）
            if self.excel_app:
                # アプリケーションを閉じずに参照だけ削除
                self.excel_app = None
            
        except:
            pass
        
        # メインウィンドウを閉じる
        if self.main_window:
            self.main_window.destroy()
        
        sys.exit()
    
    def run(self):
        """アプリケーションを実行"""
        self.show_settings_dialog()

    def is_screenshot_valid(self, screenshot):
        """スクリーンショットが有効（黒画面でない）かチェック"""
        try:
            # 画像サイズチェック
            if screenshot.width < 50 or screenshot.height < 50:
                print(f"✗ 画像サイズが小さすぎます: {screenshot.width}x{screenshot.height}")
                return False
            
            # 画像データを配列に変換してピクセル値を解析
            import numpy as np
            image_array = np.array(screenshot)
            
            # グレースケールに変換
            if len(image_array.shape) == 3:
                gray = np.mean(image_array, axis=2)
            else:
                gray = image_array
            
            # 統計情報を計算
            mean_brightness = np.mean(gray)
            std_brightness = np.std(gray)
            min_brightness = np.min(gray)
            max_brightness = np.max(gray)
            
            print(f"画像統計: 平均輝度={mean_brightness:.1f}, 標準偏差={std_brightness:.1f}, 最小={min_brightness}, 最大={max_brightness}")
            
            # 黒画面の判定条件
            # 1. 平均輝度が非常に低い (< 10)
            # 2. 標準偏差が非常に小さい (< 5) = ほとんど変化がない
            # 3. 最大輝度が低い (< 30) = 明るい部分がない
            
            if mean_brightness < 10:
                print(f"✗ 平均輝度が低すぎます: {mean_brightness:.1f}")
                return False
                
            if std_brightness < 5:
                print(f"✗ 画像の変化が少なすぎます（単色画像の可能性）: {std_brightness:.1f}")
                return False
                
            if max_brightness < 30:
                print(f"✗ 最大輝度が低すぎます: {max_brightness}")
                return False
            
            # 画像の一部が完全に黒でないかチェック
            black_pixel_ratio = np.sum(gray < 5) / gray.size
            if black_pixel_ratio > 0.8:
                print(f"✗ 黒ピクセルの割合が高すぎます: {black_pixel_ratio:.1%}")
                return False
            
            print(f"✓ 画像品質チェック合格 (黒ピクセル割合: {black_pixel_ratio:.1%})")
            return True
            
        except ImportError:
            # numpyがない場合は簡易チェック
            print("⚠️ numpy未インストール、簡易チェックモードで実行")
            return self.is_screenshot_valid_simple(screenshot)
        except Exception as e:
            print(f"⚠️ 画像品質チェックでエラー: {e}")
            # エラー時は有効として扱う（偽陽性を避ける）
            return True
    
    def is_screenshot_valid_simple(self, screenshot):
        """numpy不要の簡易画像品質チェック"""
        try:
            # 画像の4隅と中央の5点をサンプリング
            width, height = screenshot.size
            sample_points = [
                (0, 0),  # 左上
                (width-1, 0),  # 右上
                (0, height-1),  # 左下
                (width-1, height-1),  # 右下
                (width//2, height//2)  # 中央
            ]
            
            brightness_values = []
            for x, y in sample_points:
                pixel = screenshot.getpixel((x, y))
                if isinstance(pixel, tuple):
                    # RGB値の平均
                    brightness = sum(pixel) / len(pixel)
                else:
                    brightness = pixel
                brightness_values.append(brightness)
            
            avg_brightness = sum(brightness_values) / len(brightness_values)
            max_brightness = max(brightness_values)
            min_brightness = min(brightness_values)
            
            print(f"簡易統計: 平均輝度={avg_brightness:.1f}, 最小={min_brightness:.1f}, 最大={max_brightness:.1f}")
            
            # 簡易判定
            if avg_brightness < 15:
                print(f"✗ 簡易チェック: 平均輝度が低すぎます: {avg_brightness:.1f}")
                return False
                
            if max_brightness < 50:
                print(f"✗ 簡易チェック: 最大輝度が低すぎます: {max_brightness:.1f}")
                return False
            
            print(f"✓ 簡易画像品質チェック合格")
            return True
            
        except Exception as e:
            print(f"⚠️ 簡易画像品質チェックでエラー: {e}")
            return True
    
    def toggle_debug_mode(self):
        """デバッグモードの切り替え"""
        self.debug_mode = self.debug_var.get()
        status = "ON" if self.debug_mode else "OFF"
        print(f"デバッグモード: {status}")
        if self.debug_mode:
            print("詳細ログを出力します")


if __name__ == "__main__":
    app = ScreenshotApp()
    app.run()
