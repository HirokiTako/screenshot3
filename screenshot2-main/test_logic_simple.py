#!/usr/bin/env python3
"""
F1/F2の位置計算ロジックの単体テスト
mai        # 状態更新
        self.current_col = 1
        self.last_image_width = self.settings['image_width']  # F2での位置計算用
        self.last_image_col = 1
        self.last_f1_image_height = self.settings['image_height']  # 次回F1での行計算用
        self.last_operation = 'F1'
        
        print(f"貼り付け位置: 行{paste_row}, 列{paste_col}")
        print(f"更新後状態: 行={self.current_row}, 列={self.current_col}")
        print(f"画像情報: 幅={self.last_image_width}, 列={self.last_image_col}, F1高さ={self.last_f1_image_height}px")
        print(f"操作記録: {self.last_operation}")クを模倣して検証
"""

class MockScreenshotApp:
    def __init__(self):
        # 初期設定
        self.settings = {
            'top_margin': 4,
            'row_spacing': 3,
            'col_spacing': 4,
            'image_width': 1144,  # テスト用固定サイズ
            'image_height': 400
        }
        
        # 初期位置
        self.current_row = self.settings['top_margin']
        self.current_col = 1
        
        # 前回の画像情報
        self.last_image_width = 0
        self.last_image_col = 1
        
        # 最後に実行された操作
        self.last_operation = None
        
        # 前回のF1/F4画像の高さ
        self.last_f1_image_height = 0
        
        print(f"初期化完了: 行={self.current_row}, 列={self.current_col}")
    
    def simulate_f1(self):
        """F1操作をシミュレート"""
        print(f"\n=== F1実行 ===")
        print(f"実行前状態: 行={self.current_row}, 列={self.current_col}")
        print(f"前回操作: {self.last_operation}")
        print(f"前回画像情報: 幅={self.last_image_width}, 列={self.last_image_col}")
        
        # 前回F1/F4画像の下の行に移動
        if self.last_f1_image_height > 0:
            row_height = 15
            image_rows = max(1, int(self.last_f1_image_height / row_height))
            self.current_row += image_rows + self.settings['row_spacing']
            print(f"前回F1/F4画像(高さ{self.last_f1_image_height}px)の下の行に移動: 行{self.current_row}")
        
        # 貼り付け位置
        paste_row = self.current_row
        paste_col = 1
        
        # 状態更新
        self.current_col = 1
        self.last_image_width = self.settings['image_width']  # F2での位置計算用（F1画像の幅）
        self.last_image_col = 1  # F1はA列
        self.last_f1_image_height = self.settings['image_height']  # F1画像高さを記録
        self.last_operation = 'F1'
        
        print(f"貼り付け位置: 行{paste_row}, 列{paste_col}")
        print(f"更新後状態: 行={self.current_row}, 列={self.current_col}")
        print(f"画像情報更新: 幅={self.last_image_width}, 列={self.last_image_col}, F1高さ={self.last_f1_image_height}px")
        print(f"操作記録: {self.last_operation}")
        
        return paste_row, paste_col
    
    def simulate_f2(self):
        """F2操作をシミュレート"""
        print(f"\n=== F2実行 ===")
        print(f"実行前状態: 行={self.current_row}, 列={self.current_col}")
        print(f"前回操作: {self.last_operation}")
        print(f"前回画像情報: 幅={self.last_image_width}, 列={self.last_image_col}")
        
        # 貼り付け位置（行は絶対に変更しない）
        paste_row = self.current_row
        
        if self.last_image_width > 0:
            # 前の画像がある場合：その右側に配置（改良版計算）
            excel_col_width = 50  # より安全な値
            occupied_cols = max(1, int((self.last_image_width + excel_col_width - 1) / excel_col_width))  # 切り上げ
            paste_col = self.last_image_col + occupied_cols + self.settings['col_spacing']
            print(f"前画像ありのため右側に配置: 幅{self.last_image_width}px → 列{self.last_image_col} + {occupied_cols} + {self.settings['col_spacing']} = {paste_col}")
        else:
            # 前の画像がない場合：現在位置から間隔分右に移動
            paste_col = self.current_col + self.settings['col_spacing']
            print(f"前画像なしのため間隔分右に: 列{self.current_col} + {self.settings['col_spacing']} = {paste_col}")
        
        # 状態更新（行は変更しない）
        self.current_col = paste_col
        self.last_image_width = self.settings['image_width']
        self.last_image_col = paste_col
        self.last_operation = 'F2'
        
        print(f"貼り付け位置: 行{paste_row}, 列{paste_col}")
        print(f"更新後状態: 行={self.current_row}, 列={self.current_col}")
        print(f"画像情報更新: 幅={self.last_image_width}, 列={self.last_image_col}")
        print(f"操作記録: {self.last_operation}")
        
        return paste_row, paste_col

def test_f1_f2_sequence():
    """F1→F2のシーケンステスト"""
    print("=" * 60)
    print("F1→F2シーケンステスト")
    print("=" * 60)
    
    app = MockScreenshotApp()
    
    # 1. F1実行
    f1_row, f1_col = app.simulate_f1()
    
    # 2. F2実行（F1と同じ行に配置されるべき）
    f2_row, f2_col = app.simulate_f2()
    
    print(f"\n結果:")
    print(f"F1: 行{f1_row}, 列{f1_col}")
    print(f"F2: 行{f2_row}, 列{f2_col}")
    
    # 検証
    if f1_row == f2_row:
        print("✓ F1とF2が同じ行に配置されました")
    else:
        print("✗ F1とF2が異なる行に配置されています")
    
    if f1_col == 1 and f2_col > f1_col:
        print("✓ F1がA列、F2が右の列に正しく配置されました")
    else:
        print("✗ 列の配置に問題があります")

def test_f2_f1_sequence():
    """F2→F1のシーケンステスト"""
    print("\n" + "=" * 60)
    print("F2→F1シーケンステスト")
    print("=" * 60)
    
    app = MockScreenshotApp()
    
    # 1. F2実行
    f2_row, f2_col = app.simulate_f2()
    
    # 2. F1実行（F2と同じ行のA列に配置されるべき）
    f1_row, f1_col = app.simulate_f1()
    
    print(f"\n結果:")
    print(f"F2: 行{f2_row}, 列{f2_col}")
    print(f"F1: 行{f1_row}, 列{f1_col}")
    
    # 検証
    if f1_row == f2_row:
        print("✓ F2とF1が同じ行に配置されました")
    else:
        print("✗ F2とF1が異なる行に配置されています")
    
    if f1_col == 1 and f2_col > f1_col:
        print("✓ F1がA列、F2が右の列に正しく配置されました")
    else:
        print("✗ 列の配置に問題があります")

def test_complex_sequence():
    """複雑なシーケンステスト"""
    print("\n" + "=" * 60)
    print("複雑なシーケンステスト: F1→F2→F2→F1→F2→F1")
    print("=" * 60)
    
    app = MockScreenshotApp()
    results = []
    
    # シーケンス実行
    operations = ['F1', 'F2', 'F2', 'F1', 'F2', 'F1']
    for i, op in enumerate(operations, 1):
        if op == 'F1':
            row, col = app.simulate_f1()
        else:
            row, col = app.simulate_f2()
        
        results.append((op, row, col))
        print(f"\n{i}. {op}実行完了: 行{row}, 列{col}")
    
    print(f"\n" + "=" * 40)
    print("最終結果サマリー:")
    print("=" * 40)
    
    for i, (op, row, col) in enumerate(results, 1):
        print(f"{i}. {op}: 行{row}, 列{col}")
    
    # 期待結果と比較
    print(f"\n期待される配置:")
    print("1. F1: 行4, 列1  (初期位置)")
    print("2. F2: 行4, 列5  (1枚目と同じ行)")
    print("3. F2: 行4, 列26 (2枚目と同じ行)")
    print("4. F1: 行30, 列1 (新しい行のA列)")  # 4 + 26行占有 + 3行間隔
    print("5. F2: 行30, 列5 (4枚目と同じ行)")
    print("6. F1: 行56, 列1 (さらに新しい行のA列)")  # 30 + 26行占有 + 3行間隔

if __name__ == "__main__":
    test_f1_f2_sequence()
    test_f2_f1_sequence()
    test_complex_sequence()
