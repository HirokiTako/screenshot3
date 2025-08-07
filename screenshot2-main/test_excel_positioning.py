#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel位置ベース計算のテストスクリプト
F1/F4の縦位置計算とF2の横位置計算の精度を検証
"""

# テスト用の擬似Excel環境
class MockCell:
    def __init__(self, row, col, row_height=15, col_width=64):
        self.row = row
        self.col = col
        self.Top = (row - 1) * row_height
        self.Left = (col - 1) * col_width
        self.Height = row_height
        self.Width = col_width

class MockWorksheet:
    def __init__(self, row_height=15, col_width=64):
        self.row_height = row_height
        self.col_width = col_width
        
    def Cells(self, row, col):
        return MockCell(row, col, self.row_height, self.col_width)

# F1/F4の縦位置計算をテスト
def test_f1_vertical_positioning():
    print("=== F1/F4縦位置計算テスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    current_row = 5
    last_f1_image_height = 120  # 120pxの画像
    row_spacing = 1
    
    print(f"テスト条件:")
    print(f"  現在行: {current_row}")
    print(f"  前画像高さ: {last_f1_image_height}px")
    print(f"  行間隔: {row_spacing}")
    print(f"  Excel行高: {worksheet.row_height}px")
    
    # アプローチ1: 安全な行高計算
    excel_row_height = 20  # より小さい値で安全マージンを確保
    occupied_rows = max(1, int((last_f1_image_height + excel_row_height - 1) / excel_row_height))  # 切り上げ
    calculated_row = current_row + occupied_rows + row_spacing
    
    print(f"\nアプローチ1（安全計算）:")
    print(f"  占有行数: {occupied_rows}行")
    print(f"  計算行: {current_row} + {occupied_rows} + {row_spacing} = {calculated_row}")
    
    # アプローチ2: 実際のExcelセル位置を使用した計算
    try:
        # 前画像の開始セルの位置を取得
        start_cell = worksheet.Cells(current_row, 1)
        start_pos = start_cell.Top
        
        # 前画像の下端位置を計算
        image_bottom_pos = start_pos + last_f1_image_height
        
        print(f"\nアプローチ2（Excel位置ベース）:")
        print(f"  開始位置: {start_pos}px")
        print(f"  画像下端: {image_bottom_pos}px")
        
        # 画像の下端より下のセルを探す
        search_row = current_row + 1
        found_row = None
        while search_row <= calculated_row + 10:  # 計算値+余裕分まで検索
            test_cell = worksheet.Cells(search_row, 1)
            print(f"  行{search_row}: Top={test_cell.Top}px", end="")
            if test_cell.Top >= image_bottom_pos:
                # 画像の下端を超えたセルが見つかった
                found_row = search_row + row_spacing - 1
                print(f" → 画像下端を超えた！間隔後行{found_row}")
                break
            else:
                print()
            search_row += 1
        
        if found_row:
            print(f"  最終結果: 行{found_row}")
        else:
            print(f"  見つからず、計算ベース: 行{calculated_row}")
            
    except Exception as e:
        print(f"Excel操作エラー: {e}")

# F2の横位置計算をテスト
def test_f2_horizontal_positioning():
    print("\n=== F2横位置計算テスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    last_image_col = 1  # A列
    last_image_width = 200  # 200pxの画像
    col_spacing = 1
    
    print(f"テスト条件:")
    print(f"  前画像列: {last_image_col}")
    print(f"  前画像幅: {last_image_width}px")
    print(f"  列間隔: {col_spacing}")
    print(f"  Excel列幅: {worksheet.col_width}px")
    
    # アプローチ1: 安全な列幅計算
    excel_col_width = 50  # より小さい値で安全マージンを確保
    occupied_cols = max(1, int((last_image_width + excel_col_width - 1) / excel_col_width))  # 切り上げ
    calculated_col = last_image_col + occupied_cols + col_spacing
    
    print(f"\nアプローチ1（安全計算）:")
    print(f"  占有列数: {occupied_cols}列")
    print(f"  計算列: {last_image_col} + {occupied_cols} + {col_spacing} = {calculated_col}")
    
    # アプローチ2: 実際のExcelセル位置を使用した計算
    try:
        # 前画像の開始セルの位置を取得
        start_cell = worksheet.Cells(1, last_image_col)
        start_pos = start_cell.Left
        
        # 前画像の右端位置を計算
        image_right_pos = start_pos + last_image_width
        
        print(f"\nアプローチ2（Excel位置ベース）:")
        print(f"  開始位置: {start_pos}px")
        print(f"  画像右端: {image_right_pos}px")
        
        # 画像の右端より右のセルを探す
        search_col = last_image_col + 1
        found_col = None
        while search_col <= calculated_col + 10:  # 計算値+余裕分まで検索
            test_cell = worksheet.Cells(1, search_col)
            print(f"  列{search_col}: Left={test_cell.Left}px", end="")
            if test_cell.Left >= image_right_pos:
                # 画像の右端を超えたセルが見つかった
                found_col = search_col + col_spacing - 1
                print(f" → 画像右端を超えた！間隔後列{found_col}")
                break
            else:
                print()
            search_col += 1
        
        if found_col:
            print(f"  最終結果: 列{found_col}")
        else:
            print(f"  見つからず、計算ベース: 列{calculated_col}")
            
    except Exception as e:
        print(f"Excel操作エラー: {e}")

def test_complex_sequence():
    print("\n=== 複雑な操作シーケンステスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    
    # シナリオ: F1 → F2 → F2 → F1 → F2
    current_row = 1
    current_col = 1
    row_spacing = 1
    col_spacing = 1
    
    operations = [
        ("F1", 100, 80),   # 100x80の画像をA1に
        ("F2", 150, 60),   # 150x60の画像を右側に
        ("F2", 120, 90),   # 120x90の画像をさらに右側に
        ("F1", 200, 120),  # 200x120の画像を新しい行に
        ("F2", 80, 100),   # 80x100の画像を右側に
    ]
    
    last_image_width = 0
    last_image_col = 1
    last_f1_image_height = 0
    
    print(f"初期状態: 行{current_row}, 列{current_col}")
    
    for i, (op, width, height) in enumerate(operations):
        print(f"\n--- 操作{i+1}: {op} ({width}x{height}) ---")
        
        if op == "F1":
            # F1の縦位置計算
            if last_f1_image_height > 0:
                # Excel位置ベース計算（簡略版）
                start_cell = worksheet.Cells(current_row, 1)
                start_pos = start_cell.Top
                image_bottom_pos = start_pos + last_f1_image_height
                
                search_row = current_row + 1
                while search_row <= current_row + 20:
                    test_cell = worksheet.Cells(search_row, 1)
                    if test_cell.Top >= image_bottom_pos:
                        current_row = search_row + row_spacing - 1
                        break
                    search_row += 1
            
            paste_row = current_row
            paste_col = 1
            current_col = 1
            
            last_image_width = width
            last_image_col = 1
            last_f1_image_height = height
            
            print(f"  F1貼り付け: 行{paste_row}, 列{paste_col}")
            
        elif op == "F2":
            # F2の横位置計算
            if last_image_width > 0:
                # Excel位置ベース計算（簡略版）
                start_cell = worksheet.Cells(current_row, last_image_col)
                start_pos = start_cell.Left
                image_right_pos = start_pos + last_image_width
                
                search_col = last_image_col + 1
                while search_col <= last_image_col + 20:
                    test_cell = worksheet.Cells(current_row, search_col)
                    if test_cell.Left >= image_right_pos:
                        current_col = search_col + col_spacing - 1
                        break
                    search_col += 1
            
            paste_row = current_row
            paste_col = current_col
            
            last_image_width = width
            last_image_col = paste_col
            
            print(f"  F2貼り付け: 行{paste_row}, 列{paste_col}")
        
        print(f"  更新後状態: 行{current_row}, 列{current_col}")
        print(f"  前画像情報: 幅{last_image_width}px, 列{last_image_col}, F1高さ{last_f1_image_height}px")

if __name__ == "__main__":
    test_f1_vertical_positioning()
    test_f2_horizontal_positioning()
    test_complex_sequence()
    print("\n=== テスト完了 ===")
