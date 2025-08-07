#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
異なる画像サイズでの位置計算検証スクリプト
様々な画像スケール（25%〜200%）とスクリーンショットサイズで
F1/F2/F4の位置計算精度を検証する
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

# 画像リサイズ処理（main.pyと同じロジック）
def resize_image_dimensions(original_width, original_height, image_scale):
    """画像をリサイズした後のサイズを計算"""
    # 基準幅を1144ピクセルとする（100%時）
    base_width = 1144
    scale = image_scale / 100
    target_width = int(base_width * scale)
    
    # アスペクト比を維持してリサイズ
    aspect_ratio = original_height / original_width
    target_height = int(target_width * aspect_ratio)
    
    return target_width, target_height

# F1/F4の縦位置計算
def calculate_f1_vertical_position(worksheet, current_row, last_f1_image_height, row_spacing):
    """F1/F4の縦位置を計算"""
    if last_f1_image_height <= 0:
        return current_row  # 前画像がない場合は現在行
    
    # アプローチ1: 安全な行高計算
    excel_row_height = 20  # より小さい値で安全マージンを確保
    occupied_rows = max(1, int((last_f1_image_height + excel_row_height - 1) / excel_row_height))  # 切り上げ
    calculated_row = current_row + occupied_rows + row_spacing
    
    # アプローチ2: 実際のExcelセル位置を使用した計算
    try:
        # 前画像の開始セルの位置を取得
        start_cell = worksheet.Cells(current_row, 1)
        start_pos = start_cell.Top
        
        # 前画像の下端位置を計算
        image_bottom_pos = start_pos + last_f1_image_height
        
        # 画像の下端より下のセルを探す
        search_row = current_row + 1
        while search_row <= calculated_row + 10:  # 計算値+余裕分まで検索
            test_cell = worksheet.Cells(search_row, 1)
            if test_cell.Top >= image_bottom_pos:
                # 画像の下端を超えたセルが見つかった
                final_row = search_row + row_spacing - 1
                return final_row, f"Excel位置ベース: 下端{image_bottom_pos:.1f}px → 行{search_row} → 間隔後行{final_row}"
            search_row += 1
        else:
            # 見つからない場合は従来の計算を使用
            return calculated_row, f"計算ベース: 高さ{last_f1_image_height}px → 占有行{occupied_rows} → 行{calculated_row}"
            
    except Exception as e:
        return calculated_row, f"計算ベース（エラー時）: {e}"

# F2の横位置計算
def calculate_f2_horizontal_position(worksheet, current_row, last_image_col, last_image_width, col_spacing):
    """F2の横位置を計算"""
    if last_image_width <= 0:
        return current_row + col_spacing, "前画像なし"
    
    # アプローチ1: 安全な列幅計算
    excel_col_width = 50  # より小さい値で安全マージンを確保
    occupied_cols = max(1, int((last_image_width + excel_col_width - 1) / excel_col_width))  # 切り上げ
    calculated_col = last_image_col + occupied_cols + col_spacing
    
    # アプローチ2: 実際のExcelセル位置を使用した計算
    try:
        # 前画像の開始セルの位置を取得
        start_cell = worksheet.Cells(current_row, last_image_col)
        start_pos = start_cell.Left
        
        # 前画像の右端位置を計算
        image_right_pos = start_pos + last_image_width
        
        # 画像の右端より右のセルを探す
        search_col = last_image_col + 1
        while search_col <= calculated_col + 5:  # 計算値+余裕分まで検索
            test_cell = worksheet.Cells(current_row, search_col)
            if test_cell.Left >= image_right_pos:
                # 画像の右端を超えたセルが見つかった
                final_col = search_col + col_spacing - 1
                return final_col, f"Excel位置ベース: 右端{image_right_pos:.1f}px → 列{search_col} → 間隔後列{final_col}"
            search_col += 1
        else:
            # 見つからない場合は従来の計算を使用
            return calculated_col, f"計算ベース: 幅{last_image_width}px → 占有列{occupied_cols} → 列{calculated_col}"
            
    except Exception as e:
        return calculated_col, f"計算ベース（エラー時）: {e}"

def test_different_image_scales():
    """異なる画像スケールでのテスト"""
    print("=== 異なる画像スケールでの位置計算テスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    
    # テスト用のスクリーンショットサイズ（フルHD）
    original_width = 1920
    original_height = 1080
    
    # 様々な画像スケール
    scales = [25, 50, 75, 100, 150, 200]
    
    print(f"元画像: {original_width}x{original_height}")
    print(f"Excel設定: 行高{worksheet.row_height}px, 列幅{worksheet.col_width}px")
    print()
    
    for scale in scales:
        print(f"--- 画像スケール {scale}% ---")
        
        # リサイズ後のサイズを計算
        resized_width, resized_height = resize_image_dimensions(original_width, original_height, scale)
        print(f"リサイズ後: {resized_width}x{resized_height}")
        
        # F1の縦位置計算（前画像がある場合）
        current_row = 5
        row_spacing = 1
        new_row, calc_method = calculate_f1_vertical_position(worksheet, current_row, resized_height, row_spacing)
        print(f"F1縦位置: 行{current_row} → 行{new_row} ({calc_method})")
        
        # F2の横位置計算
        last_image_col = 1
        col_spacing = 1
        new_col, calc_method = calculate_f2_horizontal_position(worksheet, current_row, last_image_col, resized_width, col_spacing)
        print(f"F2横位置: 列{last_image_col} → 列{new_col} ({calc_method})")
        
        print()

def test_different_screenshot_sizes():
    """異なるスクリーンショットサイズでのテスト"""
    print("=== 異なるスクリーンショットサイズでの位置計算テスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    
    # 様々なスクリーンショットサイズ
    screenshot_sizes = [
        (1366, 768, "HD"),
        (1920, 1080, "フルHD"),
        (2560, 1440, "WQHD"),
        (3840, 2160, "4K"),
        (800, 600, "小さい画面"),
        (5120, 2880, "5K"),
    ]
    
    # 固定スケール100%でテスト
    scale = 100
    
    print(f"画像スケール: {scale}%")
    print(f"Excel設定: 行高{worksheet.row_height}px, 列幅{worksheet.col_width}px")
    print()
    
    for original_width, original_height, screen_type in screenshot_sizes:
        print(f"--- {screen_type} ({original_width}x{original_height}) ---")
        
        # リサイズ後のサイズを計算
        resized_width, resized_height = resize_image_dimensions(original_width, original_height, scale)
        print(f"リサイズ後: {resized_width}x{resized_height}")
        
        # F1の縦位置計算
        current_row = 5
        row_spacing = 1
        new_row, calc_method = calculate_f1_vertical_position(worksheet, current_row, resized_height, row_spacing)
        print(f"F1縦位置: 行{current_row} → 行{new_row} ({calc_method})")
        
        # F2の横位置計算
        last_image_col = 1
        col_spacing = 1
        new_col, calc_method = calculate_f2_horizontal_position(worksheet, current_row, last_image_col, resized_width, col_spacing)
        print(f"F2横位置: 列{last_image_col} → 列{new_col} ({calc_method})")
        
        print()

def test_complex_mixed_scenarios():
    """複雑な混合シナリオでのテスト"""
    print("=== 複雑な混合シナリオテスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    
    # 異なる画像サイズと操作の組み合わせ
    scenarios = [
        {
            "name": "小さい画像での連続操作",
            "scale": 25,
            "operations": [
                ("F1", 1920, 1080),  # 小さくリサイズされた画像
                ("F2", 1920, 1080),
                ("F2", 1366, 768),
                ("F1", 800, 600),
            ]
        },
        {
            "name": "大きい画像での連続操作",
            "scale": 200,
            "operations": [
                ("F1", 1920, 1080),  # 大きくリサイズされた画像
                ("F2", 1366, 768),
                ("F1", 2560, 1440),
                ("F2", 1920, 1080),
            ]
        },
        {
            "name": "混合サイズでの連続操作",
            "scale": 100,
            "operations": [
                ("F1", 3840, 2160),  # 4K
                ("F2", 800, 600),    # 小さい
                ("F2", 2560, 1440),  # WQHD
                ("F1", 1920, 1080),  # フルHD
                ("F2", 1366, 768),   # HD
            ]
        }
    ]
    
    for scenario in scenarios:
        print(f"--- {scenario['name']} (スケール{scenario['scale']}%) ---")
        
        current_row = 1
        current_col = 1
        row_spacing = 1
        col_spacing = 1
        
        last_image_width = 0
        last_image_col = 1
        last_f1_image_height = 0
        
        print(f"初期状態: 行{current_row}, 列{current_col}")
        
        for i, (op, orig_width, orig_height) in enumerate(scenario['operations']):
            # 画像をリサイズ
            resized_width, resized_height = resize_image_dimensions(orig_width, orig_height, scenario['scale'])
            
            print(f"  操作{i+1}: {op} {orig_width}x{orig_height} → {resized_width}x{resized_height}")
            
            if op == "F1":
                # F1の位置計算
                if last_f1_image_height > 0:
                    new_row, calc_method = calculate_f1_vertical_position(worksheet, current_row, last_f1_image_height, row_spacing)
                    current_row = new_row
                
                paste_row = current_row
                paste_col = 1
                current_col = 1
                
                last_image_width = resized_width
                last_image_col = 1
                last_f1_image_height = resized_height
                
                print(f"    → 行{paste_row}, 列{paste_col} (状態更新: 行{current_row}, 列{current_col})")
                
            elif op == "F2":
                # F2の位置計算
                paste_row = current_row
                
                if last_image_width > 0:
                    new_col, calc_method = calculate_f2_horizontal_position(worksheet, current_row, last_image_col, last_image_width, col_spacing)
                    current_col = new_col
                else:
                    current_col += col_spacing
                
                paste_col = current_col
                
                last_image_width = resized_width
                last_image_col = paste_col
                
                print(f"    → 行{paste_row}, 列{paste_col} (状態更新: 行{current_row}, 列{current_col})")
        
        print(f"  最終状態: 行{current_row}, 列{current_col}")
        print(f"  画像情報: 幅{last_image_width}px, 列{last_image_col}, F1高さ{last_f1_image_height}px")
        print()

def test_edge_cases():
    """エッジケースのテスト"""
    print("=== エッジケーステスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    
    edge_cases = [
        {
            "name": "非常に小さい画像",
            "original": (100, 50),
            "scale": 25
        },
        {
            "name": "非常に大きい画像",
            "original": (7680, 4320),  # 8K
            "scale": 200
        },
        {
            "name": "極端に横長の画像",
            "original": (5120, 800),
            "scale": 100
        },
        {
            "name": "極端に縦長の画像",
            "original": (800, 4000),
            "scale": 100
        },
        {
            "name": "正方形の画像",
            "original": (1920, 1920),
            "scale": 100
        }
    ]
    
    for case in edge_cases:
        print(f"--- {case['name']} ---")
        
        orig_width, orig_height = case['original']
        scale = case['scale']
        
        resized_width, resized_height = resize_image_dimensions(orig_width, orig_height, scale)
        
        print(f"元画像: {orig_width}x{orig_height}")
        print(f"リサイズ後: {resized_width}x{resized_height} (スケール{scale}%)")
        
        # F1の位置計算
        current_row = 5
        row_spacing = 1
        new_row, calc_method = calculate_f1_vertical_position(worksheet, current_row, resized_height, row_spacing)
        print(f"F1縦位置: 行{current_row} → 行{new_row}")
        
        # F2の位置計算
        last_image_col = 1
        col_spacing = 1
        new_col, calc_method = calculate_f2_horizontal_position(worksheet, current_row, last_image_col, resized_width, col_spacing)
        print(f"F2横位置: 列{last_image_col} → 列{new_col}")
        
        # 占有領域の計算
        occupied_rows = max(1, int((resized_height + 20 - 1) / 20))
        occupied_cols = max(1, int((resized_width + 50 - 1) / 50))
        print(f"占有領域: {occupied_rows}行 x {occupied_cols}列")
        
        print()

def test_spacing_variations():
    """異なる間隔設定でのテスト"""
    print("=== 異なる間隔設定でのテスト ===")
    
    worksheet = MockWorksheet(row_height=15, col_width=64)
    
    # 固定画像サイズ
    resized_width, resized_height = resize_image_dimensions(1920, 1080, 100)
    
    # 様々な間隔設定
    spacing_configs = [
        (1, 1, "最小間隔"),
        (2, 2, "標準間隔"),
        (4, 4, "大きい間隔"),
        (1, 4, "行間隔小・列間隔大"),
        (4, 1, "行間隔大・列間隔小"),
    ]
    
    print(f"テスト画像: {resized_width}x{resized_height}")
    print()
    
    for row_spacing, col_spacing, description in spacing_configs:
        print(f"--- {description} (行間隔{row_spacing}, 列間隔{col_spacing}) ---")
        
        # F1の位置計算
        current_row = 5
        new_row, calc_method = calculate_f1_vertical_position(worksheet, current_row, resized_height, row_spacing)
        print(f"F1縦位置: 行{current_row} → 行{new_row} (間隔{row_spacing})")
        
        # F2の位置計算
        last_image_col = 1
        new_col, calc_method = calculate_f2_horizontal_position(worksheet, current_row, last_image_col, resized_width, col_spacing)
        print(f"F2横位置: 列{last_image_col} → 列{new_col} (間隔{col_spacing})")
        
        print()

if __name__ == "__main__":
    test_different_image_scales()
    test_different_screenshot_sizes()
    test_complex_mixed_scenarios()
    test_edge_cases()
    test_spacing_variations()
    print("=== 全テスト完了 ===")
