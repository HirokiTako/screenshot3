"""
F1とF2の相互作用テスト
具体的な位置計算を詳細に検証します
"""

class MockScreenshotApp:
    """テスト用のモックアプリケーション"""
    
    def __init__(self):
        self.settings = {
            'top_margin': 4,
            'row_spacing': 4,
            'col_spacing': 4,
            'image_scale': 100
        }
        self.current_row = 4
        self.current_col = 1
        self.last_image_width = 0
        self.last_image_col = 1
    
    def simulate_f1_action(self, image_width=1144, image_height=800):
        """F1キー（全画面スクリーンショット）をシミュレート"""
        print(f"  F1実行前: 現在位置=行{self.current_row},列{self.current_col}")
        print(f"  F1実行前: 前回画像=幅{self.last_image_width},列{self.last_image_col}")
        
        # 現在の行のA列に貼り付け
        paste_row = self.current_row
        paste_col = 1
        
        # 次回用の行位置を計算
        row_height = 15
        image_rows = max(1, int(image_height / row_height))
        next_row = self.current_row + image_rows + self.settings['row_spacing']
        
        # 状態を更新
        self.current_row = next_row
        self.current_col = 1
        
        # 前回画像情報をリセット
        self.last_image_width = 0
        self.last_image_col = 1
        
        print(f"  F1実行: 貼り付け位置=行{paste_row},列{paste_col}")
        print(f"  F1実行後: 次回位置=行{self.current_row},列{self.current_col}")
        print(f"  F1実行後: 画像情報リセット=幅{self.last_image_width},列{self.last_image_col}")
        
        return (paste_row, paste_col)
    
    def simulate_f2_action(self, image_width=1144, image_height=800):
        """F2キー（右にスクリーンショット）をシミュレート"""
        print(f"  F2実行前: 現在位置=行{self.current_row},列{self.current_col}")
        print(f"  F2実行前: 前回画像=幅{self.last_image_width},列{self.last_image_col}")
        
        # 行は絶対に変更しない
        paste_row = self.current_row
        
        if self.last_image_width > 0:
            # 前の画像がある場合
            excel_col_width = 64
            occupied_cols = max(1, int(self.last_image_width / excel_col_width))
            paste_col = self.last_image_col + occupied_cols + self.settings['col_spacing']
            print(f"  F2計算: 前画像列{self.last_image_col} + 占有列{occupied_cols} + 間隔{self.settings['col_spacing']} = 列{paste_col}")
        else:
            # 前の画像がない場合
            paste_col = self.current_col + self.settings['col_spacing']
            print(f"  F2計算: 現在列{self.current_col} + 間隔{self.settings['col_spacing']} = 列{paste_col}")
        
        # 状態を更新
        self.current_col = paste_col
        self.last_image_width = image_width
        self.last_image_col = paste_col
        
        print(f"  F2実行: 貼り付け位置=行{paste_row},列{paste_col}")
        print(f"  F2実行後: 現在位置=行{self.current_row},列{self.current_col}")
        print(f"  F2実行後: 画像情報更新=幅{self.last_image_width},列{self.last_image_col}")
        
        return (paste_row, paste_col)


def test_f1_f2_interaction():
    """F1→F2の相互作用テスト"""
    print("=" * 60)
    print("F1→F2 相互作用テスト")
    print("=" * 60)
    
    app = MockScreenshotApp()
    print(f"初期状態: 行{app.current_row}, 列{app.current_col}")
    
    # F1を押す
    print(f"\n1. F1押下（全画面スクリーンショット）")
    f1_pos = app.simulate_f1_action()
    print(f"   → 画像貼り付け位置: 行{f1_pos[0]}, 列{f1_pos[1]}")
    
    # F2を押す
    print(f"\n2. F2押下（右にスクリーンショット）")
    f2_pos = app.simulate_f2_action()
    print(f"   → 画像貼り付け位置: 行{f2_pos[0]}, 列{f2_pos[1]}")
    
    # 期待される結果
    print(f"\n期待される結果:")
    print(f"  F1: 行4, 列1（初期位置）")
    print(f"  F2: 行4, 列5（F1と同じ行、右の列）")
    
    # 実際の結果
    print(f"\n実際の結果:")
    print(f"  F1: 行{f1_pos[0]}, 列{f1_pos[1]}")
    print(f"  F2: 行{f2_pos[0]}, 列{f2_pos[1]}")
    
    # 検証
    if f1_pos[0] == f2_pos[0]:
        print("✓ F1とF2が同じ行に配置されました")
    else:
        print(f"✗ 問題: F1とF2が異なる行に配置されています (F1:行{f1_pos[0]}, F2:行{f2_pos[0]})")
    
    if f1_pos[1] == 1 and f2_pos[1] == 5:
        print("✓ 列位置が正しく計算されました")
    else:
        print(f"✗ 問題: 列位置が期待と異なります (F1:列{f1_pos[1]}, F2:列{f2_pos[1]})")


def test_f2_f1_interaction():
    """F2→F1の相互作用テスト"""
    print("\n" + "=" * 60)
    print("F2→F1 相互作用テスト")
    print("=" * 60)
    
    app = MockScreenshotApp()
    print(f"初期状態: 行{app.current_row}, 列{app.current_col}")
    
    # F2を押す
    print(f"\n1. F2押下（右にスクリーンショット）")
    f2_pos = app.simulate_f2_action()
    print(f"   → 画像貼り付け位置: 行{f2_pos[0]}, 列{f2_pos[1]}")
    
    # F1を押す
    print(f"\n2. F1押下（全画面スクリーンショット）")
    f1_pos = app.simulate_f1_action()
    print(f"   → 画像貼り付け位置: 行{f1_pos[0]}, 列{f1_pos[1]}")
    
    # 期待される結果
    print(f"\n期待される結果:")
    print(f"  F2: 行4, 列5（初期位置から右へ）")
    print(f"  F1: 行4, 列1（F2と同じ行、A列に戻る）")
    
    # 実際の結果
    print(f"\n実際の結果:")
    print(f"  F2: 行{f2_pos[0]}, 列{f2_pos[1]}")
    print(f"  F1: 行{f1_pos[0]}, 列{f1_pos[1]}")
    
    # 検証
    if f1_pos[0] == f2_pos[0]:
        print("✓ F2とF1が同じ行に配置されました")
    else:
        print(f"✗ 問題: F2とF1が異なる行に配置されています (F2:行{f2_pos[0]}, F1:行{f1_pos[0]})")
    
    if f2_pos[1] == 5 and f1_pos[1] == 1:
        print("✓ 列位置が正しく計算されました")
    else:
        print(f"✗ 問題: 列位置が期待と異なります (F2:列{f2_pos[1]}, F1:列{f1_pos[1]})")


def test_complex_f1_f2_sequence():
    """複雑なF1-F2シーケンステスト"""
    print("\n" + "=" * 60)
    print("複雑なF1-F2シーケンステスト")
    print("=" * 60)
    
    app = MockScreenshotApp()
    positions = []
    
    sequence = [
        ("F1", "1枚目：初期位置に全画面"),
        ("F2", "2枚目：1枚目の右に"),
        ("F2", "3枚目：2枚目の右に"),
        ("F1", "4枚目：下の行の左端に"),
        ("F2", "5枚目：4枚目の右に"),
        ("F1", "6枚目：さらに下の行の左端に")
    ]
    
    for i, (key, description) in enumerate(sequence):
        print(f"\n{i+1}. {key} - {description}")
        
        if key == "F1":
            pos = app.simulate_f1_action()
        else:  # F2
            pos = app.simulate_f2_action()
        
        positions.append((key, pos))
        print(f"   結果: 行{pos[0]}, 列{pos[1]}")
    
    # 結果サマリー
    print(f"\n" + "=" * 40)
    print("配置結果サマリー")
    print("=" * 40)
    
    for i, (key, pos) in enumerate(positions):
        print(f"{i+1}. {key}: 行{pos[0]}, 列{pos[1]}")
    
    # 期待される配置パターンの検証
    print(f"\n期待される配置パターン:")
    print(f"1. F1: 行4, 列1  (初期位置)")
    print(f"2. F2: 行4, 列5  (1枚目と同じ行)")
    print(f"3. F2: 行4, 列26 (2枚目と同じ行)")
    print(f"4. F1: 行61, 列1 (新しい行のA列)")
    print(f"5. F2: 行61, 列5 (4枚目と同じ行)")
    print(f"6. F1: 行118, 列1 (さらに新しい行のA列)")
    
    # 重要な検証ポイント
    print(f"\n検証ポイント:")
    
    # F1後のF2は同じ行にあるべき
    f1_after_f2_same_row = (positions[0][1][0] == positions[1][1][0] and 
                            positions[2][1][0] == positions[1][1][0] and
                            positions[3][1][0] == positions[4][1][0])
    
    if f1_after_f2_same_row:
        print("✓ F1の後のF2が同じ行に正しく配置されています")
    else:
        print("✗ F1の後のF2の行位置に問題があります")
    
    # F1はA列に配置されるべき
    f1_in_column_a = all(pos[1] == 1 for key, pos in positions if key == "F1")
    
    if f1_in_column_a:
        print("✓ すべてのF1がA列に正しく配置されています")
    else:
        print("✗ F1の列位置に問題があります")
    
    # 行の進行が正しいか
    f1_rows = [pos[0] for key, pos in positions if key == "F1"]
    rows_increasing = all(f1_rows[i] < f1_rows[i+1] for i in range(len(f1_rows)-1))
    
    if rows_increasing:
        print("✓ F1の行位置が正しく進行しています")
    else:
        print("✗ F1の行位置の進行に問題があります")


if __name__ == "__main__":
    test_f1_f2_interaction()
    test_f2_f1_interaction()
    test_complex_f1_f2_sequence()
    
    print(f"\n" + "=" * 60)
    print("テスト完了")
    print("=" * 60)
    print("問題が見つかった場合は、main.pyの位置計算ロジックを確認してください。")
    print("特に以下の点を確認:")
    print("1. F1後のF2が同じ行に配置されるか")
    print("2. F2後のF1が正しい行に配置されるか")
    print("3. 画像情報のリセットタイミング")
    print("4. current_rowとcurrent_colの更新タイミング")
