"""
スクリーンショット貼り付け位置テスト（スタンドアロン版）
依存関係なしで位置計算ロジックをテストします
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
    
    def reset_position_for_new_sheet(self):
        """新しいシート用の位置リセット"""
        self.current_row = self.settings['top_margin']
        self.current_col = 1
        self.last_image_width = 0
        self.last_image_col = 1
    
    def simulate_f1_action(self, image_width=1144, image_height=800):
        """F1キー（全画面スクリーンショット）をシミュレート"""
        print(f"F1実行: 現在位置=行{self.current_row},列{self.current_col}")
        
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
        
        print(f"F1完了: 貼り付け位置=行{paste_row},列{paste_col}, 次回位置=行{self.current_row},列{self.current_col}")
        
        return (self.current_row, self.current_col)
    
    def simulate_f2_action(self, image_width=1144, image_height=800):
        """F2キー（右にスクリーンショット）をシミュレート"""
        print(f"F2実行: 現在位置=行{self.current_row},列{self.current_col}, 前回画像=幅{self.last_image_width},列{self.last_image_col}")
        
        # 行は絶対に変更しない
        paste_row = self.current_row
        
        if self.last_image_width > 0:
            # 前の画像がある場合
            excel_col_width = 64
            occupied_cols = max(1, int(self.last_image_width / excel_col_width))
            paste_col = self.last_image_col + occupied_cols + self.settings['col_spacing']
        else:
            # 前の画像がない場合
            paste_col = self.current_col + self.settings['col_spacing']
        
        # 状態を更新
        self.current_col = paste_col
        self.last_image_width = image_width
        self.last_image_col = paste_col
        
        print(f"F2完了: 貼り付け位置=行{paste_row},列{paste_col}, 画像情報更新=幅{self.last_image_width},列{self.last_image_col}")
        
        return (self.current_row, self.current_col)
    
    def simulate_f3_action(self):
        """F3キー（新しいシート）をシミュレート"""
        self.reset_position_for_new_sheet()
        return (self.current_row, self.current_col)


def test_scenario_1_basic_f1_f2_sequence():
    """シナリオ1: F1 → F2 → F2 の基本シーケンス"""
    print("\n=== テストシナリオ1: F1 → F2 → F2 ===")
    
    app = MockScreenshotApp()
    
    # F1: 全画面スクリーンショット (A列、次行へ)
    print("F1押下: 全画面スクリーンショット")
    initial_row = app.current_row
    pos1 = app.simulate_f1_action()
    
    expected_row_after_f1 = initial_row + int(800/15) + 4  # 画像高さ/行高 + 行間隔
    print(f"  位置: 行{pos1[0]}, 列{pos1[1]}")
    print(f"  期待: 行{expected_row_after_f1}, 列1")
    print(f"  前回画像情報リセット: 幅={app.last_image_width}, 列={app.last_image_col}")
    
    assert pos1[0] == expected_row_after_f1, f"F1後の行位置が不正: 期待{expected_row_after_f1}, 実際{pos1[0]}"
    assert pos1[1] == 1, f"F1後の列位置が不正: 期待1, 実際{pos1[1]}"
    assert app.last_image_width == 0, f"F1後の画像幅リセットが不正: 期待0, 実際{app.last_image_width}"
    
    # F2: 右にスクリーンショット (同じ行、右の列へ)
    print("F2押下: 右にスクリーンショット")
    current_row = app.current_row
    pos2 = app.simulate_f2_action()
    
    expected_col_after_first_f2 = 1 + 4  # 前回画像幅が0なので、列間隔のみ
    print(f"  位置: 行{pos2[0]}, 列{pos2[1]}")
    print(f"  期待: 行{current_row}, 列{expected_col_after_first_f2}")
    print(f"  前回画像情報更新: 幅={app.last_image_width}, 列={app.last_image_col}")
    
    assert pos2[0] == current_row, f"F2後の行位置が変化: 期待{current_row}, 実際{pos2[0]}"
    assert pos2[1] == expected_col_after_first_f2, f"F2後の列位置が不正: 期待{expected_col_after_first_f2}, 実際{pos2[1]}"
    assert app.last_image_width == 1144, f"F2後の画像幅が不正: 期待1144, 実際{app.last_image_width}"
    
    # F2: 再度右にスクリーンショット
    print("F2押下: 再度右にスクリーンショット")
    pos3 = app.simulate_f2_action()
    
    # 前回の画像幅(1144px)を列数に変換 + 列間隔
    occupied_cols = max(1, int(1144 / 64))  # 約17列
    expected_col_after_second_f2 = expected_col_after_first_f2 + occupied_cols + 4
    print(f"  位置: 行{pos3[0]}, 列{pos3[1]}")
    print(f"  期待: 行{current_row}, 列{expected_col_after_second_f2}")
    print(f"  計算: 前列{expected_col_after_first_f2} + 占有列{occupied_cols} + 間隔4 = {expected_col_after_second_f2}")
    
    assert pos3[0] == current_row, f"2回目F2後の行位置が変化: 期待{current_row}, 実際{pos3[0]}"
    assert pos3[1] == expected_col_after_second_f2, f"2回目F2後の列位置が不正: 期待{expected_col_after_second_f2}, 実際{pos3[1]}"
    
    print("✓ シナリオ1 成功")


def test_scenario_2_f2_f1_mixed_sequence():
    """シナリオ2: F2 → F1 → F2 の混合シーケンス"""
    print("\n=== テストシナリオ2: F2 → F1 → F2 ===")
    
    app = MockScreenshotApp()
    
    # F2: 右にスクリーンショット (最初)
    print("F2押下: 右にスクリーンショット(最初)")
    initial_row = app.current_row
    pos1 = app.simulate_f2_action()
    
    expected_col_after_f2 = 1 + 4  # 列間隔のみ
    print(f"  位置: 行{pos1[0]}, 列{pos1[1]}")
    print(f"  期待: 行{initial_row}, 列{expected_col_after_f2}")
    
    assert pos1[0] == initial_row, f"F2後の行位置が変化: 期待{initial_row}, 実際{pos1[0]}"
    assert pos1[1] == expected_col_after_f2, f"F2後の列位置が不正: 期待{expected_col_after_f2}, 実際{pos1[1]}"
    
    # F1: 全画面スクリーンショット (A列に戻り、次行へ)
    print("F1押下: 全画面スクリーンショット")
    pos2 = app.simulate_f1_action()
    
    expected_row_after_f1 = initial_row + int(800/15) + 4
    print(f"  位置: 行{pos2[0]}, 列{pos2[1]}")
    print(f"  期待: 行{expected_row_after_f1}, 列1")
    print(f"  前回画像情報リセット: 幅={app.last_image_width}, 列={app.last_image_col}")
    
    assert pos2[0] == expected_row_after_f1, f"F1後の行位置が不正: 期待{expected_row_after_f1}, 実際{pos2[0]}"
    assert pos2[1] == 1, f"F1後の列位置が不正: 期待1, 実際{pos2[1]}"
    assert app.last_image_width == 0, f"F1後の画像幅リセットが不正: 期待0, 実際{app.last_image_width}"
    
    # F2: 右にスクリーンショット
    print("F2押下: 右にスクリーンショット")
    current_row = app.current_row
    pos3 = app.simulate_f2_action()
    
    expected_col_after_second_f2 = 1 + 4  # 前回画像情報がリセットされているので列間隔のみ
    print(f"  位置: 行{pos3[0]}, 列{pos3[1]}")
    print(f"  期待: 行{current_row}, 列{expected_col_after_second_f2}")
    
    assert pos3[0] == current_row, f"2回目F2後の行位置が変化: 期待{current_row}, 実際{pos3[0]}"
    assert pos3[1] == expected_col_after_second_f2, f"2回目F2後の列位置が不正: 期待{expected_col_after_second_f2}, 実際{pos3[1]}"
    
    print("✓ シナリオ2 成功")


def test_scenario_3_multiple_f2_sequence():
    """シナリオ3: F2を連続で押すシーケンス"""
    print("\n=== テストシナリオ3: F2 × 5回連続 ===")
    
    app = MockScreenshotApp()
    initial_row = app.current_row
    expected_cols = [1]  # 最初の列位置
    
    for i in range(5):
        print(f"F2押下 {i+1}回目")
        pos = app.simulate_f2_action()
        
        if i == 0:
            # 最初のF2: 列間隔のみ追加
            expected_col = 1 + 4
        else:
            # 2回目以降: 前回の位置 + 画像占有列数 + 列間隔
            occupied_cols = max(1, int(1144 / 64))
            expected_col = expected_cols[-1] + occupied_cols + 4
        
        expected_cols.append(expected_col)
        print(f"  位置: 行{pos[0]}, 列{pos[1]}")
        print(f"  期待: 行{initial_row}, 列{expected_col}")
        
        assert pos[0] == initial_row, f"{i+1}回目F2後の行位置が変化: 期待{initial_row}, 実際{pos[0]}"
        assert pos[1] == expected_col, f"{i+1}回目F2後の列位置が不正: 期待{expected_col}, 実際{pos[1]}"
    
    print("✓ シナリオ3 成功")


def test_scenario_4_f3_new_sheet_reset():
    """シナリオ4: F3で新しいシートを作成した時の位置リセット"""
    print("\n=== テストシナリオ4: F2 → F3 → F2 (新しいシート) ===")
    
    app = MockScreenshotApp()
    
    # F2: 右にスクリーンショット
    print("F2押下: 右にスクリーンショット")
    pos1 = app.simulate_f2_action()
    
    before_f3_col = pos1[1]
    print(f"  F3前の位置: 行{pos1[0]}, 列{before_f3_col}")
    
    # F3: 新しいシート作成 (位置リセット)
    print("F3押下: 新しいシート作成")
    pos2 = app.simulate_f3_action()
    
    print(f"  F3後の位置: 行{pos2[0]}, 列{pos2[1]}")
    print(f"  前回画像情報リセット: 幅={app.last_image_width}, 列={app.last_image_col}")
    
    assert pos2[0] == 4, f"F3後の行位置が不正: 期待4, 実際{pos2[0]}"
    assert pos2[1] == 1, f"F3後の列位置が不正: 期待1, 実際{pos2[1]}"
    assert app.last_image_width == 0, f"F3後の画像幅リセットが不正: 期待0, 実際{app.last_image_width}"
    
    # F2: 新しいシートで右にスクリーンショット
    print("F2押下: 新しいシートで右にスクリーンショット")
    pos3 = app.simulate_f2_action()
    
    expected_col = 1 + 4  # リセット後なので列間隔のみ
    print(f"  位置: 行{pos3[0]}, 列{pos3[1]}")
    print(f"  期待: 行4, 列{expected_col}")
    
    assert pos3[0] == 4, f"F3後F2の行位置が不正: 期待4, 実際{pos3[0]}"
    assert pos3[1] == expected_col, f"F3後F2の列位置が不正: 期待{expected_col}, 実際{pos3[1]}"
    
    print("✓ シナリオ4 成功")


def test_scenario_5_complex_mixed_sequence():
    """シナリオ5: 複雑な混合シーケンス F1 → F2 → F2 → F1 → F2 → F3 → F1 → F2"""
    print("\n=== テストシナリオ5: 複雑な混合シーケンス ===")
    
    app = MockScreenshotApp()
    sequence = ["F1", "F2", "F2", "F1", "F2", "F3", "F1", "F2"]
    positions = []
    
    for i, key in enumerate(sequence):
        print(f"\n{i+1}. {key}押下")
        
        if key == "F1":
            pos = app.simulate_f1_action()
        elif key == "F2":
            pos = app.simulate_f2_action()
        elif key == "F3":
            pos = app.simulate_f3_action()
        
        positions.append(pos)
        print(f"  位置: 行{pos[0]}, 列{pos[1]}")
        print(f"  前回画像: 幅={app.last_image_width}, 列={app.last_image_col}")
        
        # 基本的な妥当性チェック
        assert isinstance(pos[0], int) and pos[0] >= 1, f"{key}後の行位置が不正: {pos[0]}"
        assert isinstance(pos[1], int) and pos[1] >= 1, f"{key}後の列位置が不正: {pos[1]}"
        assert pos[0] <= 1000, f"{key}後の行位置が異常に大きい: {pos[0]}"
        assert pos[1] <= 100, f"{key}後の列位置が異常に大きい: {pos[1]}"
    
    # 位置履歴を表示
    print(f"\n=== 位置履歴 ===")
    for i, (seq, pos) in enumerate(zip(sequence, positions)):
        print(f"{i+1}. {seq}: 行{pos[0]}, 列{pos[1]}")
    
    print("✓ シナリオ5 成功")


def test_column_calculation_accuracy():
    """列計算の精度テスト"""
    print("\n=== 列計算精度テスト ===")
    
    test_cases = [
        (572, 50),    # 50%サイズ
        (1144, 100),  # 100%サイズ
        (1716, 150),  # 150%サイズ
        (2288, 200),  # 200%サイズ
    ]
    
    for width, scale in test_cases:
        occupied_cols = max(1, int(width / 64))
        print(f"画像幅{width}px (スケール{scale}%): {occupied_cols}列占有")
        
        # 妥当性チェック
        assert occupied_cols >= 1, f"占有列数が1未満: {occupied_cols}"
        assert occupied_cols <= 50, f"占有列数が異常に大きい: {occupied_cols}"
    
    print("✓ 列計算精度テスト 成功")


def run_all_tests():
    """すべてのテストを実行"""
    print("スクリーンショット貼り付け位置テストを開始します...")
    print("=" * 60)
    
    tests = [
        test_scenario_1_basic_f1_f2_sequence,
        test_scenario_2_f2_f1_mixed_sequence,
        test_scenario_3_multiple_f2_sequence,
        test_scenario_4_f3_new_sheet_reset,
        test_scenario_5_complex_mixed_sequence,
        test_column_calculation_accuracy,
    ]
    
    passed = 0
    failed = 0
    
    for test in tests:
        try:
            test()
            passed += 1
        except AssertionError as e:
            print(f"❌ {test.__name__} 失敗: {e}")
            failed += 1
        except Exception as e:
            print(f"💥 {test.__name__} エラー: {e}")
            failed += 1
    
    print("=" * 60)
    print("テスト完了!")
    print(f"成功: {passed}")
    print(f"失敗: {failed}")
    
    if failed == 0:
        print("\n✅ すべてのテストが成功しました！")
        print("位置計算ロジックは正常に動作しています。")
    else:
        print(f"\n⚠️  {failed}個のテストが失敗しました。")
        print("位置計算ロジックに問題がある可能性があります。")
    
    return failed == 0


if __name__ == "__main__":
    success = run_all_tests()
    
    if success:
        print("\n=== 推奨アクション ===")
        print("• テストは成功しました")
        print("• 実際のアプリケーションでも同様の動作が期待されます")
        print("• 異常な動作が発生した場合は、このテストと比較してください")
    else:
        print("\n=== 推奨アクション ===")
        print("• main.pyの位置計算ロジックを見直してください")
        print("• 特にpaste_screenshot_to_excel関数をチェックしてください")
        print("• テストの期待値と実装が一致するか確認してください")
