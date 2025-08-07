import unittest
import tempfile
import os
from unittest.mock import Mock, MagicMock, patch
from PIL import Image
import sys
import time

# メインアプリケーションをインポート
sys.path.append(os.path.dirname(os.path.abspath(__file__)))
from main import ScreenshotApp


class TestScreenshotPositioning(unittest.TestCase):
    """スクリーンショット貼り付け位置のテスト"""
    
    def setUp(self):
        """テスト前の準備"""
        self.app = ScreenshotApp()
        
        # モックのExcelオブジェクトを設定
        self.mock_excel_app = Mock()
        self.mock_workbook = Mock()
        self.mock_worksheet = Mock()
        self.mock_cell = Mock()
        self.mock_shapes = Mock()
        
        # セルの位置情報を設定
        self.mock_cell.Left = 0
        self.mock_cell.Top = 0
        
        # モックを設定
        self.app.excel_app = self.mock_excel_app
        self.app.workbook = self.mock_workbook
        self.app.worksheet = self.mock_worksheet
        self.app.worksheet.Cells.return_value = self.mock_cell
        self.app.worksheet.Shapes = self.mock_shapes
        
        # 初期設定
        self.app.settings = {
            'top_margin': 4,
            'row_spacing': 4,
            'col_spacing': 4,
            'image_scale': 100
        }
        
        # 初期位置
        self.app.current_row = 4
        self.app.current_col = 1
        self.app.last_image_width = 0
        self.app.last_image_col = 1
        
        # テスト用の画像を作成
        self.test_image = Image.new('RGB', (1144, 800), color='red')
    
    def test_scenario_1_basic_f1_f2_sequence(self):
        """シナリオ1: F1 → F2 → F2 の基本シーケンス"""
        print("\n=== テストシナリオ1: F1 → F2 → F2 ===")
        
        # F1: 全画面スクリーンショット (A列、次行へ)
        print("F1押下: 全画面スクリーンショット")
        initial_row = self.app.current_row
        self.app.paste_screenshot_to_excel(self.test_image, move_to_next_row=True)
        
        expected_row_after_f1 = initial_row + int(800/15) + 4  # 画像高さ/行高 + 行間隔
        print(f"  位置: 行{expected_row_after_f1}, 列1")
        print(f"  前回画像情報リセット: 幅=0, 列=1")
        
        self.assertEqual(self.app.current_row, expected_row_after_f1)
        self.assertEqual(self.app.current_col, 1)
        self.assertEqual(self.app.last_image_width, 0)
        self.assertEqual(self.app.last_image_col, 1)
        
        # F2: 右にスクリーンショット (同じ行、右の列へ)
        print("F2押下: 右にスクリーンショット")
        current_row = self.app.current_row
        self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
        
        expected_col_after_first_f2 = 1 + 4  # 前回画像幅が0なので、列間隔のみ
        print(f"  位置: 行{current_row}, 列{expected_col_after_first_f2}")
        print(f"  前回画像情報更新: 幅=1144, 列={expected_col_after_first_f2}")
        
        self.assertEqual(self.app.current_row, current_row)
        self.assertEqual(self.app.current_col, expected_col_after_first_f2)
        self.assertEqual(self.app.last_image_width, 1144)
        self.assertEqual(self.app.last_image_col, expected_col_after_first_f2)
        
        # F2: 再度右にスクリーンショット
        print("F2押下: 再度右にスクリーンショット")
        self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
        
        # 前回の画像幅(1144px)を列数に変換 + 列間隔
        occupied_cols = max(1, int(1144 / 64))  # 約17列
        expected_col_after_second_f2 = expected_col_after_first_f2 + occupied_cols + 4
        print(f"  位置: 行{current_row}, 列{expected_col_after_second_f2}")
        print(f"  計算: 前列{expected_col_after_first_f2} + 占有列{occupied_cols} + 間隔4 = {expected_col_after_second_f2}")
        
        self.assertEqual(self.app.current_row, current_row)
        self.assertEqual(self.app.current_col, expected_col_after_second_f2)
    
    def test_scenario_2_f2_f1_mixed_sequence(self):
        """シナリオ2: F2 → F1 → F2 の混合シーケンス"""
        print("\n=== テストシナリオ2: F2 → F1 → F2 ===")
        
        # F2: 右にスクリーンショット (最初)
        print("F2押下: 右にスクリーンショット(最初)")
        initial_row = self.app.current_row
        self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
        
        expected_col_after_f2 = 1 + 4  # 列間隔のみ
        print(f"  位置: 行{initial_row}, 列{expected_col_after_f2}")
        
        self.assertEqual(self.app.current_row, initial_row)
        self.assertEqual(self.app.current_col, expected_col_after_f2)
        
        # F1: 全画面スクリーンショット (A列に戻り、次行へ)
        print("F1押下: 全画面スクリーンショット")
        self.app.paste_screenshot_to_excel(self.test_image, move_to_next_row=True)
        
        expected_row_after_f1 = initial_row + int(800/15) + 4
        print(f"  位置: 行{expected_row_after_f1}, 列1")
        print(f"  前回画像情報リセット: 幅=0, 列=1")
        
        self.assertEqual(self.app.current_row, expected_row_after_f1)
        self.assertEqual(self.app.current_col, 1)
        self.assertEqual(self.app.last_image_width, 0)
        
        # F2: 右にスクリーンショット
        print("F2押下: 右にスクリーンショット")
        current_row = self.app.current_row
        self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
        
        expected_col_after_second_f2 = 1 + 4  # 前回画像情報がリセットされているので列間隔のみ
        print(f"  位置: 行{current_row}, 列{expected_col_after_second_f2}")
        
        self.assertEqual(self.app.current_row, current_row)
        self.assertEqual(self.app.current_col, expected_col_after_second_f2)
    
    def test_scenario_3_multiple_f2_sequence(self):
        """シナリオ3: F2を連続で押すシーケンス"""
        print("\n=== テストシナリオ3: F2 × 5回連続 ===")
        
        initial_row = self.app.current_row
        expected_cols = [1]  # 最初の列位置
        
        for i in range(5):
            print(f"F2押下 {i+1}回目")
            self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
            
            if i == 0:
                # 最初のF2: 列間隔のみ追加
                expected_col = 1 + 4
            else:
                # 2回目以降: 前回の位置 + 画像占有列数 + 列間隔
                occupied_cols = max(1, int(1144 / 64))
                expected_col = expected_cols[-1] + occupied_cols + 4
            
            expected_cols.append(expected_col)
            print(f"  位置: 行{initial_row}, 列{expected_col}")
            
            self.assertEqual(self.app.current_row, initial_row)
            self.assertEqual(self.app.current_col, expected_col)
    
    def test_scenario_4_f3_new_sheet_reset(self):
        """シナリオ4: F3で新しいシートを作成した時の位置リセット"""
        print("\n=== テストシナリオ4: F2 → F3 → F2 (新しいシート) ===")
        
        # F2: 右にスクリーンショット
        print("F2押下: 右にスクリーンショット")
        self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
        
        before_f3_col = self.app.current_col
        print(f"  F3前の位置: 列{before_f3_col}")
        
        # F3: 新しいシート作成 (位置リセット)
        print("F3押下: 新しいシート作成")
        # F3の動作をシミュレート
        self.app.current_row = self.app.settings['top_margin']
        self.app.current_col = 1
        self.app.last_image_width = 0
        self.app.last_image_col = 1
        
        print(f"  F3後の位置: 行{self.app.current_row}, 列{self.app.current_col}")
        print(f"  前回画像情報リセット: 幅={self.app.last_image_width}, 列={self.app.last_image_col}")
        
        self.assertEqual(self.app.current_row, 4)
        self.assertEqual(self.app.current_col, 1)
        self.assertEqual(self.app.last_image_width, 0)
        
        # F2: 新しいシートで右にスクリーンショット
        print("F2押下: 新しいシートで右にスクリーンショット")
        self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
        
        expected_col = 1 + 4  # リセット後なので列間隔のみ
        print(f"  位置: 行4, 列{expected_col}")
        
        self.assertEqual(self.app.current_row, 4)
        self.assertEqual(self.app.current_col, expected_col)
    
    def test_scenario_5_complex_mixed_sequence(self):
        """シナリオ5: 複雑な混合シーケンス F1 → F2 → F2 → F1 → F2 → F3 → F1 → F2"""
        print("\n=== テストシナリオ5: 複雑な混合シーケンス ===")
        
        sequence = ["F1", "F2", "F2", "F1", "F2", "F3", "F1", "F2"]
        positions = []
        
        for i, key in enumerate(sequence):
            print(f"\n{i+1}. {key}押下")
            
            if key == "F1":
                if i == 0:  # 最初のF1
                    initial_row = self.app.current_row
                self.app.paste_screenshot_to_excel(self.test_image, move_to_next_row=True)
            elif key == "F2":
                self.app.paste_screenshot_to_excel(self.test_image, move_to_right=True)
            elif key == "F3":
                # F3の動作をシミュレート
                self.app.current_row = self.app.settings['top_margin']
                self.app.current_col = 1
                self.app.last_image_width = 0
                self.app.last_image_col = 1
            
            position = (self.app.current_row, self.app.current_col)
            positions.append(position)
            print(f"  位置: 行{position[0]}, 列{position[1]}")
            print(f"  前回画像: 幅={self.app.last_image_width}, 列={self.app.last_image_col}")
        
        # 期待される動作の検証
        print(f"\n=== 位置履歴 ===")
        for i, (seq, pos) in enumerate(zip(sequence, positions)):
            print(f"{i+1}. {seq}: 行{pos[0]}, 列{pos[1]}")
        
        # 最終的な一貫性をチェック
        self.assertIsInstance(self.app.current_row, int)
        self.assertIsInstance(self.app.current_col, int)
        self.assertGreaterEqual(self.app.current_row, 1)
        self.assertGreaterEqual(self.app.current_col, 1)


class TestPositionValidation(unittest.TestCase):
    """位置計算の妥当性テスト"""
    
    def setUp(self):
        self.app = ScreenshotApp()
        self.app.settings = {
            'top_margin': 4,
            'row_spacing': 4,
            'col_spacing': 4,
            'image_scale': 100
        }
    
    def test_column_calculation_accuracy(self):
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
            self.assertGreaterEqual(occupied_cols, 1)
            self.assertLessEqual(occupied_cols, 50)  # 現実的な上限
    
    def test_position_consistency(self):
        """位置の一貫性テスト"""
        print("\n=== 位置一貫性テスト ===")
        
        # 初期状態
        self.app.current_row = 4
        self.app.current_col = 1
        self.app.last_image_width = 0
        self.app.last_image_col = 1
        
        # 複数回の操作後も位置が妥当な範囲内にあることを確認
        for i in range(10):
            if i % 3 == 0:
                # F1相当の処理
                self.app.current_row += int(800/15) + 4
                self.app.current_col = 1
                self.app.last_image_width = 0
                self.app.last_image_col = 1
            else:
                # F2相当の処理
                if self.app.last_image_width > 0:
                    occupied_cols = max(1, int(self.app.last_image_width / 64))
                    self.app.current_col = self.app.last_image_col + occupied_cols + 4
                else:
                    self.app.current_col += 4
                
                self.app.last_image_width = 1144
                self.app.last_image_col = self.app.current_col
            
            print(f"操作{i+1}: 行{self.app.current_row}, 列{self.app.current_col}")
            
            # 妥当性チェック
            self.assertGreaterEqual(self.app.current_row, 1)
            self.assertGreaterEqual(self.app.current_col, 1)
            self.assertLessEqual(self.app.current_row, 1000)  # 現実的な上限
            self.assertLessEqual(self.app.current_col, 100)   # 現実的な上限


def run_position_tests():
    """位置テストの実行"""
    print("スクリーンショット貼り付け位置テストを開始します...")
    print("=" * 60)
    
    # テストスイートを作成
    test_suite = unittest.TestSuite()
    
    # シナリオテストを追加
    test_suite.addTest(TestScreenshotPositioning('test_scenario_1_basic_f1_f2_sequence'))
    test_suite.addTest(TestScreenshotPositioning('test_scenario_2_f2_f1_mixed_sequence'))
    test_suite.addTest(TestScreenshotPositioning('test_scenario_3_multiple_f2_sequence'))
    test_suite.addTest(TestScreenshotPositioning('test_scenario_4_f3_new_sheet_reset'))
    test_suite.addTest(TestScreenshotPositioning('test_scenario_5_complex_mixed_sequence'))
    
    # 妥当性テストを追加
    test_suite.addTest(TestPositionValidation('test_column_calculation_accuracy'))
    test_suite.addTest(TestPositionValidation('test_position_consistency'))
    
    # テストを実行
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(test_suite)
    
    print("=" * 60)
    print("テスト完了!")
    print(f"実行: {result.testsRun}")
    print(f"失敗: {len(result.failures)}")
    print(f"エラー: {len(result.errors)}")
    
    if result.failures:
        print("\n=== 失敗したテスト ===")
        for test, traceback in result.failures:
            print(f"- {test}")
            print(f"  {traceback.split('AssertionError:')[-1].strip()}")
    
    if result.errors:
        print("\n=== エラーが発生したテスト ===")
        for test, traceback in result.errors:
            print(f"- {test}")
    
    return result.wasSuccessful()


if __name__ == "__main__":
    success = run_position_tests()
    if not success:
        print("\n警告: テストが失敗しました。位置計算ロジックを確認してください。")
    else:
        print("\n✓ すべてのテストが成功しました！")
