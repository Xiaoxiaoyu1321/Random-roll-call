# -*- coding: utf-8 -*-
"""隐藏入口点击计数(纯逻辑,不依赖 Qt)。"""
import os
import sys
import unittest

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_DIR)

from easter_egg import ClickSequence  # noqa: E402


class ClickSequenceTests(unittest.TestCase):
    def test_completes_after_both_phases(self):
        seq = ClickSequence(10, 5)
        for _ in range(10):
            seq.hit_first()
        self.assertTrue(seq.unlocked)
        for _ in range(4):
            self.assertFalse(seq.hit_second())
        self.assertTrue(seq.hit_second(), '第 5 次点第二段应当完成序列')
        # 完成后自动归零,不能连续触发
        self.assertEqual(seq.progress, (0, 0))
        self.assertFalse(seq.hit_second())

    def test_not_triggered_before_enough_clicks(self):
        seq = ClickSequence(10, 5)
        for _ in range(9):
            seq.hit_first()
        self.assertFalse(seq.unlocked)
        self.assertFalse(seq.hit_second(), '第一段没点够时第二段无效')
        self.assertEqual(seq.progress, (0, 0), '过早的第二段点击应重置进度')

    def test_wrong_order_resets(self):
        seq = ClickSequence(10, 5)
        for _ in range(5):
            seq.hit_first()
        seq.hit_second()
        self.assertEqual(seq.progress, (0, 0), '先点第二段应清空已点的第一段')

    def test_extra_title_click_during_second_phase_is_harmless(self):
        seq = ClickSequence(3, 2)
        for _ in range(3):
            seq.hit_first()
        seq.hit_second()
        self.assertEqual(seq.progress, (3, 1))
        # 第二段期间又点标题:解锁状态与第二段进度都不应被打断
        self.assertFalse(seq.hit_first())
        self.assertEqual(seq.progress, (3, 1))
        self.assertTrue(seq.unlocked)
        self.assertTrue(seq.hit_second(), '多点的标题不应影响第二段计数')

    def test_first_phase_completion_fires_once(self):
        seq = ClickSequence(2, 2)
        self.assertFalse(seq.hit_first())
        self.assertTrue(seq.hit_first(), '第二下应报告第一段达成')
        self.assertFalse(seq.hit_first(), '达成后继续点标题不应重复报告')

    def test_custom_counts(self):
        seq = ClickSequence(1, 1)
        self.assertTrue(seq.hit_first())
        self.assertTrue(seq.hit_second())

    def test_invalid_counts(self):
        for first, second in ((0, 5), (10, 0), (-1, 3)):
            with self.assertRaises(ValueError):
                ClickSequence(first, second)


if __name__ == '__main__':
    unittest.main()
