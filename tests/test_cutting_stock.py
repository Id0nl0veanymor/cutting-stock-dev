#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
回归测试 —— 锁死「与原程序逐行一致」这一结论。

运行：
    python -m unittest discover -s tests -v
或：
    python tests/test_cutting_stock.py

只用标准库，不依赖 pytest。
"""

import json
import pathlib
import re
import subprocess
import sys
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from cutting_stock import (  # noqa: E402
    DEMO1_KERF, DEMO1_MAXBAR, DEMO1_PIECES, DEMO1_STOCK,
    DEMO2_KERF, DEMO2_MAX, DEMO2_MIN, DEMO2_PIECES, DEMO2_STEP,
    Piece, format_report, solve_fixed, solve_variable, validate_input,
)


class TestDemo1(unittest.TestCase):
    """例子1：固定规格 3000/4000/5000/6000，需要根数 8/36/空/空，锯缝 0。"""

    @classmethod
    def setUpClass(cls):
        cls.res = solve_fixed(DEMO1_PIECES, DEMO1_STOCK, DEMO1_MAXBAR, DEMO1_KERF)
        cls.report = format_report(DEMO1_PIECES, cls.res, DEMO1_KERF)

    def test_total_matches_original(self):
        # 原程序截图：总原料长度 212000
        self.assertEqual(self.res.total, 212000)

    def test_bars_used(self):
        # 36 × 5000 + 8 × 4000
        used = {L: c for L, c in self.res.bars_used.items() if c > 0}
        self.assertEqual(used, {5000: 36, 4000: 8})

    def test_zero_waste(self):
        self.assertEqual(self.res.waste_total, 0)

    def test_six_patterns(self):
        # 原程序切割清单 6 行
        self.assertEqual(len(self.res.patterns), 6)

    def test_pattern_signature(self):
        got = sorted(
            (L, tuple((p.length, c) for c, p in zip(counts, self.res.pieces) if c > 0), v[0])
            for (L, counts), v in self.res.patterns.items()
        )
        want = sorted([
            (5000, ((3800, 1), (1200, 1)), 18),
            (5000, ((3750, 1), (1250, 1)), 9),
            (5000, ((3700, 1), (1300, 1)), 9),
            (4000, ((3800, 1), (200, 1)), 4),
            (4000, ((3750, 1), (250, 1)), 2),
            (4000, ((3700, 1), (300, 1)), 2),
        ])
        self.assertEqual(got, want)

    def test_report_has_both_bars(self):
        self.assertIn("36 根 5000", self.report)
        self.assertIn("8 根 4000", self.report)


class TestDemo2(unittest.TestCase):
    """例子2：可变 3000–9000 步进 500，锯缝 5。

    原程序例子2 的组合框取资源串 #9「两个长度」→ slots=2（IDR 复盘确认，
    之前误设为 4）。用户截图的 tab1 最优 = 67000 即此配置的输出。
    """

    @classmethod
    def setUpClass(cls):
        cls.res, cls.selected = solve_variable(
            DEMO2_PIECES, DEMO2_MIN, DEMO2_MAX, DEMO2_STEP, DEMO2_KERF, slots=2)

    def test_selected_lengths(self):
        self.assertEqual(sorted(self.selected), [5500, 7500])

    def test_total_matches_original(self):
        # 原程序最优页签：6 × 7500 + 4 × 5500 = 67000
        self.assertEqual(self.res.total, 67000)

    def test_four_patterns(self):
        self.assertEqual(len(self.res.patterns), 4)

    def test_kerf_is_n_minus_1(self):
        """锯缝只算 (件数−1) 道 —— 反汇编 0x46fcb2 的 dec eax。

        5150 + 2345 + 1×5 = 7500，余料 0。若按「件数×锯缝」则应余 5，与原程序不符。
        """
        key = (7500, tuple(c for c in self._counts_of(7500, [(5150, 1), (2345, 1)])))
        self.assertIn(key, self.res.patterns)
        self.assertEqual(self.res.patterns[key][1], 0)   # 余料 0

    def _counts_of(self, bar_len, parts):
        order = [p.length for p in self.res.pieces]
        vec = [0] * len(order)
        for length, cnt in parts:
            vec[order.index(length)] = cnt
        return vec


class TestDemo2Slots(unittest.TestCase):
    """槽数扩展不改变最优 total（IDR 复盘：元组按排序键查重、并列首见胜）。

    slots=2/3/4 同为 67000（2 长度已零改善空间）；slots=1（单一长度）退化到 70000。
    """

    def test_slots4_same_total(self):
        res, ls = solve_variable(DEMO2_PIECES, DEMO2_MIN, DEMO2_MAX,
                                 DEMO2_STEP, DEMO2_KERF, slots=4)
        self.assertEqual(res.total, 67000)
        self.assertEqual(sorted(ls), [3000, 3500, 5500, 7500])

    def test_slots1_degrades(self):
        res, ls = solve_variable(DEMO2_PIECES, DEMO2_MIN, DEMO2_MAX,
                                 DEMO2_STEP, DEMO2_KERF, slots=1)
        self.assertEqual(res.total, 70000)


class TestConsistency(unittest.TestCase):
    """报表必须与输入顺序无关（曾经的错位缺陷）。"""

    def test_input_order_does_not_matter(self):
        shuffled = list(reversed(DEMO1_PIECES))
        a = format_report(DEMO1_PIECES,
                          solve_fixed(DEMO1_PIECES, DEMO1_STOCK, DEMO1_MAXBAR, 0), 0)
        b = format_report(shuffled,
                          solve_fixed(shuffled, DEMO1_STOCK, DEMO1_MAXBAR, 0), 0)
        self.assertEqual(a, b)

    def test_pattern_parts_sum_to_bar(self):
        res = solve_fixed(DEMO1_PIECES, DEMO1_STOCK, DEMO1_MAXBAR, DEMO1_KERF)
        for (L, counts), (_times, waste) in res.patterns.items():
            body = sum(c * p.length for c, p in zip(counts, res.pieces))
            cuts = max(sum(counts) - 1, 0)
            self.assertEqual(body + cuts * DEMO1_KERF + waste, L)

    def test_huge_order_not_truncated_at_9999_bars(self):
        """原程序空白根数=9999 是真实上限；>9999 根的大订单不应被判无解。"""
        res = solve_fixed([Piece(1000, 50000)], [5000], None, 0)
        self.assertEqual(res.bars_used[5000], 10000)
        self.assertEqual(res.total, 50_000_000)

    def test_duplicate_stock_lengths_merged(self):
        # 4 件 1000、棒长 2000 → 每根放 2 件，需 2 根
        res = solve_fixed([Piece(1000, 4)], [2000, 2000], [2, 3], 0)
        self.assertEqual({L: c for L, c in res.bars_used.items() if c > 0}, {2000: 2})

        # 重复槽位的「需要根数」应累加：1+1=2 根刚好够
        res2 = solve_fixed([Piece(1000, 4)], [2000, 2000], [1, 1], 0)
        self.assertEqual({L: c for L, c in res2.bars_used.items() if c > 0}, {2000: 2})

        # 累加后仍不足（1+0=1 根）→ 无可行方案
        with self.assertRaises(ValueError):
            solve_fixed([Piece(1000, 4)], [2000, 2000], [1, 0], 0)


class TestValidation(unittest.TestCase):

    def test_piece_longer_than_stock_is_error(self):
        errs, _ = validate_input([Piece(9000, 1)], [6000], 0)
        self.assertTrue(any("超过最长原料" in e for e in errs))

    def test_short_stock_warns(self):
        errs, warns = validate_input([Piece(1000, 3)], [500, 2000], 0)
        self.assertFalse(errs)
        self.assertTrue(any("永远用不上" in w for w in warns))

    def test_zero_demand_warns_not_errors(self):
        errs, warns = validate_input([Piece(1000, 0)], [2000], 0)
        self.assertFalse(errs)
        self.assertTrue(any("根数为 0" in w for w in warns))

    def test_duplicate_length_warns(self):
        _, warns = validate_input([Piece(1000, 2), Piece(1000, 3)], [2000], 0)
        self.assertTrue(any("重复" in w for w in warns))

    def test_empty_demand_is_error(self):
        errs, _ = validate_input([], [2000], 0)
        self.assertTrue(errs)


class TestCli(unittest.TestCase):
    """端到端：CLI 契约（退出码 / JSON 结构），供二创前端对接。"""

    def _run(self, *args):
        return subprocess.run([sys.executable, str(ROOT / "cutting_stock.py"), *args],
                              capture_output=True, text=True, cwd=str(ROOT))

    def test_json_output(self):
        p = self._run("--demo", "1", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        data = json.loads(p.stdout)
        self.assertEqual(data["total"], 212000)
        self.assertEqual(len(data["patterns"]), 6)
        for pat in data["patterns"]:
            self.assertEqual(pat["cuts"], max(sum(pat["counts"]) - 1, 0))

    def test_infeasible_exit_code(self):
        p = self._run("--demand", "1:9000", "--stock", "6000")
        self.assertEqual(p.returncode, 2)
        self.assertIn("错误", p.stderr)

    def test_bad_demand_format(self):
        p = self._run("--demand", "abc", "--stock", "6000")
        self.assertNotEqual(p.returncode, 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
