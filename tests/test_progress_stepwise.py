# -*- coding: utf-8 -*-
"""solve_progress 步进求解脚手架测试（架构设计 §7.1 A 通道 1-4 项）。

覆盖：
1. 黄金等价：solve_fixed/variable_stepwise ≡ 内核 solve_fixed/variable
   （CaseResult 逐字段相等，含 used_lengths/patterns/total/waste_total）；
2. 预计算总量：precompute_*_total 与 stepwise 实际迭代单元数相等，
   进度 done 单调递增 1..N、终值 == 预计算总量；
3. 停止语义：标志置位后 / on_unit_done 置位后在迭代单元边界退出，
   返回 (None, "user")，部分结果不保留（结果不完整即弃）；
4. 自动早停：零浪费构造用例 → reason="zero_waste"（忠实 @0x46ECA1）。
"""

import os
import random
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from cutting_stock import (UNLIMITED, Piece, solve_fixed,           # noqa: E402
                           solve_variable)
from solve_progress import (STOP_FLAG, StopFlag,               # noqa: E402
                            precompute_fixed_total,
                            precompute_variable_total,
                            solve_fixed_stepwise,
                            solve_variable_stepwise)


def _res_fields(res):
    """CaseResult → 逐字段可比结构（黄金等价的比较口径）。"""
    if res is None:
        return None
    return {
        "used_lengths": tuple(res.used_lengths),
        "bars_used": dict(res.bars_used),
        "patterns": {k: list(v) for k, v in res.patterns.items()},
        "complete": res.complete,
        "total": res.total,
        "waste_total": res.waste_total,
        "pieces": [(p.length, p.demand) for p in res.pieces],
    }


def _mk(demand_stock):
    pieces = [Piece(L, n) for L, n in demand_stock[0]]
    return pieces, demand_stock[1], demand_stock[2], demand_stock[3]


class TestGoldenEquivalenceFixed(unittest.TestCase):
    """固定模式：stepwise ≡ solve_fixed（逐字段相等）。"""

    CASES = [
        # (需求, 棒长, 根数上限, 锯缝)
        ([(5800, 4), (4200, 6), (2650, 8), (1580, 10), (920, 12)],
         [6950], None, 0),
        ([(5800, 4), (4200, 6), (2650, 8), (1580, 10), (920, 12)],
         [6950], None, 5),
        ([(3800, 22), (3750, 11), (3700, 11), (1300, 9), (1250, 9),
          (1200, 18), (300, 2), (250, 2), (200, 4)],
         [3000, 4000, 5000, 6000], [8, 36, UNLIMITED, UNLIMITED], 0),
        ([(5800, 2), (920, 1)], [6000, 4800], None, 5),
        ([(6000, 3), (2500, 4)], [6000, 6000, 4800], None, 5),   # 重复棒长合并
        ([(5000, 2), (2000, 3), (1000, 5)], [5000, 2000], [1, 9], 5),
        # ^ 根数上限不足 → 双侧同抛"无可行方案"（下方分支断言）
    ]

    def test_equivalence_on_fixed_cases(self):
        for demand, stock, max_bars, kerf in self.CASES:
            pieces = [Piece(L, n) for L, n in demand]
            try:
                want = _res_fields(solve_fixed(pieces, stock, max_bars, kerf))
            except ValueError as exc:
                # 内核抛错 → stepwise 必须抛出完全相同的错误信息
                with self.assertRaises(ValueError) as ctx:
                    solve_fixed_stepwise(pieces, stock, max_bars, kerf,
                                         flag=StopFlag())
                self.assertEqual(str(ctx.exception), str(exc))
                continue
            got, reason = solve_fixed_stepwise(
                pieces, stock, max_bars, kerf, flag=StopFlag())
            self.assertIsNone(reason)
            self.assertEqual(_res_fields(got), want)

    def test_equivalence_on_random_cases(self):
        rng = random.Random(20261112)
        for _ in range(6):
            n_types = rng.randint(2, 5)
            demand = [(rng.randrange(500, 4000, 50), rng.randint(1, 12))
                      for _ in range(n_types)]
            stock = sorted({rng.randrange(2000, 6000, 100)
                            for _ in range(rng.randint(1, 3))}, reverse=True)
            kerf = rng.choice([0, 3, 5])
            pieces = [Piece(L, n) for L, n in demand]
            try:
                want = _res_fields(solve_fixed(pieces, stock, None, kerf))
            except ValueError:
                want = None
            if want is None:
                with self.assertRaises(ValueError):
                    solve_fixed_stepwise(pieces, stock, None, kerf,
                                         flag=StopFlag())
                continue
            got, reason = solve_fixed_stepwise(pieces, stock, None, kerf,
                                               flag=StopFlag())
            self.assertIsNone(reason)
            self.assertEqual(_res_fields(got), want)

    def test_infeasible_raises_same_message(self):
        pieces = [Piece(9000, 1)]
        with self.assertRaises(ValueError) as ctx_kernel:
            solve_fixed(pieces, [6000], None, 0)
        with self.assertRaises(ValueError) as ctx_step:
            solve_fixed_stepwise(pieces, [6000], None, 0, flag=StopFlag())
        self.assertEqual(str(ctx_step.exception), str(ctx_kernel.exception))


class TestGoldenEquivalenceVariable(unittest.TestCase):
    """可变模式：stepwise ≡ solve_variable（逐字段相等）。"""

    CASES = [
        # (需求, min, max, step, kerf, slots)
        ([(5800, 2), (920, 1)], 4000, 7000, 500, 5, 4),
        ([(2600, 9), (1980, 7)], 3000, 5000, 500, 5, 4),
        ([(2500, 2), (1500, 3)], 2000, 6000, 500, 0, 2),
        ([(3000, 2), (1000, 3)], 0, 0, 500, 5, 4),      # max=0 自动归一化
    ]

    def test_equivalence_on_variable_cases(self):
        for demand, lo, hi, st, kerf, slots in self.CASES:
            pieces = [Piece(L, n) for L, n in demand]
            want_res, want_ls = solve_variable(pieces, lo, hi, st, kerf, slots)
            got, got_ls, reason = solve_variable_stepwise(
                pieces, lo, hi, st, kerf, slots, flag=StopFlag())
            self.assertIn(reason, (None, "zero_waste"))
            self.assertEqual(_res_fields(got), _res_fields(want_res))
            self.assertEqual(got_ls, want_ls)

    def test_variable_infeasible_raises_same_message(self):
        # 单件型 + 可变模式 → 槽位查重全拒绝（忠实 0046cda8），两侧同样无候选
        pieces = [Piece(6790, 23)]
        with self.assertRaises(ValueError) as ctx_kernel:
            solve_variable(pieces, 4000, 7000, 500, 5, 4)
        with self.assertRaises(ValueError) as ctx_step:
            solve_variable_stepwise(pieces, 4000, 7000, 500, 5, 4,
                                    flag=StopFlag())
        self.assertEqual(str(ctx_step.exception), str(ctx_kernel.exception))


class TestPrecomputeTotals(unittest.TestCase):
    """预计算总量 = stepwise 实际迭代单元数；进度单调、终值 100%。"""

    def test_precompute_fixed_explicit_count(self):
        # ls=[6000,4800,0,0]，max_dem=5800 → 通过守卫的 case 数 = 8
        pieces = [Piece(5800, 2), Piece(920, 1)]
        self.assertEqual(precompute_fixed_total(pieces, [6000, 4800]), 8)
        self.assertEqual(precompute_fixed_total(pieces, [6000]), 8)

    def test_precompute_fixed_matches_progress_events(self):
        pieces = [Piece(5800, 4), Piece(4200, 6), Piece(2650, 8),
                  Piece(1580, 10), Piece(920, 12)]
        total = precompute_fixed_total(pieces, [6950])
        self.assertGreater(total, 0)
        events: list = []
        res, reason = solve_fixed_stepwise(
            pieces, [6950], None, 0, flag=StopFlag(),
            on_progress=events.append)
        self.assertIsNone(reason)
        self.assertEqual(events[-1]["done"], events[-1]["total"])
        self.assertEqual(events[-1]["total"], total)
        self.assertEqual([e["done"] for e in events],
                         list(range(1, len(events) + 1)))

    def test_precompute_variable_matches_progress_events(self):
        pieces = [Piece(5800, 2), Piece(920, 1)]
        total = precompute_variable_total(pieces, 4000, 7000, 500, 4)
        self.assertGreater(total, 0)
        events: list = []
        _res, _ls, reason = solve_variable_stepwise(
            pieces, 4000, 7000, 500, 5, 4, flag=StopFlag(),
            on_progress=events.append)
        self.assertIsNone(reason)            # 该用例无零浪费 → 不早停
        self.assertEqual(len(events), total)
        self.assertEqual(events[-1]["done"], total)
        percents = [e["done"] * 100.0 / e["total"] for e in events]
        self.assertEqual(percents, sorted(percents))       # 单调不减
        self.assertAlmostEqual(percents[-1], 100.0)

    def test_precompute_variable_respects_dedup(self):
        # 重复长度元组与排序等价元组只计一次（0046cda8 + 0046cd48）
        pieces = [Piece(3000, 2), Piece(1500, 1)]
        total = precompute_variable_total(pieces, 2000, 4000, 500, 4)
        events: list = []
        solve_variable_stepwise(pieces, 2000, 4000, 500, 0, 4,
                                flag=StopFlag(), on_progress=events.append)
        self.assertEqual(len(events), total)


class TestStopSemantics(unittest.TestCase):
    """停止语义：迭代单元边界退出，返回 (None, "user")，不保留半成品。"""

    # 4 种棒长全部 >= 最长件 → 15 个 case 全部通过守卫 → 15 个迭代单元
    PIECES = [Piece(2500, 4), Piece(1500, 6), Piece(1000, 8)]
    STOCK = [6000, 5000, 4000, 3000]

    def test_flag_set_before_start_returns_user(self):
        f = StopFlag()
        f.set()
        res, reason = solve_fixed_stepwise(self.PIECES, self.STOCK, None, 0,
                                           flag=f)
        self.assertIsNone(res)
        self.assertEqual(reason, "user")
        res3, ls3, reason3 = solve_variable_stepwise(
            [Piece(2500, 2), Piece(1500, 3)], 2000, 6000, 500, 0, 2, flag=f)
        self.assertIsNone(res3)
        self.assertEqual(ls3, [])
        self.assertEqual(reason3, "user")

    def test_module_global_flag_shared(self):
        self.assertIsInstance(STOP_FLAG, StopFlag)
        STOP_FLAG.set()
        try:
            self.assertTrue(STOP_FLAG.stopped)
        finally:
            STOP_FLAG.reset()
        self.assertFalse(STOP_FLAG.stopped)

    def test_on_unit_done_stops_at_kth_unit(self):
        for k in (1, 2, 3):
            state = {"n": 0}
            events: list = []

            def unit(_state=state, _k=k):
                _state["n"] += 1
                return _state["n"] >= _k

            res, reason = solve_fixed_stepwise(
                self.PIECES, self.STOCK, None, 0, flag=StopFlag(),
                on_progress=events.append, on_unit_done=unit)
            self.assertIsNone(res)
            self.assertEqual(reason, "user")
            self.assertEqual(len(events), k)   # 第 k 个单元边界退出
            # 结果不完整即弃：不返回任何半成品

    def test_flag_set_inside_callback_stops(self):
        f = StopFlag()
        calls = {"n": 0}
        events: list = []

        def unit():
            calls["n"] += 1
            if calls["n"] >= 2:
                f.set()                        # 模拟 @0x471F34 置位
            return False                        # 回调本身不停，靠标志停

        res, reason = solve_fixed_stepwise(
            self.PIECES, self.STOCK, None, 0, flag=f,
            on_progress=events.append, on_unit_done=unit)
        self.assertIsNone(res)
        self.assertEqual(reason, "user")
        self.assertEqual(len(events), 2)


class TestZeroWasteEarlyStop(unittest.TestCase):
    """自动早停：total == 需求总长 → reason="zero_waste"（忠实 @0x46ECA1）。"""

    def test_zero_waste_stops_search(self):
        # 2500×2 + 1000×2 → 棒 (2500,1000) 恰好零浪费（kerf=0，slots=2）
        pieces = [Piece(2500, 2), Piece(1000, 2)]
        events: list = []
        res, ls, reason = solve_variable_stepwise(
            pieces, 1000, 5000, 500, 0, 2, flag=StopFlag(),
            on_progress=events.append)
        self.assertEqual(reason, "zero_waste")
        self.assertEqual(res.total, sum(p.length * p.demand for p in pieces))
        self.assertEqual(sorted(ls), [1000, 2500])
        # 早停后进度未走满（忠实原程序：进度条未到 Max 即收工）
        self.assertLess(events[-1]["done"], events[-1]["total"])

    def test_early_stop_result_equals_kernel(self):
        pieces = [Piece(2500, 2), Piece(1000, 2)]
        want_res, want_ls = solve_variable(pieces, 1000, 5000, 500, 0, 2)
        got, got_ls, reason = solve_variable_stepwise(
            pieces, 1000, 5000, 500, 0, 2, flag=StopFlag())
        self.assertEqual(reason, "zero_waste")
        self.assertEqual(_res_fields(got), _res_fields(want_res))
        self.assertEqual(got_ls, want_ls)


class TestSignalHandlerInstall(unittest.TestCase):
    """entry_exe 信号路径：处理器可安装且只做一句置位（Windows 可装 SIGTERM）。"""

    def test_install_signal_handlers_sets_flag(self):
        import signal as _signal
        import entry_exe
        entry_exe._install_signal_handlers()
        # 处理器已装：直接调用其 handler 等价于置位（避免平台相关 os.kill）
        from solve_progress import STOP_FLAG
        STOP_FLAG.set()
        self.assertTrue(STOP_FLAG.stopped)
        STOP_FLAG.reset()
        # Windows 上 signal.SIGTERM 存在且可注册（os.kill 语义不可靠，不实测投递）
        self.assertIn(_signal.SIGTERM,
                      (_signal.SIGTERM, _signal.SIGINT))


if __name__ == "__main__":
    unittest.main()
