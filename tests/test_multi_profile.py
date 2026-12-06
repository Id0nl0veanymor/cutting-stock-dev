# -*- coding: utf-8 -*-
"""multi_profile 的回归测试：分组/角度/合并/多组一次运行，对齐 VBA 语义。"""
import importlib.util
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from multi_profile import (ProfileRow, SolveConfig, expand_bars, format_multi_report,
                           group_rows, read_input, solve_group, solve_multi)
from cutting_stock import Piece

REF_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "reference", "xlam_阳光房易画")


def _rows(*tuples_):
    return [ProfileRow(number=n, name=na, length=L, qty=q, angle=a, color=c)
            for n, na, L, q, a, c in tuples_]


class TestGrouping(unittest.TestCase):
    def test_group_by_color_and_number_insertion_order(self):
        """同编号不同颜色 → 两组；组序 = 首次出现顺序（VBA 字典插入序）。"""
        rows = _rows(
            ("A1", "边框", 3000, 2, "90/45", "白色"),
            ("B1", "中梃", 2000, 1, "90/90", "灰色"),
            ("A1", "边框", 1500, 3, "90/90", "白色"),   # 同组追加
            ("A1", "边框", 4000, 1, "90/90", "灰色"),   # 同编号不同色 → 新组
        )
        groups = group_rows(rows)
        self.assertEqual(list(groups.keys()), [("白色", "A1"), ("灰色", "B1"),
                                               ("灰色", "A1")])
        g0 = groups[("白色", "A1")]
        self.assertEqual(g0.demand, {3000: 2, 1500: 3})
        self.assertEqual(g0.name, "边框")

    def test_same_length_different_angles_merge(self):
        """同长度不同角度合并进同一长度桶；角度按行序入队（模块2:100-116）。"""
        rows = _rows(
            ("A1", "边框", 2556, 2, "90/45", "白"),
            ("A1", "边框", 2556, 3, "90/90", "白"),
            ("A1", "边框", 1300, 1, "45/45", "白"),
        )
        g = group_rows(rows)[("白", "A1")]
        self.assertEqual(g.demand, {2556: 5, 1300: 1})
        self.assertEqual(g.angles[2556], ["90/45", "90/45", "90/90", "90/90", "90/90"])
        self.assertEqual(g.angles[1300], ["45/45"])


class TestAngles(unittest.TestCase):
    def test_angle_lifo_in_plan(self):
        """角度后进先出：先放置的件取队尾角度（VBA 模块2:149）。"""
        rows = _rows(("A1", "件", 3000, 2, "angA", "白"),
                     ("A1", "件", 3000, 2, "angB", "白"))
        g = group_rows(rows)[("白", "A1")]
        self.assertEqual(g.demand, {3000: 4})
        self.assertEqual(g.angles[3000], ["angA", "angA", "angB", "angB"])
        cfg = SolveConfig(mode="fixed", stock_lengths=[6000], kerf=0)
        gres = solve_group(g, cfg)
        bars = expand_bars(gres, 0)
        # 4 件 3000 → 2 根 6000，每根 2 件；每根先放队尾角度
        # 第一根文本 3000[angB]×2、第二根 3000[angA]×2，文本不同 → 2 个方案
        self.assertEqual([b.times for b in bars], [1, 1])
        self.assertEqual(bars[0].text, "3000[angB]×2")
        self.assertEqual(bars[1].text, "3000[angA]×2")

    def test_no_angle_key_format(self):
        """角度为空 → 键格式不带方括号。"""
        rows = _rows(("A1", "件", 3000, 2, "", "白"))
        g = group_rows(rows)[("白", "A1")]
        gres = solve_group(g, SolveConfig(mode="fixed", stock_lengths=[6000],
                                          max_bars=None, kerf=0))
        bars = expand_bars(gres, 0)
        self.assertEqual(bars[0].text, "3000×2")


class TestSolveMulti(unittest.TestCase):
    DEMO = _rows(
        ("FQ-001-001", "边框", 5800, 4, "90/45", "白色"),
        ("FQ-001-001", "边框", 4200, 6, "90/90", "白色"),
        ("FQ-001-001", "边框", 2650, 8, "45/45", "白色"),
        ("FQ-001-001", "边框", 1580, 10, "90/90", "白色"),
        ("FQ-001-001", "边框", 920, 12, "90/90", "白色"),
        ("YH-T8006A", "中梃", 2600, 9, "90/90", "灰色"),
        ("YH-T8006A", "中梃", 1980, 7, "90/90", "灰色"),
        ("GH-GT14801", "角柱", 5050, 2, "45/45", "白色"),
        ("GH-GT14801", "角柱", 3300, 4, "45/45", "白色"),
    )

    def test_one_run_three_groups(self):
        """一次运行输出 3 组结果（用户纠偏的核心需求）。"""
        cfg = SolveConfig(mode="fixed", stock_lengths=[6950], kerf=0)
        results = solve_multi(self.DEMO, cfg)
        self.assertEqual(len(results), 3)
        self.assertEqual([r.group.key for r in results],
                         [("白色", "FQ-001-001"), ("灰色", "YH-T8006A"),
                          ("白色", "GH-GT14801")])
        for r in results:
            self.assertIsNone(r.error)
            self.assertTrue(r.bars)
            # 需求精确覆盖
            got = {}
            for b in r.bars:
                for (L, _a), n in b.keys.items():
                    got[L] = got.get(L, 0) + n * b.times
            self.assertEqual(got, dict(r.group.demand))

    def test_failed_group_does_not_block_others(self):
        """某组无解 → 该组报错，其余组照常出结果。"""
        rows = self.DEMO + _rows(("BAD-01", "超长件", 9000, 1, "", "白"))
        cfg = SolveConfig(mode="fixed", stock_lengths=[6950], kerf=0)
        results = solve_multi(rows, cfg)
        by_key = {r.group.key: r for r in results}
        self.assertIsNotNone(by_key[("白", "BAD-01")].error)
        self.assertIsNone(by_key[("白色", "FQ-001-001")].error)

    def test_variable_mode_multi(self):
        """可变长度模式下多组一次运行。"""
        cfg = SolveConfig(mode="variable", kerf=5, min_len=4000,
                          max_len=7000, step=500)
        results = solve_multi(self.DEMO, cfg)
        self.assertEqual(len(results), 3)
        for r in results:
            self.assertIsNone(r.error)
            self.assertTrue(r.used_lengths)
            self.assertGreater(r.utilization, 0.5)

    def test_variable_single_type_group_reports_error(self):
        """
        可变模式 + 组内只有 1 种件型 → 内核无候选（忠实还原 Delphi：
        槽位下界全部被顶到同一值 → 重复槽位被 @0046cda8 拒绝）。
        编排层要求：该组报错，不影响其他组。
        """
        rows = self.DEMO + _rows(("SOLO-1", "单件型", 6790, 23, "", "白"))
        cfg = SolveConfig(mode="variable", kerf=5, min_len=4000,
                          max_len=7000, step=500)
        results = solve_multi(rows, cfg)
        solo = next(r for r in results if r.group.number == "SOLO-1")
        self.assertIsNotNone(solo.error)
        self.assertIsNone(next(r for r in results
                               if r.group.number == "FQ-001-001").error)
        # 汇总不把失败组计入利用率
        text = format_multi_report(results, cfg)
        self.assertIn("成功 3 / 失败", text)

    def test_report_contains_all_groups(self):
        cfg = SolveConfig(mode="fixed", stock_lengths=[6950], kerf=0)
        text = format_multi_report(solve_multi(self.DEMO, cfg), cfg)
        for token in ("边框", "中梃", "角柱", "FQ-001-001", "切割方案:", "汇总"):
            self.assertIn(token, text)


class TestVbaCrossCheck(unittest.TestCase):
    """与 optimizer_port（VBA 逐行复刻）交叉核对分组语义。

    B4（2026-12-06）：reference/ 已被 .gitignore 排除（第三方商业插件还原源码，
    不入库），干净克隆缺该文件时跳过而非 error——本地有则照常交叉核对。"""

    @unittest.skipUnless(
        os.path.exists(os.path.join(REF_DIR, "optimizer_port.py")),
        "需要本地 reference/xlam_阳光房易画/optimizer_port.py（已 gitignore，仅本地参考）")
    def test_group_order_and_demand_match_vba_port(self):
        spec = importlib.util.spec_from_file_location(
            "optimizer_port", os.path.join(REF_DIR, "optimizer_port.py"))
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)

        vba_rows = [
            ("FQ-001-001", "边框", 5800, 4, "90/45", "白色"),
            ("FQ-001-001", "边框", 4200, 6, "90/90", "白色"),
            ("YH-T8006A", "中梃", 2600, 9, "90/90", "灰色"),
            ("YH-T8006A", "中梃", 2600, 2, "45/45", "灰色"),
            ("GH-GT14801", "角柱", 5050, 2, "45/45", "白色"),
        ]
        vba_out = mod.optimize(vba_rows, verbose=False)
        vba_order = [r["材料"] for r in vba_out]          # "颜色/编号"

        ours = solve_multi(_rows(*vba_rows),
                           SolveConfig(mode="fixed", stock_lengths=[6950], kerf=0))
        our_order = ["%s/%s" % (r.group.color, r.group.number) for r in ours]
        self.assertEqual(our_order, vba_order)
        # 同长度不同角度合并：中梃 2600 的 9+2 = 11 件进同一长度桶（2600/90/90 与 2600/45/45）
        zhong = next(r for r in ours if r.group.number == "YH-T8006A")
        self.assertEqual(zhong.group.demand, {2600: 11})


class TestInput(unittest.TestCase):
    def test_read_csv(self):
        import tempfile
        csv_path = os.path.join(tempfile.gettempdir(), "_mp_test.csv")
        with open(csv_path, "w", encoding="gbk", newline="") as fh:
            fh.write("型材编号,型材名称,切割长度,型材数量,切割角度,型材颜色\n")
            fh.write("A1,边框,3000,2,90/45,白色\n")
            fh.write("A1,边框,2000.6,1,90/90,白色\n")     # 非整数长度 → 取整+告警
        rows, warns = read_input(csv_path)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0].length, 3000)
        self.assertEqual(rows[1].length, 2001)             # round(2000.6)
        self.assertTrue(any("2000.6" in w for w in warns))
        os.remove(csv_path)


class TestDefaults(unittest.TestCase):
    def test_solve_config_default_mode_is_spec(self):
        self.assertEqual(SolveConfig().mode, "spec")

    def test_cli_default_mode_is_spec(self):
        from multi_profile import _build_parser
        args = _build_parser().parse_args(["dummy.xlsx"])
        self.assertEqual(args.mode, "spec")


class TestModeOverride(unittest.TestCase):
    """行级「优化模式」覆盖（用户 2026-11-28）：组级覆盖全局模式。"""

    def test_norm_mode_override_aliases(self):
        from multi_profile import norm_mode_override
        self.assertEqual(norm_mode_override(""), "")
        self.assertEqual(norm_mode_override("规格选型"), "spec")
        self.assertEqual(norm_mode_override("spec"), "spec")
        self.assertEqual(norm_mode_override("固定"), "fixed")
        self.assertEqual(norm_mode_override("可变"), "variable")
        self.assertEqual(norm_mode_override("步长"), "variable")
        self.assertEqual(norm_mode_override(" nonsense "), "")

    def test_override_variable_wins_over_global_spec(self):
        """全局 spec + 行级「可变」→ 该组按可变模式求解（不消费候选来料）。"""
        rows = [ProfileRow(number="A1", name="件", length=5000, qty=2,
                           angle="", color="白", mode_override="可变")]
        cfg = SolveConfig(mode="spec", kerf=0, min_len=4000,
                          max_len=7000, step=500)
        results = solve_multi(rows, cfg, group_stock={("白", "A1"): []})
        self.assertEqual(len(results), 1)
        r = results[0]
        self.assertIsNone(r.error)
        self.assertEqual(r.mode, "variable")
        self.assertEqual([b.bar_len for b in r.bars], [5000])

    def test_no_override_follows_global_spec(self):
        """无覆盖 → 跟随全局 spec，使用提供的候选来料。"""
        rows = [ProfileRow(number="A1", name="件", length=5000, qty=2,
                           angle="", color="白")]
        cfg = SolveConfig(mode="spec", kerf=0, min_len=4000,
                          max_len=7000, step=500)
        results = solve_multi(rows, cfg, group_stock={("白", "A1"): [6000]})
        self.assertIsNone(results[0].error)
        self.assertEqual(results[0].mode, "spec")
        self.assertEqual([b.bar_len for b in results[0].bars], [6000])

    def test_override_fixed_wins_over_global_variable(self):
        """全局 variable + 行级「固定」→ 该组按固定模式用全局来料长度。"""
        rows = [ProfileRow(number="A1", name="件", length=5000, qty=2,
                           angle="", color="白", mode_override="固定")]
        cfg = SolveConfig(mode="variable", kerf=0, min_len=4000,
                          max_len=7000, step=500, stock_lengths=[6000])
        results = solve_multi(rows, cfg)
        self.assertIsNone(results[0].error)
        self.assertEqual(results[0].mode, "fixed")
        self.assertEqual([b.bar_len for b in results[0].bars], [6000])

    def test_invalid_override_warns_and_follows_global(self):
        """无法识别的行级值 → 告警并跟随全局。"""
        from multi_profile import _group_mode_map
        rows = [ProfileRow(number="A1", name="件", length=5000, qty=2,
                           angle="", color="白", mode_override="abc")]
        cfg = SolveConfig(mode="spec", kerf=0)
        warns: list = []
        modes = _group_mode_map(rows, cfg, warns)
        self.assertEqual(modes[("白", "A1")], "spec")
        self.assertTrue(any("无法识别" in w for w in warns))

    def test_conflicting_overrides_warn_and_first_wins(self):
        """T20（2026-12-06）：同组多行填了不同的行级「优化模式」→ 明确告警，
        生效语义保持「首条非空」不变。"""
        from multi_profile import _group_mode_map
        rows = [
            ProfileRow(number="A1", name="件", length=5000, qty=1,
                       angle="", color="白", mode_override="可变"),
            ProfileRow(number="A1", name="件", length=3000, qty=1,
                       angle="", color="白", mode_override="固定"),
            ProfileRow(number="A1", name="件", length=2000, qty=1,
                       angle="", color="白"),
        ]
        cfg = SolveConfig(mode="spec", kerf=0)
        warns: list = []
        modes = _group_mode_map(rows, cfg, warns)
        self.assertEqual(modes[("白", "A1")], "variable")   # 首条非空生效
        self.assertTrue(any("冲突" in w and "可变" in w for w in warns))

    def test_same_override_repeated_no_conflict_warning(self):
        """同组多行填相同模式 → 不告警。"""
        from multi_profile import _group_mode_map
        rows = [
            ProfileRow(number="A1", name="件", length=5000, qty=1,
                       angle="", color="白", mode_override="可变"),
            ProfileRow(number="A1", name="件", length=3000, qty=1,
                       angle="", color="白", mode_override="variable"),
        ]
        cfg = SolveConfig(mode="spec", kerf=0)
        warns: list = []
        modes = _group_mode_map(rows, cfg, warns)
        self.assertEqual(modes[("白", "A1")], "variable")
        self.assertFalse(any("冲突" in w for w in warns))

    def test_report_shows_row_override(self):
        """报告在该组头部标注行级优化模式。"""
        rows = [ProfileRow(number="A1", name="件", length=5000, qty=2,
                           angle="", color="白", mode_override="可变")]
        cfg = SolveConfig(mode="spec", kerf=0, min_len=4000,
                          max_len=7000, step=500)
        results = solve_multi(rows, cfg, group_stock={("白", "A1"): []})
        text = format_multi_report(results, cfg)
        self.assertIn("行级优化模式: 可变", text)


class TestStockOverrideModeScope(unittest.TestCase):
    """A3 残留整改（2026-12-06）：行级「来料规格」只在规格选型模式生效。"""

    def _run_fixed_with_override(self):
        import tempfile
        from multi_profile import _build_parser, run_pipeline
        with tempfile.TemporaryDirectory() as td:
            csv_path = os.path.join(td, "输入.csv")
            with open(csv_path, "w", encoding="utf-8", newline="") as fh:
                fh.write("型材编号,型材名称,切割长度,型材数量,切割角度,型材颜色,来料规格\n")
                fh.write('A1,边框,5800,2,90/90,白,"6000,4800"\n')
            args = _build_parser().parse_args(
                [csv_path, "--mode", "fixed", "--stock", "6950", "--kerf", "0"])
            return run_pipeline(args, lambda *a: None)

    def test_fixed_mode_override_ignored_with_explicit_warning(self):
        """固定模式下来料覆盖不生效：按全局棒长求解，且给出「已忽略」提示、
        不再出现「覆盖优先，已照用」假告警。"""
        pr = self._run_fixed_with_override()
        g = pr.payload["groups"][0]
        self.assertEqual(g["mode"], "fixed")
        self.assertEqual(g["used_lengths"], [6950])
        self.assertEqual(g["stock_candidates"], [6950])
        self.assertTrue(any("已忽略" in w and "来料规格" in w
                            for w in pr.payload["warnings"]))
        self.assertFalse(any("覆盖优先" in w or "照用" in w
                             for w in pr.payload["warnings"]))

    def test_spec_mode_override_still_effective(self):
        """规格选型模式下覆盖保持原语义（旧表兼容读取，救急路径不变）。"""
        import tempfile
        from multi_profile import _build_parser, run_pipeline
        with tempfile.TemporaryDirectory() as td:
            csv_path = os.path.join(td, "输入.csv")
            with open(csv_path, "w", encoding="utf-8", newline="") as fh:
                fh.write("型材编号,型材名称,型材规格,切割长度,型材数量,"
                         "切割角度,型材颜色,来料规格\n")
                fh.write('A1,边框,规格S1,5000,2,90/90,白,"6000,4800"\n')
            args = _build_parser().parse_args(
                [csv_path, "--mode", "spec", "--kerf", "0"])
            pr = run_pipeline(args, lambda *a: None)
        g = pr.payload["groups"][0]
        self.assertEqual(g["mode"], "spec")
        self.assertEqual(g["stock_candidates"], [6000, 4800])
        self.assertEqual(g["used_lengths"], [6000, 4800])
        self.assertIsNone(g["error"])


class TestUpdateSpecLibFlag(unittest.TestCase):
    """A4（2026-12-06）：xlsx 通道默认只读，显式 --update-spec-lib 才写回输入文件。"""

    def _make_input(self, td):
        from openpyxl import Workbook
        p = os.path.join(td, "输入.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "型材汇总"
        ws.append(["型材编号", "型材名称", "型材规格", "切割长度",
                   "型材数量", "切割角度", "型材颜色"])
        ws.append(["A1", "边框", "新规格Z", 5000, 2, "90/90", "白"])
        wb.save(p)
        return p

    def _run_main(self, argv):
        import contextlib
        import io
        from multi_profile import main
        with contextlib.redirect_stdout(io.StringIO()), \
                contextlib.redirect_stderr(io.StringIO()):
            return main(argv)

    def test_default_readonly_does_not_touch_input(self):
        """默认只读：新登记规格只进内存，不新建/改写输入文件的「规格库」表。"""
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            p = self._make_input(td)
            self.assertEqual(self._run_main([p, "--mode", "spec", "--kerf", "0"]), 0)
            from openpyxl import load_workbook
            wb = load_workbook(p)
            self.assertNotIn("规格库", wb.sheetnames)

    def test_flag_writes_back(self):
        """显式 --update-spec-lib：规格库表写回输入文件（新登记规格标注）。"""
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            p = self._make_input(td)
            self.assertEqual(self._run_main(
                [p, "--mode", "spec", "--kerf", "0", "--update-spec-lib"]), 0)
            from openpyxl import load_workbook
            wb = load_workbook(p)
            self.assertIn("规格库", wb.sheetnames)


class TestStockLimitValidation(unittest.TestCase):
    """B2（2026-12-06）：固定模式来料超过内核 4 槽位 → 入口显式报错（rc=2），
    不再被 [0]*(4-len) 静默丢弃。"""

    def test_more_than_four_stock_rejected(self):
        import tempfile
        from multi_profile import main
        with tempfile.TemporaryDirectory() as td:
            csv_path = os.path.join(td, "输入.csv")
            with open(csv_path, "w", encoding="utf-8", newline="") as fh:
                fh.write("型材编号,型材名称,切割长度,型材数量,切割角度,型材颜色\n")
                fh.write("A1,件,3000,2,90/90,白\n")
            import contextlib
            import io
            with contextlib.redirect_stdout(io.StringIO()), \
                    contextlib.redirect_stderr(io.StringIO()) as err:
                rc = main([csv_path, "--mode", "fixed", "--stock",
                           "9000", "8000", "7000", "6000", "4800", "--kerf", "0"])
        self.assertEqual(rc, 2)
        self.assertIn("最多 4 种", err.getvalue())

    def test_four_stock_still_accepted(self):
        """恰好 4 种 → 正常求解（rc=0，无失败组）。"""
        import tempfile
        from multi_profile import main
        with tempfile.TemporaryDirectory() as td:
            csv_path = os.path.join(td, "输入.csv")
            with open(csv_path, "w", encoding="utf-8", newline="") as fh:
                fh.write("型材编号,型材名称,切割长度,型材数量,切割角度,型材颜色\n")
                fh.write("A1,件,3000,2,90/90,白\n")
            import contextlib
            import io
            with contextlib.redirect_stdout(io.StringIO()), \
                    contextlib.redirect_stderr(io.StringIO()):
                rc = main([csv_path, "--mode", "fixed", "--stock",
                           "9000", "8000", "7000", "6000", "--kerf", "0"])
        self.assertEqual(rc, 0)


if __name__ == "__main__":
    unittest.main()
