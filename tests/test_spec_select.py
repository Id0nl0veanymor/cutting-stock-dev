# -*- coding: utf-8 -*-
"""R-S1 规格库与型材选料测试（契约见《二创任务规划与交接.md》§1/§3）。"""

import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from spec_library import (STATUS_OK, STATUS_OUT, SpecLibrary,           # noqa: E402
                          load_spec_library, persist_spec_library,
                          resolve_group_stock)
from multi_profile import (ProfileRow, SolveConfig, format_multi_report,  # noqa: E402
                           solve_group, solve_multi, write_excel, group_rows)


def _lib(rows):
    """(规格, 长度, 状态) 元组列表 -> SpecLibrary。"""
    lib = SpecLibrary()
    for spec, L, st in rows:
        lib.entries.setdefault(spec, {})[L] = st
    return lib


class TestLibraryLoad(unittest.TestCase):

    def test_load_from_csv_with_status(self):
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "规格库.csv")
            with open(p, "w", encoding="utf-8-sig") as fh:
                fh.write("型材规格,来料长度,状态,备注\n"
                         "120x120 3.0,7000,断货,缺货中\n"
                         "120x120 3.0,6000,在售,\n"
                         "120x120 3.0,4800,,\n"          # 空状态 = 在售
                         "120x60 2.0,6000,在售,\n")
            lib, warns = load_spec_library(p)
        self.assertEqual(warns, [])
        self.assertEqual(lib.available("120x120 3.0"), [6000, 4800])
        self.assertEqual(lib.out_of_stock("120x120 3.0"), [7000])
        self.assertEqual(lib.available("120x60 2.0"), [6000])
        self.assertFalse(lib.known("不存在"))

    def test_load_skips_bad_rows_with_warning(self):
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "规格库.csv")
            with open(p, "w", encoding="utf-8-sig") as fh:
                fh.write("型材规格,来料长度,状态\n"
                         "S1,abc,在售\n"       # 长度坏 → 跳过 + 告警
                         "S1,6000,在售\n")
            lib, warns = load_spec_library(p)
        self.assertEqual(len(warns), 1)
        self.assertEqual(lib.available("S1"), [6000])

    def test_missing_file_returns_empty(self):
        lib, warns = load_spec_library(None)
        self.assertEqual(lib.entries, {})
        lib2, _ = load_spec_library("Z:/不存在/路径.xlsx")
        self.assertEqual(lib2.entries, {})


class TestResolve(unittest.TestCase):

    def test_known_spec_excludes_out_of_stock(self):
        lib = _lib([("S1", 7000, STATUS_OUT), ("S1", 6000, STATUS_OK),
                    ("S1", 4800, STATUS_OK)])
        warns = []
        self.assertEqual(resolve_group_stock("S1", "", lib, warns),
                         [6000, 4800])
        self.assertTrue(any("7000" in w for w in warns))

    def test_unknown_spec_defaults_6000_and_marks_new(self):
        lib = SpecLibrary()
        warns = []
        lens = resolve_group_stock("新型材X", "", lib, warns)
        self.assertEqual(lens, [6000])
        self.assertIn("新型材X", lib.new_specs)
        self.assertTrue(lib.known("新型材X"))
        self.assertTrue(any("默认登记" in w for w in warns))
        self.assertFalse(any("新增" in w for w in warns))   # C5：源头不再生成该词

    def test_override_wins_including_out_of_stock_with_warn(self):
        lib = _lib([("S1", 7000, STATUS_OUT), ("S1", 6000, STATUS_OK)])
        warns = []
        lens = resolve_group_stock("S1", "7000,6000", lib, warns)
        self.assertEqual(lens, [7000, 6000])
        self.assertTrue(any("断货" in w for w in warns))

    def test_override_bad_format_raises(self):
        lib = _lib([("S1", 6000, STATUS_OK)])
        with self.assertRaises(ValueError):
            resolve_group_stock("S1", "abc", lib, [])

    def test_all_out_of_stock_raises(self):
        lib = _lib([("S1", 6000, STATUS_OUT)])
        with self.assertRaises(ValueError):
            resolve_group_stock("S1", "", lib, [])

    def test_more_than_four_candidates_raises(self):
        lib = _lib([("S1", L, STATUS_OK) for L in (9000, 8000, 7000, 6000, 4800)])
        with self.assertRaises(ValueError):
            resolve_group_stock("S1", "", lib, [])

    def test_empty_spec_raises_clear_error(self):
        """A5（2026-12-06）：空规格 + 无覆盖 → 唯一准确报错；
        不再先打「已默认登记 6000」假告警、随后又以「未得到候选来料」失败。"""
        warns = []
        with self.assertRaises(ValueError) as cm:
            resolve_group_stock("", "", SpecLibrary(), warns)
        self.assertIn("未填写型材规格", str(cm.exception))
        self.assertEqual(warns, [])

    def test_empty_spec_with_override_still_rescues(self):
        """A5：空规格但行级覆盖非空 → 覆盖救急路径保持可用。"""
        lens = resolve_group_stock("", "6000,4800", SpecLibrary(), [])
        self.assertEqual(lens, [6000, 4800])


class TestSpecKeyNorm(unittest.TestCase):
    """T19（2026-11-29 用户确认）：规格键大小写/空格归一，匹配不区分 x/X。"""

    def test_known_and_available_case_insensitive(self):
        lib = _lib([("120x120 2.0", 6000, STATUS_OK)])
        self.assertTrue(lib.known("120X120 2.0"))
        self.assertEqual(lib.available("120X120 2.0"), [6000])

    def test_case_diff_no_false_new_registration(self):
        # 需求行 120X120 2.0 vs 库中 120x120 2.0：不再误判新型材默认 6000
        lib = _lib([("120x120 2.0", 6000, STATUS_OK)])
        warns = []
        self.assertEqual(resolve_group_stock("120X120 2.0", "", lib, warns),
                         [6000])
        self.assertEqual(lib.new_specs, [])
        self.assertFalse(any("新增" in w for w in warns))

    def test_out_of_stock_still_excluded_case_diff(self):
        lib = _lib([("120X120 2.0", 7000, STATUS_OUT),
                    ("120X120 2.0", 6000, STATUS_OK)])
        warns = []
        self.assertEqual(resolve_group_stock("120x120 2.0", "", lib, warns),
                         [6000])
        self.assertTrue(any("7000" in w for w in warns))

    def test_register_new_idempotent_across_case(self):
        lib = _lib([("S1", 6000, STATUS_OK)])
        lib.register_new("s1")
        lib.register_new("S1 ")
        self.assertEqual(list(lib.entries.keys()), ["S1"])
        self.assertEqual(lib.new_specs, [])

    def test_norm_key_space_and_fullwidth(self):
        from spec_library import norm_spec_key
        self.assertEqual(norm_spec_key("120X120  2.0"),
                         norm_spec_key("120x120 2.0"))
        self.assertEqual(norm_spec_key("120x120\u30002.0"),
                         norm_spec_key("120x120 2.0"))
        self.assertEqual(norm_spec_key(None), "")
        self.assertEqual(norm_spec_key(""), "")


class TestSpecModeSolving(unittest.TestCase):

    def _rows(self, *tuples):
        return [ProfileRow(number=n, name=n, length=L, qty=q,
                           angle=a, color=c, spec=s)
                for (n, L, q, a, c, s) in tuples]

    def test_spec_mode_per_group_stock(self):
        rows = self._rows(
            ("A1", 3600, 1, "", "灰", "120x120 3.0"),
            ("A1", 2500, 2, "", "灰", "120x120 3.0"),
            ("B1", 6000, 2, "", "白", "120x60 2.0"),
        )
        cfg = SolveConfig(mode="spec", kerf=0)
        stock = {("灰", "A1"): [5000, 4000], ("白", "B1"): [6000]}
        results = solve_multi(rows, cfg, group_stock=stock)
        self.assertTrue(all(r.error is None for r in results),
                        [r.error for r in results])
        self.assertEqual(results[0].material_total, 9000)   # 3600→4000 棒
        self.assertEqual(results[1].material_total, 12000)

    def test_spec_mode_single_piece_type_fixed_length_works(self):
        # 逆向内核可变模式对单件型无解（槽位查重）；spec 模式给定尺后正常
        rows = self._rows(("C1", 6790, 23, "", "黑", "压条黑"))
        cfg = SolveConfig(mode="spec", kerf=5)
        results = solve_multi(rows, cfg, group_stock={("黑", "C1"): [7000]})
        self.assertTrue(results[0].error is None, results[0].error)
        self.assertEqual(results[0].material_total, 23 * 7000)

    def test_empty_stock_yields_error_not_crash(self):
        rows = self._rows(("D1", 3000, 1, "", "灰", "S1"))
        cfg = SolveConfig(mode="spec", kerf=5)
        g = group_rows(rows)[("灰", "D1")]
        gres = solve_group(g, cfg, stock=[])
        self.assertIsNotNone(gres.error)


class TestDisplay(unittest.TestCase):

    def _rows(self):
        return [ProfileRow(number="A1", name="柱", length=3000, qty=2,
                           color="灰", spec="S1")]

    def test_waste_label_threshold(self):
        rows = [ProfileRow(number="A1", name="柱", length=3000, qty=3,
                           color="灰", spec="S1")]     # 第 3 件落单根 → 余料 3000
        cfg = SolveConfig(mode="spec", kerf=0, remnant_threshold=500)
        stock = {("灰", "A1"): [6000]}
        results = solve_multi(rows, cfg, group_stock=stock)
        report = format_multi_report(results, cfg)
        # 3 根 3000：一根切 2 件余 0，一根切 1 件余 3000 → 余料
        self.assertIn("余料 3000（余料）", report)
        self.assertIn("模式: 规格选型", report)
        # 阈值调高后同样的余料标为废料
        cfg2 = SolveConfig(mode="spec", kerf=0, remnant_threshold=5000)
        report2 = format_multi_report(
            solve_multi(rows, cfg2, group_stock=stock), cfg2)
        self.assertIn("余料 3000（废料）", report2)

    def test_output_excel_has_no_new_mark(self):
        """输出报表不携带「新增」标记（标记只存在于规格库）。"""
        rows = self._rows()
        cfg = SolveConfig(mode="spec", kerf=0)
        results = solve_multi(rows, cfg, group_stock={("灰", "A1"): [6000]})
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "方案.xlsx")
            write_excel(results, cfg, p)
            from openpyxl import load_workbook
            wb = load_workbook(p)
            texts = [str(v) for ws in wb.worksheets
                     for row in ws.iter_rows(values_only=True)
                     for v in row if v is not None]
        self.assertFalse(any("新增" in t for t in texts))


class TestPersist(unittest.TestCase):

    def test_persist_appends_new_specs_marked(self):
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "输入.xlsx")
            from openpyxl import Workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "规格库"
            ws.append(["型材规格", "来料长度", "状态", "备注", "新增"])
            ws.append(["旧规格", 6000, "在售", "", None])
            wb.save(p)

            lib, _ = load_spec_library(p)
            warns = []
            resolve_group_stock("旧规格", "", lib, warns)
            resolve_group_stock("新材料Y", "", lib, warns)   # 触发新登记 6000
            msg = persist_spec_library(p, lib)
            self.assertIsNone(msg)

            lib2, _ = load_spec_library(p)
            self.assertEqual(lib2.available("旧规格"), [6000])   # 原行未动
            self.assertEqual(lib2.available("新材料Y"), [6000])  # 追加成功
            from openpyxl import load_workbook
            ws2 = load_workbook(p)["规格库"]
            new_rows = [r for r in ws2.iter_rows(min_row=2, values_only=True)
                        if r[0] == "新材料Y"]
            self.assertEqual(len(new_rows), 1)
            self.assertEqual(new_rows[0][4], "是")               # 新增=是
            old_rows = [r for r in ws2.iter_rows(min_row=2, values_only=True)
                        if r[0] == "旧规格"]
            self.assertIsNone(old_rows[0][4])                    # 旧行无标记

    def test_persist_skipped_for_csv(self):
        lib = SpecLibrary()
        lib.register_new("X")
        msg = persist_spec_library("foo.csv", lib)
        self.assertIn("未持久化", msg)


if __name__ == "__main__":
    unittest.main()
