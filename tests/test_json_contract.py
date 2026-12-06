# -*- coding: utf-8 -*-
"""JSON 契约与协议模式测试（架构设计 §3.2/§3.3 冻结稿 + §7.1 A 通道 5-8 项）。

覆盖：
- 协议行白名单 + 顺序（@META 首行、@RESULT 为最后数据行、@DONE 收尾）；
- §3.3 JSON schema 必备键 / spec / stock_candidates(降序) / demand_total /
  waste_tag / utilization 小数 / summary.stock_summary / failed_groups；
- JSON 全文（文件 + stdout）不得出现「新增」二字；
- 失败组 error 非空且含分模式提示；
- 向后兼容：无 --out / --out xlsx / .txt 行为与收口前一致；
- --progress-file 边车文件（追加写、UTF-8、含 @RESULT 以外的全部协议行）；
- 停止语义（SIGTERM 优雅路径的进程内等价）：@DONE stopped、退出码 3；
- 自动早停转发 @EARLY_STOP zero_waste（M6）；
- run_pipeline 结果与 solve_multi 编排层等价。
"""

import json
import os
import sys
import tempfile
import unittest
from io import StringIO
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

import multi_profile                                                 # noqa: E402
from multi_profile import (SolveConfig, run_pipeline,                # noqa: E402
                           read_input, solve_multi)

PROTOCOL_TOKENS = multi_profile.PROTOCOL_TOKENS


def _write_spec_input(path):
    """spec 模式输入：1 个可解组 + 1 个全断货失败组（分模式提示）。"""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "型材汇总"
    ws.append(["型材编号", "型材名称", "型材规格", "切割长度",
               "型材数量", "切割角度", "型材颜色"])
    ws.append(["A1", "立柱", "120x120 3.0", 5800, 2, "90/90", "黑色"])
    ws.append(["A1", "立柱", "120x120 3.0", 920, 1, "90/90", "黑色"])
    ws.append(["B1", "横梁", "断货规格X", 3000, 2, "90/90", "白色"])
    lib = wb.create_sheet("规格库")
    lib.append(["型材规格", "来料长度", "状态", "备注"])
    lib.append(["120x120 3.0", 7000, "断货", "客户断货"])
    lib.append(["120x120 3.0", 6000, "在售", ""])
    lib.append(["120x120 3.0", 4800, "在售", ""])
    lib.append(["断货规格X", 6000, "断货", ""])
    wb.save(path)


def _write_zero_waste_csv(path):
    """可变模式零浪费用例：2500×2 + 1000×2 → (2500,1000) 恰好收工。"""
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write("型材编号,型材名称,切割长度,型材数量,切割角度,型材颜色\n")
        fh.write("A1,件,2500,2,90/90,白\n")
        fh.write("A1,件,1000,2,90/90,白\n")


def _run_cli(args):
    """子进程跑 CLI（协议/传统均可），返回 (stdout, stderr, rc)。"""
    import subprocess
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONPATH=ROOT)
    p = subprocess.run([sys.executable, "multi_profile.py"] + args,
                       capture_output=True, cwd=ROOT, env=env, timeout=300)
    return (p.stdout.decode("utf-8", "replace"),
            p.stderr.decode("utf-8", "replace"), p.returncode)


def _parse_protocol(stdout):
    """stdout → [(token, body_str)]；同时校验行首记号白名单。"""
    lines = [ln for ln in stdout.splitlines() if ln.strip()]
    out = []
    for ln in lines:
        token = ln.split(" ", 1)[0]
        if not ln.startswith("@") or token not in PROTOCOL_TOKENS:
            raise AssertionError("协议白名单违规行: %r" % ln)
        out.append((token, ln.split(" ", 1)[1] if " " in ln else ""))
    return out


class TestProtocolAndJsonContract(unittest.TestCase):
    """协议模式端到端：spec 模式含一个失败组。"""

    @classmethod
    def setUpClass(cls):
        cls._td = tempfile.TemporaryDirectory()
        td = cls._td.name
        cls.input = os.path.join(td, "输入.xlsx")
        cls.out_json = os.path.join(td, "方案.json")
        cls.prog = os.path.join(td, "prog.txt")
        _write_spec_input(cls.input)
        out, err, rc = _run_cli([cls.input, "--mode", "spec", "--kerf", "5",
                                 "--out", cls.out_json,
                                 "--progress-file", cls.prog])
        cls.stdout, cls.stderr, cls.rc = out, err, rc
        cls.lines = _parse_protocol(out)
        cls.tokens = [t for t, _ in cls.lines]
        with open(cls.out_json, "r", encoding="utf-8") as fh:
            cls.file_text = fh.read()
        cls.payload = json.loads(cls.file_text)

    @classmethod
    def tearDownClass(cls):
        cls._td.cleanup()

    def test_exit_code_and_token_whitelist(self):
        # B1（2026-12-06）：输入含 1 个失败组 → 退出码 4；@DONE 仍为 ok（VBA 只看协议）
        self.assertEqual(self.rc, 4, self.stderr)
        self.assertEqual(json.loads(self.lines[-1][1]), {"status": "ok"})
        # setUpClass 的 _parse_protocol 已断言白名单
        self.assertTrue(self.lines)

    def test_meta_first_result_last_data_line(self):
        self.assertEqual(self.tokens[0], "@META")
        self.assertEqual(self.tokens[-1], "@DONE")
        self.assertEqual(self.tokens[-2], "@RESULT")   # @RESULT 为最后数据行
        meta = json.loads(self.lines[0][1])
        self.assertEqual(meta["version"], "1.1")
        self.assertEqual(meta["mode"], "spec")
        self.assertEqual(meta["groups"], 2)
        self.assertGreater(meta["total_units"], 0)

    def test_done_ok_and_result_parses_equal_file(self):
        done = json.loads(self.lines[-1][1])
        self.assertEqual(done, {"status": "ok"})
        result = json.loads(self.lines[-2][1])
        self.assertEqual(result, self.payload)         # @RESULT ≡ JSON 文件

    def test_group_lines_and_progress(self):
        groups = [json.loads(b) for t, b in self.lines if t == "@GROUP"]
        self.assertEqual([g["status"] for g in groups], ["ok", "fail"])
        self.assertEqual([g["index"] for g in groups], [1, 2])
        progs = [json.loads(b) for t, b in self.lines if t == "@PROGRESS"]
        self.assertTrue(progs)
        percents = [p["percent"] for p in progs]
        self.assertEqual(percents, sorted(percents))          # 单调
        self.assertAlmostEqual(percents[-1], 100.0)           # 终值 100
        meta_total = json.loads(self.lines[0][1])["total_units"]
        self.assertEqual(progs[-1]["done"], meta_total)
        self.assertEqual(progs[-1]["total"], meta_total)
        for p in progs:
            self.assertEqual(set(p), {"group", "group_total", "done",
                                      "total", "percent"})

    def test_json_schema_top_level(self):
        p = self.payload
        self.assertEqual(set(p), {"version", "config", "warnings",
                                  "groups", "summary", "layout"})
        self.assertEqual(p["version"], "1.1")
        cfg = p["config"]
        self.assertEqual(set(cfg), {"mode", "kerf", "stock_lengths",
                                    "max_bars", "min_len", "max_len",
                                    "step", "slots", "remnant_threshold"})
        self.assertEqual(cfg["mode"], "spec")

    def test_layout_patch_attached(self):
        """T26：payload["layout"] = layout_patch(build_model(payload))，
        版式补丁随 JSON 下发（VBA modApply.ApplySheetPatch 消费）。"""
        import cutter_layout
        self.assertEqual(
            self.payload["layout"],
            cutter_layout.layout_patch(
                cutter_layout.build_model(self.payload,
                                          kerf=self.payload["config"]["kerf"])))
        patch = self.payload["layout"]
        self.assertEqual(set(patch), {"col_widths", "row_heights", "merges",
                                      "cells", "borders", "page", "view"})
        self.assertEqual(set(patch["page"]), {
            "orientation", "paper", "fit_width", "fit_height", "center_h",
            "margins", "title_rows", "area", "footer", "footer_font",
            "footer_size"})
        self.assertEqual(patch["view"], {"gridlines": False, "zoom": 70})
        self.assertEqual(patch["page"]["orientation"], "landscape")
        self.assertTrue(patch["page"]["area"].startswith("A1:H"))
        self.assertTrue(patch["cells"])                 # 至少标题等非空单元格
        for rec in patch["cells"]:
            self.assertIn(rec["a"], ("left", "center", "right"))
            self.assertGreaterEqual(rec["c"], 1)
            self.assertLessEqual(rec["c"], 8)
        for b in patch["borders"]:
            for edge in b["e"].values():
                self.assertIn(edge, ("thin", "thin_gray", "medium", "thick"))

    def test_group_fields(self):
        ok = self.payload["groups"][0]
        self.assertEqual(set(ok), {"index", "name", "number", "color",
                                   "spec", "mode", "stock_candidates", "demand",
                                   "error", "used_lengths", "total_bars",
                                   "material_total", "demand_total",
                                   "utilization", "bars"})
        self.assertEqual(ok["mode"], "spec")                   # 组实际模式（含行级覆盖）
        self.assertEqual(ok["spec"], "120x120 3.0")            # spec 模式必填
        self.assertEqual(ok["stock_candidates"], [6000, 4800])  # 降序
        self.assertEqual(ok["demand"], {"5800": 2, "920": 1})   # 字符串键
        self.assertIsNone(ok["error"])
        self.assertEqual(ok["demand_total"], 5800 * 2 + 920)
        self.assertIsInstance(ok["utilization"], float)         # 小数
        self.assertTrue(0 < ok["utilization"] <= 1.0)
        bar = ok["bars"][0]
        self.assertEqual(set(bar), {"text", "bar_len", "times", "waste",
                                    "waste_tag", "keys"})
        self.assertIn(bar["waste_tag"], ("余料", "废料", ""))
        for k in bar["keys"]:
            self.assertEqual(len(k), 3)                # [长度, 角度, 件数]
            self.assertIsInstance(k[0], int)
            self.assertIsInstance(k[2], int)
        # 需求逐件覆盖：keys 件数合计 == demand
        got = {}
        for b in ok["bars"]:
            for L, _a, n in b["keys"]:
                got[L] = got.get(L, 0) + n * b["times"]
        self.assertEqual(got, {5800: 2, 920: 1})

    def test_failed_group_fields_with_mode_hint(self):
        bad = self.payload["groups"][1]
        self.assertIsNotNone(bad["error"])
        self.assertIn("断货", bad["error"])             # spec 分模式提示
        self.assertEqual(bad["bars"], [])
        fg = self.payload["summary"]["failed_groups"]
        self.assertEqual(len(fg), 1)
        self.assertEqual(fg[0]["index"], 2)
        self.assertEqual(fg[0]["name"], "横梁")
        self.assertEqual(fg[0]["reason"], bad["error"])

    def test_summary_fields(self):
        s = self.payload["summary"]
        self.assertEqual(set(s), {"groups", "ok", "failed", "material_total",
                                  "demand_total_ok", "utilization",
                                  "stock_summary", "failed_groups"})
        self.assertEqual((s["groups"], s["ok"], s["failed"]), (2, 1, 1))
        self.assertIsInstance(s["utilization"], float)
        self.assertEqual(s["material_total"],
                         self.payload["groups"][0]["material_total"])
        # stock_summary = 提料单数据源：与 groups[] 方案聚合一致
        ss = {(e["spec"], e["bar_len"]): (e["bars"], e["piece_len_total"])
              for e in s["stock_summary"]}
        self.assertTrue(ss)
        expect = {}
        for b in self.payload["groups"][0]["bars"]:
            k = (self.payload["groups"][0]["spec"], b["bar_len"])
            n, pl = expect.get(k, (0, 0))
            expect[k] = (n + b["times"],
                         pl + b["times"] * sum(L * c for L, _a, c in b["keys"]))
        self.assertEqual(ss, expect)

    def test_warnings_contain_out_of_stock_hint(self):
        ws = self.payload["warnings"]
        self.assertTrue(any("7000" in w and "剔除" in w for w in ws))

    def test_no_new_mark_anywhere(self):
        """硬约束：JSON 全文任何字段不得出现「新增」二字（含 stdout 协议行）。"""
        self.assertNotIn("新增", self.file_text)
        self.assertNotIn("新增", self.stdout)
        for t, b in self.lines:                       # 逐字段再扫一遍
            self.assertNotIn("新增", t)
            self.assertNotIn("新增", b)

    def test_progress_file_sidecar(self):
        """--progress-file：UTF-8 追加写，尾部无半行；含 @RESULT 以外的全部协议行。

        A2 整改（2026-12-06）：@RESULT 不写边车——结果本体落 --out 文件，
        VBA 轮询不消费该行，边车体积与结果大小解耦。"""
        self.assertTrue(os.path.exists(self.prog))
        with open(self.prog, "rb") as fh:
            raw = fh.read()
        text = raw.decode("utf-8")
        self.assertTrue(text.endswith("\n"))          # 尾部无半行
        side = _parse_protocol(text)
        self.assertNotIn("@RESULT", [t for t, _ in side])
        self.assertEqual(side, [ln for ln in self.lines if ln[0] != "@RESULT"])


class TestBackwardCompat(unittest.TestCase):
    """无 --out / --out xlsx / .txt：行为与收口前一致（报表走 stdout）。"""

    @classmethod
    def setUpClass(cls):
        cls._td = tempfile.TemporaryDirectory()
        td = cls._td.name
        cls.input = os.path.join(td, "输入.xlsx")
        _write_spec_input(cls.input)

    @classmethod
    def tearDownClass(cls):
        cls._td.cleanup()

    def test_no_out_prints_report(self):
        out, err, rc = _run_cli([self.input, "--mode", "spec", "--kerf", "5"])
        self.assertEqual(rc, 4, err)              # 输入含失败组 → 4（B1）
        self.assertIn("模式: 规格选型", out)
        self.assertIn("=== 汇总", out)
        self.assertFalse(any(ln.startswith("@") for ln in out.splitlines()))
        self.assertIn("[告警]", err)                  # 告警走 stderr（既有行为）

    def test_out_xlsx_unchanged(self):
        p = os.path.join(self._td.name, "方案.xlsx")
        out, err, rc = _run_cli([self.input, "--mode", "spec", "--kerf", "5",
                                 "--out", p])
        self.assertEqual(rc, 4, err)              # 输入含失败组 → 4（B1）
        self.assertIn("模式: 规格选型", out)           # 报表仍走 stdout
        self.assertFalse(any(ln.startswith("@") for ln in out.splitlines()))
        self.assertIn("已写出", err)
        from openpyxl import load_workbook
        wb = load_workbook(p)
        self.assertIn("优化方案", wb.sheetnames)

    def test_out_txt_unchanged(self):
        p = os.path.join(self._td.name, "方案.txt")
        out, err, rc = _run_cli([self.input, "--mode", "spec", "--kerf", "5",
                                 "--out", p])
        self.assertEqual(rc, 4, err)              # 输入含失败组 → 4（B1）
        with open(p, "r", encoding="utf-8") as fh:
            # Windows stdout 管道为 \r\n，统一换行后比对（文件 = stdout 报表）
            self.assertEqual(fh.read().replace("\r\n", "\n"),
                             out.replace("\r\n", "\n"))

    def test_progress_file_absent_by_default(self):
        """未传 --progress-file 时协议模式不产生边车文件。"""
        td = self._td.name
        before = set(os.listdir(td))
        out, err, rc = _run_cli([self.input, "--mode", "spec", "--kerf", "5",
                                 "--out", os.path.join(td, "r2.json")])
        self.assertEqual(rc, 4, err)              # 输入含失败组 → 4（B1）
        new = set(os.listdir(td)) - before
        self.assertEqual(new, {"r2.json"})


class TestEarlyStopForwarding(unittest.TestCase):
    """M6：可变模式零浪费自动早停 → @EARLY_STOP reason=zero_waste。"""

    def test_early_stop_line_emitted(self):
        with tempfile.TemporaryDirectory() as td:
            csv_in = os.path.join(td, "零浪费.csv")
            out_json = os.path.join(td, "方案.json")
            _write_zero_waste_csv(csv_in)
            out, err, rc = _run_cli([csv_in, "--mode", "variable",
                                     "--min", "1000", "--max", "5000",
                                     "--step", "500", "--kerf", "0",
                                     "--out", out_json])
            self.assertEqual(rc, 0, err)
            lines = _parse_protocol(out)
            early = [(t, b) for t, b in lines if t == "@EARLY_STOP"]
            self.assertEqual(len(early), 1)
            self.assertEqual(json.loads(early[0][1]),
                             {"group": 1, "reason": "zero_waste"})
            with open(out_json, encoding="utf-8") as fh:
                payload = json.load(fh)
            self.assertEqual(payload["groups"][0]["error"], None)
            self.assertEqual(payload["summary"]["ok"], 1)


class TestStopSemanticsMainLevel(unittest.TestCase):
    """优雅停止（SIGTERM 路径的进程内等价）：@DONE stopped、退出码 3、无 @RESULT。"""

    def _run_main(self, argv, capture_err=True):
        import contextlib
        buf_out, buf_err = StringIO(), StringIO()
        with contextlib.redirect_stdout(buf_out), \
                contextlib.redirect_stderr(buf_err):
            rc = multi_profile.main(argv)
        return rc, buf_out.getvalue(), buf_err.getvalue()

    def _spec_argv(self, td, out_json=None):
        inp = os.path.join(td, "输入.xlsx")
        _write_spec_input(inp)
        argv = [inp, "--mode", "spec", "--kerf", "5"]
        if out_json:
            argv += ["--out", out_json]
        return argv

    def test_protocol_mode_stopped(self):
        """标志恒置位 → 组边界收敛退出：@DONE stopped，退出码 3。"""

        class _AlwaysStop:
            def set(self):
                pass

            def reset(self):
                pass                                 # run_pipeline 入口 reset 不生效

            @property
            def stopped(self):
                return True

        with tempfile.TemporaryDirectory() as td:
            out_json = os.path.join(td, "方案.json")
            argv = self._spec_argv(td, out_json)
            with mock.patch.object(multi_profile, "STOP_FLAG", _AlwaysStop()):
                rc, out, _err = self._run_main(argv)
            self.assertEqual(rc, 3)
            lines = _parse_protocol(out)
            self.assertEqual(lines[-1][0], "@DONE")
            self.assertEqual(json.loads(lines[-1][1]), {"status": "stopped"})
            self.assertNotIn("@RESULT", [t for t, _ in lines])
            self.assertFalse(os.path.exists(out_json))   # 结果不完整即弃，不写文件

    def test_protocol_mode_stopped_mid_group(self):
        """第一个迭代单元后停止 → @GROUP status=stopped。"""
        import contextlib
        flag_calls = {"n": 0}

        class _StopAfterEnter:
            def set(self):
                pass

            def reset(self):
                pass

            @property
            def stopped(self):
                return flag_calls["n"] >= 1

        orig = multi_profile.solve_fixed_stepwise

        def wrapped(*a, **k):
            flag_calls["n"] += 1
            return orig(*a, **k)

        with tempfile.TemporaryDirectory() as td:
            out_json = os.path.join(td, "方案.json")
            argv = self._spec_argv(td, out_json)
            with mock.patch.object(multi_profile, "STOP_FLAG",
                                   _StopAfterEnter()), \
                    mock.patch.object(multi_profile, "solve_fixed_stepwise",
                                      wrapped), \
                    contextlib.redirect_stdout(StringIO()) as buf_out, \
                    contextlib.redirect_stderr(StringIO()):
                rc = multi_profile.main(argv)
            self.assertEqual(rc, 3)
            lines = _parse_protocol(buf_out.getvalue())
            groups = [json.loads(b) for t, b in lines if t == "@GROUP"]
            self.assertEqual(groups[0]["status"], "stopped")
            self.assertEqual(json.loads(lines[-1][1]), {"status": "stopped"})

    def test_legacy_mode_stopped(self):
        """传统路径（无 --out）+ 停止标志 → 提示并退出码 3，无协议行。"""
        with tempfile.TemporaryDirectory() as td:
            argv = self._spec_argv(td)
            with mock.patch.object(multi_profile, "STOP_FLAG",
                                   _AlwaysStopLocal()):
                rc, out, err = self._run_main(argv)
            self.assertEqual(rc, 3)
            self.assertFalse(any(ln.startswith("@")
                                 for ln in out.splitlines()))
            self.assertIn("停止", err)


class _AlwaysStopLocal:
    def set(self):
        pass

    def reset(self):
        pass

    @property
    def stopped(self):
        return True


class TestPipelineMatchesSolveMulti(unittest.TestCase):
    """run_pipeline（步进求解）与 solve_multi（直接内核）编排层等价。"""

    def test_fixed_mode_equivalence(self):
        with tempfile.TemporaryDirectory() as td:
            csv_in = os.path.join(td, "输入.csv")
            with open(csv_in, "w", encoding="utf-8", newline="") as fh:
                fh.write("型材编号,型材名称,切割长度,型材数量,切割角度,型材颜色\n")
                fh.write("A1,边框,5800,4,90/45,白\n")
                fh.write("A1,边框,1580,10,90/90,白\n")
                fh.write("B1,中梃,2600,9,90/90,灰\n")
            args = multi_profile._build_parser().parse_args(
                [csv_in, "--mode", "fixed", "--stock", "6950", "--kerf", "0"])
            pr = run_pipeline(args)
            rows, _ = read_input(csv_in)
            ref = solve_multi(rows, SolveConfig(mode="fixed",
                                                stock_lengths=[6950],
                                                kerf=0))
        self.assertEqual(len(pr.results), len(ref))
        for a, b in zip(pr.results, ref):
            self.assertEqual(a.group.key, b.group.key)
            self.assertEqual(a.error, b.error)
            self.assertEqual(a.material_total, b.material_total)
            self.assertEqual(a.total_bars, b.total_bars)
            self.assertEqual(a.used_lengths, b.used_lengths)
            self.assertEqual(
                {k: list(v) for k, v in a.res.patterns.items()},
                {k: list(v) for k, v in b.res.patterns.items()})
        # JSON 侧 demand/候选/提料汇总一致性
        self.assertEqual(pr.payload["groups"][0]["stock_candidates"],
                         [6950])
        self.assertEqual(pr.payload["summary"]["ok"], len(ref))


if __name__ == "__main__":
    unittest.main()
