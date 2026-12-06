# -*- coding: utf-8 -*-
"""T29：--from-json 输入契约与 xlsx 契约黄金等价。

同一份数据分别走「xlsx 输入 + CLI config 参数」与「--from-json 自包含契约」，
断言：
  1. 退出码符合预期（全成功 0 / 部分失败 4，B1 整改 2026-12-06）；
  2. 两个 --out 写出的 result.json payload 逐字段深等；
  3. stdout 协议行（token + body）序列完全一致。
覆盖 spec（断货失败组 + 行级覆盖 + 新型材）/ fixed / variable 三种模式。
"""
import json
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook

# C 契约规范列名（与 vba/modConfig COL_* 一致，命中 multi_profile 别名表）
COLS = ["型材编号", "型材名称", "型材规格", "切割长度", "型材数量",
        "切割角度", "型材颜色", "来料规格", "优化模式"]
SPEC_HDR = ["型材规格", "来料长度", "状态", "备注"]


def _write_xlsx(path, rows, spec_rows=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "型材汇总"
    ws.append(COLS)
    for r in rows:
        ws.append(r)
    if spec_rows is not None:
        lib = wb.create_sheet("规格库")
        lib.append(SPEC_HDR)
        for r in spec_rows:
            lib.append(r)
    wb.save(path)


def _write_json(path, config, rows, spec_lib=None):
    data = {"version": "1.0", "config": config,
            "rows": rows, "spec_library": spec_lib or []}
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False)


def _run_cli(args):
    import subprocess
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONPATH=ROOT)
    p = subprocess.run([sys.executable, "multi_profile.py"] + args,
                       capture_output=True, cwd=ROOT, env=env, timeout=300)
    return (p.stdout.decode("utf-8", "replace"),
            p.stderr.decode("utf-8", "replace"), p.returncode)


def _tokens(stdout):
    out = []
    for ln in stdout.splitlines():
        if not ln.strip():
            continue
        if " " in ln:
            t, b = ln.split(" ", 1)
        else:
            t, b = ln, ""
        out.append((t, b))
    return out


# ---- spec 模式：可解组 + 行级覆盖 + 全断货失败组 + 库中未登记新型材 ----
SPEC_ROWS = [
    ["A1", "立柱", "120x120 3.0", 5800, 2, "90/90", "黑色", "", ""],
    ["A1", "立柱", "120x120 3.0", 920, 1, "90/90", "黑色", "", ""],
    ["A1", "立柱", "120x120 3.0", 500, 1, "45/45", "黑色", "6000,4800", ""],
    ["B1", "横梁", "断货规格X", 3000, 2, "90/90", "白色", "", ""],
    ["C1", "斜撑", "未登记规格Y", 1200, 3, "90/90", "灰色", "", ""],
]
SPEC_JSON_ROWS = [
    {"number": "A1", "name": "立柱", "spec": "120x120 3.0", "length": 5800,
     "qty": 2, "angle": "90/90", "color": "黑色", "stock_override": "", "mode_override": ""},
    {"number": "A1", "name": "立柱", "spec": "120x120 3.0", "length": 920,
     "qty": 1, "angle": "90/90", "color": "黑色", "stock_override": "", "mode_override": ""},
    {"number": "A1", "name": "立柱", "spec": "120x120 3.0", "length": 500,
     "qty": 1, "angle": "45/45", "color": "黑色", "stock_override": "6000,4800", "mode_override": ""},
    {"number": "B1", "name": "横梁", "spec": "断货规格X", "length": 3000,
     "qty": 2, "angle": "90/90", "color": "白色", "stock_override": "", "mode_override": ""},
    {"number": "C1", "name": "斜撑", "spec": "未登记规格Y", "length": 1200,
     "qty": 3, "angle": "90/90", "color": "灰色", "stock_override": "", "mode_override": ""},
]
SPEC_LIB = [
    ["120x120 3.0", 7000, "断货", "客户断货"],
    ["120x120 3.0", 6000, "在售", ""],
    ["120x120 3.0", 4800, "在售", ""],
    ["断货规格X", 6000, "断货", ""],
]
SPEC_LIB_JSON = [
    {"spec": "120x120 3.0", "length": 7000, "status": "断货", "remark": "客户断货"},
    {"spec": "120x120 3.0", "length": 6000, "status": "在售", "remark": ""},
    {"spec": "120x120 3.0", "length": 4800, "status": "在售", "remark": ""},
    {"spec": "断货规格X", "length": 6000, "status": "断货", "remark": ""},
]
SPEC_CFG = {"mode": "spec", "kerf": 5, "remnant_threshold": 500,
            "stock_lengths": [], "max_bars": [],
            "min_len": 4000, "max_len": 7000, "step": 500, "slots": 4}

# ---- fixed 模式 ----
FIXED_ROWS = [
    ["F1", "件", "", 2500, 2, "90/90", "白", "", ""],
    ["F1", "件", "", 1000, 2, "90/90", "白", "", ""],
]
FIXED_JSON_ROWS = [
    {"number": "F1", "name": "件", "spec": "", "length": 2500, "qty": 2,
     "angle": "90/90", "color": "白", "stock_override": "", "mode_override": ""},
    {"number": "F1", "name": "件", "spec": "", "length": 1000, "qty": 2,
     "angle": "90/90", "color": "白", "stock_override": "", "mode_override": ""},
]
FIXED_CFG = {"mode": "fixed", "kerf": 5, "remnant_threshold": 500,
             "stock_lengths": [6000, 4800], "max_bars": [],
             "min_len": 4000, "max_len": 7000, "step": 500, "slots": 4}

# ---- variable 模式 ----
VAR_ROWS = [
    ["V1", "件", "", 2500, 2, "90/90", "白", "", ""],
    ["V1", "件", "", 1000, 2, "90/90", "白", "", ""],
]
VAR_JSON_ROWS = [
    {"number": "V1", "name": "件", "spec": "", "length": 2500, "qty": 2,
     "angle": "90/90", "color": "白", "stock_override": "", "mode_override": ""},
    {"number": "V1", "name": "件", "spec": "", "length": 1000, "qty": 2,
     "angle": "90/90", "color": "白", "stock_override": "", "mode_override": ""},
]
VAR_CFG = {"mode": "variable", "kerf": 5, "remnant_threshold": 500,
           "stock_lengths": [], "max_bars": [],
           "min_len": 4000, "max_len": 7000, "step": 500, "slots": 4}


class TestFromJsonGoldenEquivalence(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.td = self._td.name

    def tearDown(self):
        self._td.cleanup()

    def _assert_equivalent(self, label, build_xlsx, build_json, xlsx_extra,
                           expect_rc=0):
        xin = os.path.join(self.td, label + ".xlsx")
        jin = os.path.join(self.td, label + ".json")
        xout = os.path.join(self.td, label + "_xlsx_out.json")
        jout = os.path.join(self.td, label + "_json_out.json")
        xp = os.path.join(self.td, label + "_xlsx.txt")
        jp = os.path.join(self.td, label + "_json.txt")
        build_xlsx(xin)
        build_json(jin)

        xout_s, xerr, xrc = _run_cli(
            [xin] + xlsx_extra + ["--out", xout, "--progress-file", xp])
        jout_s, jerr, jrc = _run_cli(
            ["--from-json", jin, "--out", jout, "--progress-file", jp])

        self.assertEqual(xrc, expect_rc, "[%s] xlsx 通道 rc=%d\nstderr:\n%s"
                         % (label, xrc, xerr))
        self.assertEqual(jrc, expect_rc, "[%s] json 通道 rc=%d\nstderr:\n%s"
                         % (label, jrc, jerr))

        with open(xout, "r", encoding="utf-8") as fh:
            x_payload = json.load(fh)
        with open(jout, "r", encoding="utf-8") as fh:
            j_payload = json.load(fh)
        self.assertEqual(x_payload, j_payload,
                         "[%s] payload 不一致（xlsx vs json）" % label)

        # stdout 协议行序列完全一致
        self.assertEqual(_tokens(xout_s), _tokens(jout_s),
                         "[%s] 协议行序列不一致" % label)

    def test_spec_mode(self):
        # 含全断货失败组 → 部分失败退出码 4（B1，2026-12-06）
        self._assert_equivalent(
            "spec",
            lambda p: _write_xlsx(p, SPEC_ROWS, SPEC_LIB),
            lambda p: _write_json(p, SPEC_CFG, SPEC_JSON_ROWS, SPEC_LIB_JSON),
            ["--mode", "spec", "--kerf", "5", "--remnant", "500"],
            expect_rc=4)

    def test_fixed_mode(self):
        self._assert_equivalent(
            "fixed",
            lambda p: _write_xlsx(p, FIXED_ROWS),
            lambda p: _write_json(p, FIXED_CFG, FIXED_JSON_ROWS),
            ["--mode", "fixed", "--kerf", "5", "--remnant", "500",
             "--stock", "6000", "4800"])

    def test_variable_mode(self):
        self._assert_equivalent(
            "variable",
            lambda p: _write_xlsx(p, VAR_ROWS),
            lambda p: _write_json(p, VAR_CFG, VAR_JSON_ROWS),
            ["--mode", "variable", "--kerf", "5", "--remnant", "500",
             "--min", "4000", "--max", "7000", "--step", "500", "--slots", "4"])

    def test_rejects_unsupported_version(self):
        jin = os.path.join(self.td, "bad.json")
        jout = os.path.join(self.td, "bad_out.json")
        data = {"version": "9.9", "config": SPEC_CFG,
                "rows": SPEC_JSON_ROWS, "spec_library": SPEC_LIB_JSON}
        with open(jin, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False)
        _out, err, rc = _run_cli(["--from-json", jin, "--out", jout])
        self.assertNotEqual(rc, 0)
        self.assertIn("输入契约版本", err)


if __name__ == "__main__":
    unittest.main()
