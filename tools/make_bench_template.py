# -*- coding: utf-8 -*-
"""
生成 bench/测试数据.xlsx 模板（用户直接在此填表，无需看文档）

用法：
    python tools/make_bench_template.py            # 生成模板（已存在则不覆盖）
    python tools/make_bench_template.py --force    # 强制重新生成
    python tools/make_bench_template.py --demo      # 生成并预填两个官方示例
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

BENCH_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "bench")
XLSX = os.path.join(BENCH_DIR, "测试数据.xlsx")

CASE_COLUMNS = ["case_id", "mode", "kerf", "stock_lengths", "max_bars",
                "var_min", "var_max", "var_step", "var_slots",
                "expected_total", "notes"]
DEMAND_COLUMNS = ["case_id", "length", "demand"]

CASE_HELP = [
    ("case_id", "用例唯一标识", "必填", "例：demo1、real_工字钢_01"),
    ("mode", "求解模式", "必填", "fixed=固定原料规格 / variable=可变原料长度"),
    ("kerf", "切割宽度(锯缝)mm", "选填", "默认 0；原程序界面叫「切割宽度」"),
    ("stock_lengths", "原料长度(mm)", "fixed 必填", "逗号分隔，最多 4 种。例：3000,4000,5000,6000"),
    ("max_bars", "每种原料的「需要根数」上限", "选填", "逗号分隔，数量须与 stock_lengths 一致；留空=不限（原程序空白读作 9999）"),
    ("var_min", "可变模式：最小原料长", "variable 选填", "留空=0 表示自动"),
    ("var_max", "可变模式：最大原料长", "variable 选填", "留空=0 表示自动（按最长件向上取整）"),
    ("var_step", "可变模式：步长(单位长)", "variable 选填", "默认 500；例 500 / 250 / 100"),
    ("var_slots", "可变模式：原料长度种类数", "variable 选填", "1..4，默认 4。注意官方例子2 实际是 2"),
    ("expected_total", "已知的总原料长度(mm)", "选填", "填了就会自动校验结果；留空则本次运行生成基线并回写"),
    ("notes", "备注", "选填", "任意说明，例：来自 2026-11 车间实测"),
]

DEMAND_HELP = [
    ("case_id", "所属用例", "必填", "必须与「用例清单」里的 case_id 完全一致"),
    ("length", "零件长度(mm)", "必填", "正整数"),
    ("demand", "该长度的根数", "必填", "非负整数；0 视为不参与求解"),
]

# 官方示例（与原程序逐行对拍一致那两个），可作 sanity check
DEMO_CASES = [
    ["demo1", "fixed", 0, "3000,4000,5000,6000", "8,36,,", "", "", "", "", 212000,
     "原程序「例子1」：总长 212000 = 36×5000 + 8×4000，全零余料"],
    ["demo2", "variable", 5, "", "", 3000, 9000, 500, 2, 67000,
     "原程序「例子2」：选中 [7500, 5500]，总长 67000（注意 slots=2 不是 4）"],
]
DEMO_DEMANDS = [
    ["demo1", 3800, 22], ["demo1", 3750, 11], ["demo1", 3700, 11],
    ["demo1", 1300, 9], ["demo1", 1250, 9], ["demo1", 1200, 18],
    ["demo1", 300, 2], ["demo1", 250, 2], ["demo1", 200, 4],
    ["demo2", 5150, 6], ["demo2", 3000, 2], ["demo2", 2495, 2],
    ["demo2", 2345, 4], ["demo2", 1555, 6], ["demo2", 1405, 4], ["demo2", 345, 2],
]


def build(with_demo: bool = False):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("需要 openpyxl：pip install openpyxl")
        return None

    wb = Workbook()

    # ---- 说明 ----
    ws = wb.active
    ws.title = "说明"
    ws["A1"] = "一维下料优化 · 基准测试数据模板"
    ws["A1"].font = Font(bold=True, size=14)
    rows = [
        "",
        "填表方式：",
        "  1) 在「用例清单」表填一行一个用例（每个用例一行，不要合并单元格）",
        "  2) 在「需求明细」表填一行一种零件，用 case_id 关联到用例",
        "  3) 保存后运行：python tools/bench_run.py",
        "",
        "约定：",
        "  · 长度单位一律 mm，内部不换算",
        "  · max_bars 留空 = 不限（原程序把空白读作 9999，实现按不限处理）",
        "  · mode=fixed 用 stock_lengths；mode=variable 用 var_min/var_max/var_step/var_slots",
        "  · expected_total 留空也可以：首次运行会生成基线，下次即可自动校验",
        "",
        "注意：",
        "  · 原程序需求表上限 15 种件型（16 行含表头）；本实现不受此限，可多填",
        "  · 同一长度出现多行不会被合并，与原程序行为一致",
    ]
    for i, t in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=t)
    ws["A2"].font = Font(bold=True)

    # ---- 用例清单 ----
    wc = wb.create_sheet("用例清单")
    hdr_fill = PatternFill("solid", fgColor="DCE6F1")
    for j, name in enumerate(CASE_COLUMNS, start=1):
        c = wc.cell(row=1, column=j, value=name)
        c.font = Font(bold=True)
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center")
    for j, name in enumerate(CASE_COLUMNS, start=1):
        wc.cell(row=2, column=j, value="(%s)" % name).font = Font(color="808080", italic=True)
    if with_demo:
        for i, r in enumerate(DEMO_CASES, start=3):
            for j, v in enumerate(r, start=1):
                wc.cell(row=i, column=j, value=v)
    for j, name in enumerate(CASE_COLUMNS, start=1):
        wc.column_dimensions[get_column_letter(j)].width = max(12, len(name) + 4)

    # ---- 需求明细 ----
    wd = wb.create_sheet("需求明细")
    for j, name in enumerate(DEMAND_COLUMNS, start=1):
        c = wd.cell(row=1, column=j, value=name)
        c.font = Font(bold=True)
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center")
    for j, name in enumerate(DEMAND_COLUMNS, start=1):
        wd.cell(row=2, column=j, value="(%s)" % name).font = Font(color="808080", italic=True)
    if with_demo:
        for i, r in enumerate(DEMO_DEMANDS, start=3):
            for j, v in enumerate(r, start=1):
                wd.cell(row=i, column=j, value=v)
    for j, name in enumerate(DEMAND_COLUMNS, start=1):
        wd.column_dimensions[get_column_letter(j)].width = max(14, len(name) + 4)

    # ---- 列说明 ----
    wh = wb.create_sheet("列说明")
    for j, h in enumerate(["列名", "中文含义", "必填性", "说明"], start=1):
        c = wh.cell(row=1, column=j, value=h)
        c.font = Font(bold=True)
        c.fill = hdr_fill
    r = 2
    for name, cn, req, desc in CASE_HELP:
        wh.cell(row=r, column=1, value=name)
        wh.cell(row=r, column=2, value=cn)
        wh.cell(row=r, column=3, value=req)
        wh.cell(row=r, column=4, value=desc)
        r += 1
    r += 1
    wh.cell(row=r, column=1, value="—— 需求明细 ——").font = Font(bold=True)
    r += 1
    for name, cn, req, desc in DEMAND_HELP:
        wh.cell(row=r, column=1, value=name)
        wh.cell(row=r, column=2, value=cn)
        wh.cell(row=r, column=3, value=req)
        wh.cell(row=r, column=4, value=desc)
        r += 1
    for j, w in enumerate([16, 22, 12, 62], start=1):
        wh.column_dimensions[get_column_letter(j)].width = w

    wb.save(XLSX)
    return XLSX


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    force = "--force" in argv
    demo = "--demo" in argv
    os.makedirs(BENCH_DIR, exist_ok=True)
    if os.path.exists(XLSX) and not force:
        print("模板已存在，未覆盖：%s\n（如需重建加 --force）" % XLSX)
        return 0
    path = build(with_demo=demo)
    if path is None:
        return 1
    print("已生成：%s%s" % (path, "（含两个官方示例）" if demo else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
