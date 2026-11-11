# -*- coding: utf-8 -*-
"""
生成一组覆盖边界的验证用例，追加进 bench/测试数据.xlsx

这些用例用于「与原程序逐行对拍」，刻意覆盖：
  · 锯缝 > 0（demo1 是 0，锯缝是还原难点）
  · 单件型 / 两件型（极端稀疏）
  · 需要根数上限生效（max_bars 约束）
  · 短原料（放不下最长件 → 该 case 作废）
  · 重复长度（不合并）
  · 可变模式的 1/2/3/4 槽位
  · 需求恰好等于总长（零浪费早停）
  · 15 件型上限（原程序边界）

用法：
    python tools/make_test_cases.py            # 追加到 xlsx
    python tools/make_test_cases.py --list     # 只打印不写
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BENCH_DIR = os.path.join(ROOT, "bench")
XLSX = os.path.join(BENCH_DIR, "测试数据.xlsx")

# (case_id, mode, kerf, stock, maxbar, vmin, vmax, vstep, vslots, expected_total, notes)
#            pieces: [(length, demand), ...]
CASES = [
    # --- 锯缝 ---
    ("kerf5_simple", "fixed", 5, "6000", "", None, None, None, None, None,
     "锯缝 5：4×3000+4×1500=15000 需 2 根 6000",
     [(3000, 4), (1500, 4)]),
    # --- 稀疏 ---
    ("single_piece", "fixed", 0, "6000", "", None, None, None, None, None,
     "单件型：5 根 3000，5 根 6000",
     [(3000, 5)]),
    ("two_pieces", "fixed", 0, "5000,7000", "", None, None, None, None, None,
     "两件型 + 两种原料",
     [(4000, 3), (2500, 2)]),
    # --- 根数上限生效 ---
    ("maxbar_limit", "fixed", 0, "6000", "2", None, None, None, None, None,
     "需要根数上限=2：8 根 3000 只能切 2 根 6000 → 该 case 作废",
     [(3000, 8)]),
    # --- 短原料 ---
    ("short_stock", "fixed", 0, "3000,6000", "", None, None, None, None, None,
     "3000 短于最长件 5000 → 该子集作废，只用 6000",
     [(5000, 2)]),
    # --- 重复长度（原程序不合并）---
    ("dup_length", "fixed", 0, "6000", "", None, None, None, None, None,
     "同长度两行，原程序不合并 → 两个同长模式",
     [(2000, 3), (2000, 2)]),
    # --- 可变模式各槽位 ---
    ("var_slots1", "variable", 5, "", "", 3000, 9000, 500, 1, None,
     "可变模式 1 槽位",
     [(5150, 2), (3000, 2)]),
    ("var_slots3", "variable", 5, "", "", 3000, 9000, 500, 3, None,
     "可变模式 3 槽位",
     [(5150, 2), (3000, 2), (1555, 4)]),
    # --- 零浪费（总长 == 需求总长）---
    ("zero_waste", "fixed", 0, "6000", "", None, None, None, None, None,
     "3 根 6000 恰好装满：2×3000 与 4×1500 交错",
     [(3000, 2), (1500, 4)]),
    # --- 15 件型边界 ---
    ("fifteen_types", "fixed", 0, "6000", "", None, None, None, None, None,
     "15 种件型（原程序上限）",
     [(100 + 137 * i, 2) for i in range(15)]),
    # --- 单片模式（无锯缝）---
    ("single_cut", "fixed", 5, "6000", "", None, None, None, None, None,
     "单片模式：件数=1 → 0 道锯缝",
     [(5000, 3)]),
]


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    list_only = "--list" in argv

    for c in CASES:
        print("%-16s %-9s kerf=%-3s stock=%-16s pieces=%d种"
              % (c[0], c[1], c[2], c[3] or "-", len(c[10])))
    if list_only:
        return 0

    try:
        from openpyxl import load_workbook
    except ImportError:
        print("需要 openpyxl：pip install openpyxl")
        return 1
    if not os.path.exists(XLSX):
        print("找不到模板 %s，请先运行 make_bench_template.py" % XLSX)
        return 1

    wb = load_workbook(XLSX)
    wc = wb["用例清单"]
    wd = wb["需求明细"]

    existing = set()
    for row in range(3, wc.max_row + 1):
        v = wc.cell(row=row, column=1).value
        if v:
            existing.add(str(v).strip())

    # 从已有数据的末尾开始写（max_row 可能因格式被撑大，需跳过尾部空行）
    r = 3
    for row in range(3, wc.max_row + 1):
        if wc.cell(row=row, column=1).value not in (None, ""):
            r = row + 1
    d = 3
    for row in range(3, wd.max_row + 1):
        if wd.cell(row=row, column=1).value not in (None, ""):
            d = row + 1

    added = 0
    for (cid, mode, kerf, stock, maxbar, vmin, vmax, vstep, vslots,
         exp, notes, pieces) in CASES:
        if cid in existing:
            print("跳过已存在: %s" % cid)
            continue
        wc.cell(row=r, column=1, value=cid)
        wc.cell(row=r, column=2, value=mode)
        wc.cell(row=r, column=3, value=kerf)
        wc.cell(row=r, column=4, value=stock)
        wc.cell(row=r, column=5, value=maxbar)
        wc.cell(row=r, column=6, value=vmin)
        wc.cell(row=r, column=7, value=vmax)
        wc.cell(row=r, column=8, value=vstep)
        wc.cell(row=r, column=9, value=vslots)
        wc.cell(row=r, column=10, value=exp)
        wc.cell(row=r, column=11, value=notes)
        r += 1
        added += 1
        for length, demand in pieces:
            wd.cell(row=d, column=1, value=cid)
            wd.cell(row=d, column=2, value=int(length))
            wd.cell(row=d, column=3, value=int(demand))
            d += 1

    wb.save(XLSX)
    print("\n已追加 %d 个用例到 %s" % (added, XLSX))
    print("下一步：python tools/gold_capture.py --all   # 抓原程序金标准")
    print("        python tools/compare_gold.py         # 逐行对拍")
    return 0


if __name__ == "__main__":
    sys.exit(main())
