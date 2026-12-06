# -*- coding: utf-8 -*-
"""B/A 对接面自检：验证 modData.ExportInput 生成的契约输入 xlsx 列名
与 multi_profile.read_input / spec_library.load_spec_library 完全兼容。

按 modData.ExportInput 的写出逻辑构造临时 xlsx：
  sheet「型材汇总」表头 = C 契约规范列名（modConfig COL_* 常量）；
  sheet「规格库」/「米重表」原样副本。
然后调 A 通道公开函数实读，断言字段映射与解析结果。

运行：python vba/check_contract.py   （在仓库根目录执行）
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook

# 与 vba/modConfig.bas 常量一致（C 契约规范列名；C2 整改 2026-12-06：补齐第 9 列
# 「优化模式」——此前只构造 8 列，列级漂移测不出来）
COLS = ["型材编号", "型材名称", "型材规格", "切割长度",
        "型材数量", "切割角度", "型材颜色", "来料规格", "优化模式"]

# 与 ExportInput 数据行结构一致
ROWS = [
    ["LC-01", "立柱", "120x120 3.0", 5800, 2, "90", "黑色", "", ""],
    ["LC-01", "立柱", "120x120 3.0", 920, 1, "45", "黑色", "6000,4800", ""],
    ["XT-9", "新型材", "", 1500, 4, "90", "", "", "固定"],
]

SPECS = [
    ["型材规格", "来料长度", "状态", "备注", "新增"],
    ["120x120 3.0", 7000, "断货", "客户断货", ""],
    ["120x120 3.0", 6000, "在售", "", ""],
    ["120x120 3.0", 4800, "在售", "", ""],
    ["120x120 2.0", 6000, "在售", "", ""],
]

WEIGHTS = [
    ["型材规格", "米重kg/m"],
    ["120x120 3.0", 11.26],
    ["120x120 2.0", 7.55],
]


def build(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "型材汇总"          # read_input 首选 sheet 名
    ws.append(COLS)
    for r in ROWS:
        ws.append(r)
    ws_spec = wb.create_sheet("规格库")
    for r in SPECS:
        ws_spec.append(r)
    ws_w = wb.create_sheet("米重表")
    for r in WEIGHTS:
        ws_w.append(r)
    wb.save(path)


def main():
    from multi_profile import read_input
    import spec_library

    tmp = os.path.join(tempfile.gettempdir(), "bshell_contract_check.xlsx")
    build(tmp)

    ok = True

    # 1) read_input 必须命中全部 9 列并解析数据行
    rows, warns = read_input(tmp)
    assert len(rows) == 3, "应解析出 3 行，实得 %d" % len(rows)
    r1 = rows[0]
    for attr, expect in [("number", "LC-01"), ("name", "立柱"),
                         ("spec", "120x120 3.0"), ("length", 5800),
                         ("qty", 2), ("angle", "90"), ("color", "黑色"),
                         ("stock_override", ""), ("mode_override", "")]:
        got = getattr(r1, attr)
        status = "PASS" if got == expect else "FAIL"
        if got != expect:
            ok = False
        print("  [%s] read_input %-15s = %r (期望 %r)" % (status, attr, got, expect))
    r2 = rows[1]
    if r2.stock_override != "6000,4800":
        ok = False
        print("  [FAIL] 来料覆盖列解析: %r" % r2.stock_override)
    else:
        print("  [PASS] read_input stock_override = '6000,4800'")
    r3 = rows[2]
    if r3.mode_override != "固定":
        ok = False
        print("  [FAIL] 优化模式列解析: %r" % r3.mode_override)
    else:
        print("  [PASS] read_input mode_override = '固定'")
    print("  [INFO] read_input 告警: %r" % (warns,))

    # 2) 规格库 sheet 可被 spec_library 读取（断货行在库中可见）
    lib, lib_warns = spec_library.load_spec_library(tmp)
    sale = sorted(lib.available("120x120 3.0"))
    if sale == [4800, 6000]:
        print("  [PASS] load_spec_library 在售候选(断货剔除) = %r" % sale)
    else:
        ok = False
        print("  [FAIL] load_spec_library 在售候选 = %r (期望 [4800, 6000])" % sale)

    os.remove(tmp)
    print("\n结论: %s" % ("PASS —— B 壳契约输入列名与 A 通道 read_input 完全对接" if ok else "FAIL"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
