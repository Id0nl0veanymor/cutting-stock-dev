# -*- coding: utf-8 -*-
"""
金标准比对器 —— 本实现 vs 原程序逐行对拍
========================================

输入：
  · bench/results/gold.json          原程序报表（由 tools/gold_capture.py 生成）
  · bench/测试数据.xlsx 的用例定义   （由 tools/bench_io.py 读取）

输出：
  · 控制台逐项比对报告
  · bench/results/compare.json       机读结果

比对维度（逐层，任一层不符即标记 FAIL）：
  1. total        总原料长度
  2. bars         原料汇总 [(根数, 棒长)]
  3. cuts         切割清单 [(根数, 棒长, [(件数,长度)...], 余料)]
  4. req          切割要求 [(根数, 长度)]

用法：
    python tools/compare_gold.py                 # 比对全部有金标准的用例
    python tools/compare_gold.py --case demo1
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from typing import Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from cutting_stock import _sorted_patterns, solve_fixed, solve_variable  # noqa: E402
from tools.bench_io import load_cases  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BENCH_DIR = os.path.join(ROOT, "bench")
GOLD_PATH = os.path.join(BENCH_DIR, "results", "gold.json")


def impl_canonical(case) -> dict:
    """跑本实现，产出与 gold_capture 相同口径的规范形式。"""
    if case.mode == "variable":
        res, selected = solve_variable(case.pieces, case.var_min, case.var_max,
                                       case.var_step, case.kerf, case.var_slots)
        sel = list(selected)
    else:
        maxbar = list(case.max_bars) if case.max_bars else None
        if maxbar:
            maxbar = [a if a is not None else 9999 for a in maxbar]
        res = solve_fixed(case.pieces, case.stock_lengths, maxbar, case.kerf)
        sel = None

    ps = res.pieces or sorted(case.pieces, key=lambda p: p.length, reverse=True)

    bars = sorted([(v, k) for k, v in res.bars_used.items() if v > 0],
                  key=lambda x: (-x[1], -x[0]))
    # 切割清单沿用实现自身的输出排序（棒长降序 + 组内首件长降序）
    cuts = []
    for (L, counts), (times, waste) in _sorted_patterns(res.patterns, ps):
        parts = tuple(sorted([(c, p.length) for c, p in zip(counts, ps) if c > 0],
                             key=lambda x: -x[1]))
        cuts.append((times, L, parts, waste))
    req = [(p.demand, p.length)
           for p in sorted(ps, key=lambda p: p.length, reverse=True)]
    return {"total": res.total, "bars": tuple(bars), "cuts": tuple(cuts),
            "req": tuple(req), "selected": sel}


def _norm_bars(bars) -> List[Tuple[int, int]]:
    """统一为 [(根数, 棒长)]，按棒长降序、同长按根数降序。"""
    items = [(int(c), int(l)) for c, l in (bars or [])]
    return sorted(items, key=lambda x: (-x[1], -x[0]))


def _norm_cuts(cuts) -> List[Tuple]:
    """
    统一切割清单口径。

    原程序报表顺序（已实测确定）：
      1. 棒长降序分组
      2. 同棒长内按「首个（最长）件长」降序

    因此比对时**两边都按同一规则重排**，只比内容与组内次序。
    """
    out = []
    for c in (cuts or []):
        times, bar_len, parts, waste = c[0], c[1], c[2], c[3]
        parts_n = tuple(sorted([(int(pc), int(pl)) for pc, pl in parts],
                               key=lambda x: -x[1]))
        first = parts_n[0][1] if parts_n else 0
        out.append((int(bar_len), -first, int(times), parts_n,
                    None if waste is None else int(waste)))
    out.sort(key=lambda x: (x[0], x[1], x[3]))
    return [(t, L, p, w) for (L, _f, t, p, w) in out]


def _norm_req(req) -> List[Tuple[int, int]]:
    """统一为 [(根数, 长度)]，按长度降序。"""
    items = [(int(c), int(l)) for c, l in (req or [])]
    return sorted(items, key=lambda x: -x[1])


def compare_one(case, gold_canon: dict, impl: dict) -> dict:
    """逐维度比对，返回差异明细。"""
    diffs: List[str] = []

    g_total = gold_canon.get("total")
    if g_total != impl["total"]:
        diffs.append("total: 原程序 %s ≠ 本实现 %s" % (g_total, impl["total"]))

    g_bars = _norm_bars(gold_canon.get("bars"))
    i_bars = _norm_bars(impl["bars"])
    if g_bars != i_bars:
        diffs.append("bars: 原程序 %s ≠ 本实现 %s" % (g_bars, i_bars))

    g_cuts = _norm_cuts(gold_canon.get("cuts"))
    i_cuts = _norm_cuts(impl["cuts"])
    if g_cuts != i_cuts:
        detail = []
        if len(g_cuts) != len(i_cuts):
            detail.append("条数 %d vs %d" % (len(g_cuts), len(i_cuts)))
        for idx in range(min(len(g_cuts), len(i_cuts))):
            if g_cuts[idx] != i_cuts[idx]:
                detail.append("第%d条 %s vs %s" % (idx + 1, g_cuts[idx], i_cuts[idx]))
        diffs.append("cuts: " + "; ".join(detail[:6]))

    g_req = _norm_req(gold_canon.get("req"))
    i_req = _norm_req(impl["req"])
    if g_req != i_req:
        diffs.append("req: 原程序 %s ≠ 本实现 %s" % (g_req, i_req))

    return {"case_id": case.case_id, "ok": not diffs, "diffs": diffs,
            "gold_total": g_total, "impl_total": impl["total"]}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="金标准比对器")
    ap.add_argument("--case", action="append", help="只比对指定 case_id（可重复指定）")
    ap.add_argument("--gold", default=GOLD_PATH)
    ap.add_argument("--bench-dir", default=BENCH_DIR)
    args = ap.parse_args(argv)

    if not os.path.exists(args.gold):
        print("没有金标准文件：%s" % args.gold)
        print("先运行：python tools/gold_capture.py --all")
        return 2
    with open(args.gold, encoding="utf-8") as fh:
        gold_doc = json.load(fh)

    gold_by_id: Dict[str, dict] = {}
    for r in gold_doc.get("results", []):
        if r.get("error"):
            continue
        gold_by_id[r["case_id"]] = r.get("canonical", {})

    cases, data_errors = load_cases(args.bench_dir)
    if args.case:
        wanted = set(args.case if isinstance(args.case, list) else [args.case])
        cases = [c for c in cases if c.case_id in wanted]

    results = []
    for c in cases:
        if c.case_id not in gold_by_id:
            continue
        try:
            impl = impl_canonical(c)
        except Exception as exc:                      # noqa: BLE001
            results.append({"case_id": c.case_id, "ok": False,
                            "diffs": ["本实现求解失败: %s" % exc]})
            continue
        results.append(compare_one(c, gold_by_id[c.case_id], impl))

    if not results:
        print("没有可比对的用例（需要先抓金标准）。")
        for e in data_errors:
            print("  [数据问题] %s" % e)
        return 2

    print("=" * 74)
    print("金标准对拍  (原程序 Project1.exe  vs  本实现 cutting_stock.py)")
    print("=" * 74)
    for r in results:
        mark = "PASS" if r["ok"] else "FAIL"
        print("[%s] %-22s 原程序 %-10s 本实现 %-10s"
              % (mark, r["case_id"], r.get("gold_total"), r.get("impl_total")))
        for d in r.get("diffs", []):
            print("        %s" % d)
    passed = sum(1 for r in results if r["ok"])
    print("-" * 74)
    print("通过 %d / %d" % (passed, len(results)))

    out = os.path.join(args.bench_dir, "results", "compare.json")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as fh:
        json.dump({"passed": passed, "total": len(results), "results": results},
                  fh, ensure_ascii=False, indent=2)
    print("明细: %s" % out)
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
