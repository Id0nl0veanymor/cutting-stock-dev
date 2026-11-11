# -*- coding: utf-8 -*-
"""
基准测试运行器
==============

读取 bench/ 测试数据，逐个求解，产出：

  1. 控制台汇总表（总长 / 用时 / 利用率 / 是否命中 expected_total）
  2. bench/results/<时间戳>.json  机读结果
  3. bench/results/latest.json      最新一份

用法：
    python tools/bench_run.py                    # 跑全部用例
    python tools/bench_run.py --case demo1       # 只跑指定用例
    python tools/bench_run.py --timeout 30       # 单例超时秒数（默认 60）
    python tools/bench_run.py --write-baseline   # 用本实现结果回写 expected_total
    python tools/bench_run.py --json             # 只输出 JSON 到 stdout
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
import traceback

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from cutting_stock import (Piece, format_report, solve_fixed,  # noqa: E402
                            solve_variable, validate_input)
from tools.bench_io import Case, load_cases  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BENCH_DIR = os.path.join(ROOT, "bench")
RESULTS_DIR = os.path.join(BENCH_DIR, "results")


def solve_case(case: Case) -> dict:
    """求解单个用例，返回结果记录。"""
    rec: dict = {"case_id": case.case_id, "mode": case.mode,
                 "kerf": case.kerf, "notes": case.notes}
    t0 = time.perf_counter()
    try:
        if case.mode == "variable":
            res, selected = solve_variable(case.pieces, case.var_min, case.var_max,
                                           case.var_step, case.kerf, case.var_slots)
            rec["selected_lengths"] = list(selected)
        else:
            errors, warnings = validate_input(case.pieces, case.stock_lengths, case.kerf)
            rec["warnings"] = warnings
            if errors:
                rec["status"] = "input_error"
                rec["errors"] = errors
                rec["elapsed_s"] = round(time.perf_counter() - t0, 3)
                return rec
            maxbar = [a for a in case.max_bars] if case.max_bars else None
            if maxbar:
                maxbar = [a if a is not None else 9999 for a in maxbar]
            res = solve_fixed(case.pieces, case.stock_lengths, maxbar, case.kerf)
        rec["elapsed_s"] = round(time.perf_counter() - t0, 3)
    except Exception as exc:                        # noqa: BLE001
        rec["status"] = "error"
        rec["errors"] = ["%s: %s" % (type(exc).__name__, exc)]
        rec["elapsed_s"] = round(time.perf_counter() - t0, 3)
        rec["traceback"] = traceback.format_exc()
        return rec

    demand_len = sum(p.length * p.demand for p in case.pieces)
    rec["status"] = "ok"
    rec["total"] = res.total
    rec["waste_total"] = res.waste_total
    rec["bars_used"] = {str(k): v for k, v in res.bars_used.items()}
    rec["utilization"] = round(100.0 * demand_len / res.total, 2) if res.total else None
    rec["demand_length"] = demand_len
    rec["pattern_count"] = len(res.patterns)
    rec["payload"] = res.to_dict()
    if case.expected_total is not None:
        rec["expected_total"] = case.expected_total
        rec["match"] = (res.total == case.expected_total)
    return rec


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="基准测试运行器")
    ap.add_argument("--case", help="只跑指定 case_id（可多次）")
    ap.add_argument("--timeout", type=float, default=60.0, help="单例超时秒数")
    ap.add_argument("--write-baseline", action="store_true",
                    help="把本实现算出的 total 回写为 expected_total")
    ap.add_argument("--json", action="store_true", help="只输出 JSON")
    ap.add_argument("--bench-dir", default=BENCH_DIR)
    args = ap.parse_args(argv)

    cases, data_errors = load_cases(args.bench_dir)
    if args.case:
        wanted = set(args.case if isinstance(args.case, list) else [args.case])
        cases = [c for c in cases if c.case_id in wanted]
    if not cases:
        print("没有可运行的用例。")
        for e in data_errors:
            print("  [数据问题] %s" % e)
        return 2

    results = []
    for c in cases:
        rec = solve_case(c)
        rec["pieces"] = [{"length": p.length, "demand": p.demand} for p in c.pieces]
        results.append(rec)

    payload = {
        "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "case_count": len(results),
        "data_errors": data_errors,
        "results": results,
    }
    os.makedirs(RESULTS_DIR, exist_ok=True)
    stamp = time.strftime("%Y%m%d-%H%M%S")
    out_path = os.path.join(RESULTS_DIR, "%s.json" % stamp)
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    with open(os.path.join(RESULTS_DIR, "latest.json"), "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)

    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    # ---- 控制台汇总 ----
    print("=" * 78)
    print("基准测试结果  (%s)" % payload["generated_at"])
    print("=" * 78)
    hdr = "%-22s %-9s %10s %10s %8s %8s  %s"
    print(hdr % ("case_id", "mode", "总长", "期望值", "用时s", "利用率", "状态"))
    print("-" * 78)
    ok = 0
    for r in results:
        st = r["status"]
        if st == "ok":
            exp = r.get("expected_total")
            exp_s = str(exp) if exp is not None else "-"
            mark = ""
            if exp is not None:
                mark = "✓" if r.get("match") else "✗ 不符"
            utl = ("%.1f%%" % r["utilization"]) if r.get("utilization") is not None else "-"
            print(hdr % (r["case_id"], r["mode"], r["total"], exp_s,
                         "%.2f" % r["elapsed_s"], utl,
                         ("OK " + mark).strip()))
            ok += 1
        else:
            err = r.get("errors", ["?"])[0]
            print(hdr % (r["case_id"], r["mode"], "-", "-",
                         "%.2f" % r["elapsed_s"], "-", "失败: " + err[:40]))
    print("-" * 78)
    print("成功 %d / %d   结果文件: %s" % (ok, len(results), out_path))

    if data_errors:
        print("\n数据问题 %d 条:" % len(data_errors))
        for e in data_errors:
            print("  - %s" % e)

    mism = [r for r in results if r["status"] == "ok"
            and r.get("expected_total") is not None and not r.get("match")]
    if mism:
        print("\n与 expected_total 不符 %d 条:" % len(mism))
        for r in mism:
            print("  - %s: 实得 %s，期望 %s" % (r["case_id"], r["total"],
                                              r["expected_total"]))

    if args.write_baseline:
        written = _write_baseline(args.bench_dir, results)
        print("\n已回写 expected_baseline 的用例: %s" % (", ".join(written) if written else "无"))

    return 0


def _write_baseline(bench_dir: str, results) -> list:
    """把结果回写进 xlsx 的 expected_total 列（CSV 模式下回写 demands 旁的 cases.csv）。"""
    xlsx = os.path.join(bench_dir, "测试数据.xlsx")
    written = []
    if os.path.exists(xlsx):
        try:
            from openpyxl import load_workbook
        except ImportError:
            return []
        wb = load_workbook(xlsx)
        if "用例清单" not in wb.sheetnames:
            return []
        ws = wb["用例清单"]
        header = [c.value for c in ws[1]]
        if "case_id" not in header or "expected_total" not in header:
            return []
        ci = header.index("case_id") + 1
        ti = header.index("expected_total") + 1
        by_id = {r["case_id"]: r for r in results if r["status"] == "ok"}
        for row in range(3, ws.max_row + 1):
            cid = ws.cell(row=row, column=ci).value
            if cid and str(cid).strip() in by_id:
                ws.cell(row=row, column=ti, value=by_id[str(cid).strip()]["total"])
                written.append(str(cid).strip())
        wb.save(xlsx)
        return written
    return []


if __name__ == "__main__":
    sys.exit(main())
