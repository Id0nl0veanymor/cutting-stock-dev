# -*- coding: utf-8 -*-
"""
真实业务数据试跑（用户提供，2026-11-12）。

默认假设（用户未指定，此处拍板并在输出中注明）：
  · 原料定尺: 6000 / 9000 / 12000，根数不限
  · 锯缝: 0 与 5 各跑一组（对比用）
"""
import sys, os, time, json

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from cutting_stock import Piece, solve_fixed, format_report

USER_PIECES = [
    (2560, 35), (3000, 19), (1895, 28), (2960, 15), (3780, 65),
    (6790, 23), (835, 35), (625, 15), (1565, 15),
]
STOCK = [6000, 9000, 12000]

def run(kerf: int) -> dict:
    pieces = [Piece(L, d) for L, d in USER_PIECES]
    total_demand = sum(L * d for L, d in USER_PIECES)
    t0 = time.time()
    res = solve_fixed(pieces, STOCK, None, kerf)
    dt = time.time() - t0
    report = format_report(pieces, res, kerf, title="真实数据试跑 (锯缝=%d)" % kerf)
    util = 100.0 * total_demand / res.total if res.total else 0.0
    print(report)
    print("-" * 60)
    print("需求总长: %d | 用料总长: %d | 利用率: %.1f%% | 求解耗时: %.1f 秒"
          % (total_demand, res.total, util, dt))
    return {"kerf": kerf, "total": res.total, "seconds": round(dt, 2),
            "util": round(util, 1), "complete": res.complete}

if __name__ == "__main__":
    out = [run(k) for k in (0, 5)]
    dst = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "results", "user_data_20261112.json")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    with open(dst, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)
    print("结果已存: %s" % dst)
