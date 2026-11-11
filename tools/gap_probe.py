#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""用精确最优解（DP over 剩余需求向量）评估启发式差距。"""
import sys, os, random, functools
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from cutting_stock import Piece, solve_fixed


def all_patterns(lengths, demand, bar_len, kerf):
    out = []
    n = len(lengths)
    cur = [0] * n

    def dfs(i, used_len, used_cnt):
        if i == n:
            if used_cnt:
                out.append(tuple(cur))
            return
        for c in range(demand[i] + 1):
            nl = used_len + c * lengths[i]
            nc = used_cnt + c
            if nc and nl + (nc - 1) * kerf > bar_len:
                break
            cur[i] = c
            dfs(i + 1, nl, nc)
        cur[i] = 0

    dfs(0, 0, 0)
    return [p for p in out if any(p)]


def optimum(pieces, stocks, kerf):
    lengths = [p.length for p in pieces]
    demand = tuple(p.demand for p in pieces)
    pats = {}
    for L in stocks:
        if L <= 0:
            continue
        pats[L] = all_patterns(lengths, demand, L, kerf)

    @functools.lru_cache(maxsize=None)
    def f(rem):
        if not any(rem):
            return 0
        best = None
        for L, ps in pats.items():
            for p in ps:
                if any(p[i] > rem[i] for i in range(len(rem))):
                    continue
                sub = f(tuple(rem[i] - p[i] for i in range(len(rem))))
                if sub is None:
                    continue
                v = sub + L
                if best is None or v < best:
                    best = v
        return best

    return f(demand)


SEED, TRIALS = 2024, 300
random.seed(SEED)
gaps = []
worst = (0, None)
samples = 0
for trial in range(TRIALS):
    nt = random.choice([3, 4])
    lengths = sorted({random.randint(300, 2600) for _ in range(nt)}, reverse=True)
    nt = len(lengths)
    pieces = [Piece(l, random.randint(1, 6)) for l in lengths]
    stocks = sorted({random.choice([lengths[0], lengths[0] * 2,
                                    random.randint(lengths[0], 6000)])
                     for _ in range(2)})
    stocks = [s for s in stocks if s >= lengths[0]]
    if not stocks:
        continue
    kerf = random.choice([0, 0, 3, 5])
    try:
        got = solve_fixed(pieces, stocks, None, kerf).total
        opt = optimum(pieces, stocks, kerf)
    except Exception:
        continue
    if opt is None:
        continue
    samples += 1
    gap = got - opt
    if gap > 0:
        gaps.append((gap, pieces, stocks, kerf, got, opt))
    if gap > worst[0]:
        worst = (gap, (pieces, stocks, kerf, got, opt))

import statistics
print("样本 %d（seed=%d）  命中最优 %d (%.0f%%)  次优 %d (%.0f%%)"
      % (samples, SEED, samples - len(gaps), (samples - len(gaps)) / samples * 100,
         len(gaps), len(gaps) / samples * 100))
if gaps:
    pct = [g[0] / g[5] * 100 for g in gaps]
    print("次优时劣化：平均 %.1f%%  中位 %.1f%%  最大 %.1f%%"
          % (statistics.mean(pct), statistics.median(pct), max(pct)))
print()
print("=== 差距最大的 5 例 ===")
gaps.sort(key=lambda x: -x[0])
for g in gaps[:5]:
    gap, ps, st, k, got, opt = g
    print(f"  差 {gap} ({gap/opt*100:.1f}%) 件={[(p.length,p.demand) for p in ps]} 料={st} 锯缝={k} 得={got} 优={opt}")

# 经典反例：贪心整根复制导致次优
print()
print("=== 定向反例 ===")
for ps, st, k in [
    ([Piece(4000,1), Piece(3000,2), Piece(2000,1)], [6000], 0),
    ([Piece(5000,1), Piece(3000,3), Piece(2000,1)], [8000], 0),
    ([Piece(700,5), Piece(600,3), Piece(400,4)], [2000], 0),
]:
    got = solve_fixed(ps, st, None, k).total
    opt = optimum(ps, st, k)
    print(f"  件={[(p.length,p.demand) for p in ps]} 料={st} 启发={got} 最优={opt} 差={got-opt}")
