#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一维下料优化（1D Cutting Stock）求解器
=====================================

对 Project1.exe（"切割优化" V1.2010，Delphi 7）的完整算法还原与独立实现。

算法核心（源自对 0x46f0c4 固定规格求解器 / 0x46de70 可变规格搜索器的逆向）：

  1. 需求件按长度【降序排序】（0x46d004，冒泡）。
  2. 固定规格模式：对原料长度集合的全部非空子集（1~4 种规格共 15 种组合）逐一求解，
     取"总用料长度"最小者；结果按字符串去重。
  3. 每个子集内的贪心循环（0x46f0c4 @ 0x46f2a2..0x470cbe）：
     a. 取当前仍有剩余需求的第一种零件作为"必含件"；
     b. 对每种可用棒长 L：用 15 层深度优先枚举该棒上所有可行切割模式
        （第 i 种件数量 n_i ≤ 剩余需求，约束 Σ n_i·len_i + (Σn_i − 1)·kerf ≤ L，
        注意锯缝只算 (件数−1) 道 —— 已用反汇编在 0x46fcb2 处的 `dec eax` 铁证确认）；
        模式必须包含 ≥1 个必含件；以"余料 = L − Σn_i·len_i − (Σn_i−1)·kerf"
        最小者为该棒最优（严格小于才替换，即并列取先发现者；
        棒长按输入顺序枚举，先到先得）。
     c. 该最优模式可重复次数 = min( floor(剩余_i / 模式_i) ) （对模式中 n_i>0 的件），
        逐次应用且受该规格"需要根数"上限约束；同模式合并计数。
     d. 若任何棒上都切不出必含件 → 整个子集方案立即作废（原程序 0x470523 处
        `iStack_c=0` 中止循环，标志位保持 0，最终被排除；**不是**跳过该件继续）。
  4. 可变规格模式（0x46de70，IDR 复盘 2026-11-09 逐条核对）：
     4 个棒长槽位【各自独立】在区间内按当前步长迭代（无顺序约束、允许 L2>L1）；
     L1 下界 = ceil(最长件/步长)，槽位 2..4 下界 = ceil(max(最小长, 最短件长))，
     两者不同。元组按【排序后】键查重（0046cd48，跨由粗到细各层级持久），
     含重复非零长度的元组被拒绝；每个元组跑完整 15-case 求解，
     总用料更优则记录，一旦零浪费（总用料 == 需求总长，0046ec9e）立即终止。

原程序：「切割优化由贝恩德迪策尔提供 版本2010」（Bernd Dietzel, 2010，Delphi 7）。
本实现为纯净参考实现（无 GUI 依赖），用法见文件末尾 demo。

License: MIT（二创开源，非商用）
"""

from __future__ import annotations
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple
import argparse
import json
import sys

UNLIMITED = 9999          # 原程序对空白"需要根数"的默认值（0x46d4c4 → 字符串"9999"）


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------

@dataclass
class Piece:
    """一种切割需求（对应左表一行）"""
    length: int           # 件长
    demand: int           # 需求根数


@dataclass
class Pattern:
    """一种切割模式：一根棒上各件的数量"""
    bar_len: int                          # 所用棒长
    counts: Tuple[int, ...]               # 按件种类的数量向量
    waste: int                            # 余料 = L − Σn·len − (Σn−1)·kerf

    def key(self) -> Tuple:
        return (self.bar_len, self.counts)


@dataclass
class CaseResult:
    """一个规格子集的求解结果"""
    used_lengths: Tuple[int, ...]                 # 子集内实际>0 的棒长
    bars_used: Dict[int, int] = field(default_factory=dict)   # 棒长 -> 根数
    patterns: Dict[Tuple, List] = field(default_factory=dict) # (bar_len,counts) -> [根数, 余料]
    complete: bool = True                                     # 需求是否全部满足
    total: int = 0                                            # Σ 根数×棒长
    # 求解时用的件型顺序（已按长度降序）—— patterns 里的 counts 按此顺序排列。
    # 报表必须用它来解释 counts，否则输入乱序时整张切割清单的规格标注会错位。
    pieces: List["Piece"] = field(default_factory=list)
    waste_total: int = 0                                      # Σ 全部余料

    def recompute(self) -> "CaseResult":
        """重算总用料与总余料（模式变更后调用）。"""
        self.total = sum(cnt * L for L, cnt in self.bars_used.items())
        self.waste_total = sum(v[0] * v[1] for v in self.patterns.values())
        return self

    def to_dict(self) -> dict:
        """机读形式，供二创前端/测试对拍使用。"""
        ps = self.pieces or []
        return {
            "used_lengths": list(self.used_lengths),
            "bars_used": {str(k): v for k, v in self.bars_used.items()},
            "total": self.total,
            "waste_total": self.waste_total,
            "complete": self.complete,
            "pieces": [{"length": p.length, "demand": p.demand} for p in self.pieces],
            "patterns": [
                {
                    "bar_len": L,
                    "counts": list(counts),
                    "parts": [
                        {"length": p.length, "count": c}
                        for c, p in zip(counts, ps, strict=False) if c > 0
                    ],
                    "times": v[0],
                    "waste": v[1],
                    "cuts": max(sum(counts) - 1, 0),
                }
                for (L, counts), v in _sorted_patterns(self.patterns, ps)
            ],
        }


# ---------------------------------------------------------------------------
# 固定规格求解器（还原自 sub_46f0c4）
# ---------------------------------------------------------------------------

def enumerate_best_pattern(
    lengths: List[int],
    remain: List[int],
    bar_len: int,
    must_idx: int,
    kerf: int,
) -> Optional[Pattern]:
    """
    枚举一根棒（长 bar_len）上包含 ≥1 个 must_idx 号件的最优模式。
    还原自 0x46f0c4 的 15 层嵌套循环（DFS，各层数量自小到大，
    部分和超过棒长立即剪枝 —— 排序降序保证剪枝强度）。
    返回 None 表示切不出必含件。
    """
    n = len(lengths)
    best: Optional[Pattern] = None
    counts = [0] * n

    def feasible(used_len: int, used_cnt: int) -> bool:
        # 可行性判定（0x46fcb2 反汇编确认：锯缝只算 件数−1 道）
        return used_len + (used_cnt - 1) * kerf <= bar_len

    def dfs(i: int, used_len: int, used_cnt: int):
        nonlocal best
        if i == n:
            if used_cnt and feasible(used_len, used_cnt):
                waste = bar_len - used_len - (used_cnt - 1) * kerf
                if best is None or waste < best.waste:
                    best = Pattern(bar_len, tuple(counts), waste)
            return
        max_n = remain[i]
        # 数量自 0 升序（必含件自 1 起 —— 原程序 aiStack_170[must]=0 的初始化）
        start = 1 if i == must_idx else 0
        if max_n < start:
            return
        for c in range(start, max_n + 1):
            new_len = used_len + c * lengths[i]
            new_cnt = used_cnt + c
            # 剪枝：件长和 + 锯缝随 c 单调不减，超限即 break
            if new_cnt and new_len + (new_cnt - 1) * kerf > bar_len:
                break
            counts[i] = c
            dfs(i + 1, new_len, new_cnt)
        counts[i] = 0

    dfs(0, 0, 0)
    return best


def solve_subset(
    pieces: List[Piece],
    stock_lengths: List[int],
    max_bars: List[int],
    kerf: int,
) -> CaseResult:
    """
    对给定棒长集合（一个子集）执行贪心循环。
    还原自 0x46f0c4 主循环（while 剩余件数 > 0）。
    """
    n = len(pieces)
    lengths = [p.length for p in pieces]
    remain = [p.demand for p in pieces]
    bars_left = list(max_bars)
    result = CaseResult(used_lengths=tuple(l for l in stock_lengths if l > 0))
    result.bars_used = {l: 0 for l in result.used_lengths}
    result.pieces = list(pieces)          # counts 向量的解释顺序 = 此列表

    row = 0  # 当前"必含件"指针（原程序 iStack_9c，1 基）
    while sum(remain) > 0:
        if row >= n:
            break
        if remain[row] < 1:
            row += 1
            continue

        # ---- 对每种棒长找最优模式（棒长按输入顺序，先到先得）----
        best: Optional[Pattern] = None
        best_k = -1
        for k, L in enumerate(stock_lengths):
            if L <= 0 or bars_left[k] <= 0:
                continue
            pat = enumerate_best_pattern(lengths, remain, L, row, kerf)
            if pat is not None and (best is None or pat.waste < best.waste):
                best = pat
                best_k = k

        if best is None:
            # 原程序 0x470523：iStack_c = 0 → 整个 case 立即中止，
            # 需求未满足 → 该 case 标志位为 0，将被排除（0x470a91/0x470bb7）
            result.complete = False
            break
        else:
            # ---- 重复次数 = min(floor(remain_i / n_i))，n_i>0 ----
            repeat = min(remain[i] // best.counts[i]
                         for i in range(n) if best.counts[i] > 0)
            for _ in range(repeat):
                if bars_left[best_k] <= 0:
                    break  # 原程序：根数上限耗尽即停
                bars_left[best_k] -= 1
                result.bars_used[stock_lengths[best_k]] += 1
                sig = (stock_lengths[best_k], best.counts)
                if sig not in result.patterns:
                    result.patterns[sig] = [0, best.waste]
                result.patterns[sig][0] += 1
                for i in range(n):
                    remain[i] -= best.counts[i]

        # 重新统计剩余件数（原程序 0x470523 处的重算）

    return result.recompute()


def solve_fixed(
    pieces: List[Piece],
    stock_lengths: List[int],
    max_bars: Optional[List[int]] = None,
    kerf: int = 0,
    try_subsets: bool = True,
    case_seen: Optional[set] = None,
) -> CaseResult:
    """
    固定原料规格入口（对应 0x46f0c4 的 15 个子集 case 循环 + 0x470a91 最优挑选）。
    stock_lengths: 最多 4 种棒长（不足补 0）
    max_bars:      各棒长"需要根数"上限（None → 全部 9999）
    case_seen:     可变模式的 case 元组查重集（还原 0x46f5c7 的
                   RadioButtonVariableLaengen 守卫 + 0046cd48 check-and-add）。
                   仅可变模式传入；固定模式不查重（原程序 0x46f5c9 jne 跳过）。
                   键 = 零化后槽位向量的排序串，首个出现者胜。
    """
    ls = list(stock_lengths) + [0] * (4 - len(stock_lengths))
    avail = list(max_bars) if max_bars else [UNLIMITED] * 4
    avail += [UNLIMITED] * (4 - len(avail))

    # 原程序把空白"需要根数"读作 9999；但 9999 是真实上限，
    # 大订单（>9999 根）会被误判为无解。这里把 9999 及以上的值
    # 解释为"不限"，换成安全上界：件数总和 + 1（每根至少切 1 件）。
    safe_bound = sum(max(p.demand, 0) for p in pieces) + 1
    avail = [safe_bound if a >= UNLIMITED else a for a in avail]

    # 重复棒长去重（原程序 4 个槽位允许填相同值，但 bars_used 以长度为键，
    # 不去重会导致根数被静默覆盖）；重复槽位的"需要根数"累加。
    if len([x for x in ls if x > 0]) != len(set(x for x in ls if x > 0)):
        merged: Dict[int, int] = {}
        for L, a in zip(ls, avail, strict=False):
            if L > 0:
                merged[L] = merged.get(L, 0) + a
        ls = list(merged.keys()) + [0] * (4 - len(merged))
        avail = list(merged.values()) + [UNLIMITED] * (4 - len(merged))

    # 需求按长度降序（还原 0x46d004 的排序）
    pieces = sorted(pieces, key=lambda p: p.length, reverse=True)

    # 规格子集：还原 0x46f300..0x46f5c7 的置零表（case 1..15 的精确顺序，
    # 顺序决定同总料方案之间的并列取舍 —— 原程序严格小于才替换）。
    # IDR 复盘（2026-11-09）逐 case 核对：case12..15 保留的槽位依次是 {3},{1},{0},{2}。
    idx_sets = [
        (0, 1, 2, 3),                     # case 1: 全部 4 种
        (1, 2, 3), (0, 2, 3), (0, 1, 3), (0, 1, 2),   # case 2..5: 三种
        (2, 3), (1, 3), (1, 2), (0, 3), (0, 1), (0, 2),  # case 6..11: 两种
        (3,), (1,), (0,), (2,),           # case 12..15: 一种
    ]
    if not try_subsets:
        idx_sets = [tuple(range(4))]

    max_dem = max(p.length for p in pieces) if pieces else 0
    results: List[CaseResult] = []
    seen_sigs = set()

    for idxs in idx_sets:
        # 该 case 零化后的完整槽位向量（还原 0x46f300..0x46f5c7 的置零操作）
        case_vec = tuple(ls[i] if i in idxs else 0 for i in range(4))
        if case_seen is not None:
            # 0046cd48：对零化后的槽位做升序排序构造键串，查重且 check-and-add；
            # 已出现过的等价 case 直接跳过（多空槽位时多个 case 会退化为同一向量）
            key = tuple(sorted(case_vec))
            if key in case_seen:
                continue
            case_seen.add(key)
        sub_ls = [ls[i] for i in idxs]
        sub_av = [avail[i] for i in idxs]
        if max(sub_ls) < max_dem:
            continue  # 0x46f5c7 处的 maxDemLen<=maxStockLen 守卫
        r = solve_subset(pieces, sub_ls, sub_av, kerf)
        if not r.complete:
            continue  # 需求未全部满足的 case 被排除（0x476c48 标志位机制）
        # 0x470bb7..0x470c86：结果字符串去重（同方案只保留一个）
        sig = tuple(sorted(
            (L, tuple(enumerate(cnts)), v[0])
            for (L, cnts), v in r.patterns.items()))
        if sig in seen_sigs:
            continue
        seen_sigs.add(sig)
        results.append(r)

    if not results:
        max_piece = max((p.length for p in pieces), default=0)
        max_stock = max((x for x in ls if x > 0), default=0)
        raise ValueError(
            "无可行方案：最长件 %d 超过最长原料 %d，或根数上限不足以满足需求"
            % (max_piece, max_stock))

    # 0x470a91：取总用料最小的子集
    return min(results, key=lambda r: r.total)


# ---------------------------------------------------------------------------
# 可变原料长度搜索（还原自 sub_46de70）
# ---------------------------------------------------------------------------

def solve_variable(
    pieces: List[Piece],
    min_len: int,
    max_len: int,
    step: int,
    kerf: int = 0,
    slots: int = 4,
) -> Tuple[CaseResult, List[int]]:
    """
    可变原料长度模式（还原自 sub_46de70，经 IDR 复盘逐条核对）。

    - 4 个槽位各自独立在 [下界, 最大长] 上按当前步长迭代，无顺序约束
      （L1 下界 = ceil(最长件/步长)；槽位 2..4 下界 = ceil(max(最小长, 最短件长))，
       IDR @0046e506/0046e544 —— 注意两者下界不同）。
    - 元组查重（0046cd48）：槽位排序后构造键串 check-and-add，
      (5500,7500) 与 (7500,5500) 视为同一组合只评估一次；首个出现者胜。
    - 含两个相等且 >0 槽位的元组被直接拒绝（0046cda8 的重复标志）。
    - 查重集跨粗细层级持久（Button1Click 0046ef2b 处一次性清空）。
    - 由粗到细：粗步长 = 10^(位数-1)×单位长，逐轮 /10 收敛到单位长。
    - 每个元组跑完整 15-case 固定求解，取 total 最小且 >0 者（严格小于才替换）；
      total == 需求总长（零浪费）→ 置停止标志终止全部搜索（0046ec9e）。
    """
    if step <= 0:
        step = 1
    pieces = sorted(pieces, key=lambda p: p.length, reverse=True)
    total_demand = sum(p.length * p.demand for p in pieces)
    max_dem = max(p.length for p in pieces)
    min_piece = min(p.length for p in pieces)   # 0046e03a..0046e072

    # 0x46e074：上下限颠倒 → 最小长重置为最短件长（IDR 确认）
    if max_len <= 0:
        max_len = ((max_dem + step - 1) // step) * step
    if min_len > max_len:
        min_len = min_piece
    if max_len < max_dem:              # 0x46e0a7：上限容不下最长件 → 向上取整
        max_len = ((max_dem + step - 1) // step) * step

    def ceil_to(x: int, s: int) -> int:
        return ((x + s - 1) // s) * s

    # 0x46e40b..0x46e49a：粗步长 = 首位 1 其余 0 的同位数（10^(k-1)）
    nsteps = (max_len - min_len) // step
    if nsteps < 1:
        nsteps = 1
    coarse = 10 ** (len(str(nsteps)) - 1)

    best_res: Optional[CaseResult] = None
    best_ls: List[int] = []
    best_total = 10 ** 9
    seen: set = set()          # 元组查重（排序键），跨层级持久
    case_seen: set = set()     # case 查重，随 00476c24 在整轮搜索内持久

    while coarse >= 1:
        st = step * coarse
        lo1 = max(min_len, ceil_to(max_dem, st), st)          # L1 下界 @0046e506
        loX = ceil_to(max(min_len, min_piece, st), st)         # 槽位2..4 下界 @0046e544
        r1 = range(lo1, max_len + 1, st)
        rX = range(loX, max_len + 1, st)
        for L1 in r1:
            for L2 in (rX if slots >= 2 else [0]):
                for L3 in (rX if slots >= 3 else [0]):
                    for L4 in (rX if slots >= 4 else [0]):
                        tup = (L1, L2, L3, L4)
                        nz = [x for x in tup if x > 0]
                        if len(set(nz)) != len(nz):
                            continue    # 重复长度 → 0046cda8 拒绝
                        key = tuple(sorted(tup))
                        if key in seen:
                            continue    # 已评估过的组合（排序键查重）
                        seen.add(key)
                        r = solve_fixed(pieces, nz, None, kerf,
                                        try_subsets=True, case_seen=case_seen)
                        if 0 < r.total < best_total:
                            best_total, best_res, best_ls = r.total, r, nz
                            if r.total == total_demand:   # 0046ec9e 零浪费 → 终止
                                return best_res, best_ls
        coarse //= 10
    if best_res is None:
        raise ValueError("可变模式搜索无候选：请检查最小/最大长与单位长（步长）")
    return best_res, best_ls


# ---------------------------------------------------------------------------
# 输出（还原自 sub_470e74 的报表格式）
# ---------------------------------------------------------------------------

def _sorted_patterns(patterns: Dict[Tuple, List], ps: List["Piece"]):
    """
    切割清单的输出排序（还原自原程序 0x470e74 的报表生成）。

    规则（经原程序逐行对拍确定）：
      1. 棒长降序分组
      2. 同棒长内按「首个（最长）件长」降序 —— 即贪心推进的必含件顺序，
         而非模式向量的字典序。

    证据（demo1，原程序报表）：
        18 根 5000 分为 1x3800 1x1200
         9 根 5000 分为 1x3750 1x1250
         9 根 5000 分为 1x3700 1x1300
        ← 同为 5000 棒，按首件长 3800 > 3750 > 3700 排。
        若按 counts 元组字典序，3700 组会排到最前 —— 与原程序不符。
    """
    def key(item):
        (L, counts), _ = item
        first = 0
        for c, p in zip(counts, ps, strict=False):
            if c > 0:
                first = p.length
                break
        return (-L, -first, counts)

    return sorted(patterns.items(), key=key)


def format_report(pieces: List[Piece], res: CaseResult, kerf: int,
                  title: Optional[str] = None) -> str:
    # 注意：counts 按【求解时的降序顺序】排列，必须用 res.pieces 解释；
    # 用调用方传入的原始 pieces 会在输入非降序时把规格标注错位。
    ps = res.pieces or sorted(pieces, key=lambda p: p.length, reverse=True)

    lines = []
    if title:
        lines.append(title)
    lines.append("总原料长度 : %d" % res.total)
    lines.append("原料需求 :")
    for L in sorted(res.bars_used):
        if res.bars_used[L] > 0:
            lines.append("%d 根 %d" % (res.bars_used[L], L))
    lines.append("切割清单 :")
    # 输出顺序（经原程序实测对拍确定，见 bench/results/gold.json）：
    #   1) 按棒长降序分组
    #   2) 同棒长内按「首个（最长）件长」降序
    #      —— 即按贪心推进的必含件顺序，不是模式向量的字典序。
    #      demo1：18×(3800+1200) → 9×(3750+1250) → 9×(3700+1300)
    #      若按 counts 字典序会得到 3700 组排在最前，与原程序不符。
    for (L, counts), (times, waste) in _sorted_patterns(res.patterns, ps):
        parts = ["%dx%d" % (c, p.length) for c, p in zip(counts, ps, strict=False) if c > 0]
        ncuts = max(sum(counts) - 1, 0)     # 单片模式无一刀锯缝
        lines.append("%d\t根 %d 分为 %s 去除: %dx%d 余料: %d"
                     % (times, L, " ".join(parts), ncuts, kerf, waste))
    lines.append("切割要求 :")
    for p in sorted(ps, key=lambda p: p.length, reverse=True):
        lines.append("%d 根 %d" % (p.demand, p.length))
    if not res.complete:
        lines.append("警告: 需求未全部满足（原料根数上限不足）")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 内置示例（从原程序二进制 0x6b948/0x6bcd0 处的字符串常量提取，与截图一致）
# ---------------------------------------------------------------------------

DEMO1_PIECES = [Piece(3800, 22), Piece(3750, 11), Piece(3700, 11),
                Piece(1300, 9), Piece(1250, 9), Piece(1200, 18),
                Piece(300, 2), Piece(250, 2), Piece(200, 4)]
DEMO1_STOCK = [3000, 4000, 5000, 6000]
DEMO1_MAXBAR = [8, 36, UNLIMITED, UNLIMITED]   # 需要根数行：8、36、空、空
DEMO1_KERF = 0

DEMO2_PIECES = [Piece(5150, 6), Piece(3000, 2), Piece(2495, 2), Piece(2345, 4),
                Piece(1555, 6), Piece(1405, 4), Piece(345, 2)]
DEMO2_MIN, DEMO2_MAX, DEMO2_STEP, DEMO2_KERF = 3000, 9000, 500, 5


def validate_input(pieces: List[Piece], stock_lengths: List[int],
                   kerf: int) -> Tuple[List[str], List[str]]:
    """
    输入体检。返回 (errors, warnings) —— 二创前端应逐条展示，而不是直接抛异常。
    对应原程序 0x46d734 的校验（最长件 ≤ 最长棒；Σ可供 ≥ Σ需求）。
    """
    errors: List[str] = []
    warnings: List[str] = []

    if not pieces:
        errors.append("需求表为空：请至少填写一行「长度 / 根数」")
    if kerf < 0:
        errors.append("切割宽度不能为负：%d" % kerf)

    seen: Dict[int, int] = {}
    for p in pieces:
        if p.length <= 0:
            errors.append("长度必须为正整数：%s" % p)
            continue
        if p.demand < 0:
            errors.append("根数不能为负：%s" % p)
        elif p.demand == 0:
            warnings.append("长度 %d 的根数为 0，该行被忽略" % p.length)
        if p.length in seen:
            warnings.append("长度 %d 重复出现（%d 根 / %d 根），建议合并为一行"
                            % (p.length, seen[p.length], p.demand))
        seen[p.length] = seen.get(p.length, 0) + p.demand

    pos = [L for L in stock_lengths if L > 0]
    if not pos:
        errors.append("未填写原料长度")
    else:
        max_piece = max((p.length for p in pieces if p.length > 0), default=0)
        if max_piece > max(pos):
            errors.append("最长件 %d 超过最长原料 %d，无解" % (max_piece, max(pos)))
        # 短到连最短的一件都放不下的原料，永远用不上（注意：判据是最短件，不是最长件）
        min_piece = min((p.length for p in pieces if p.length > 0), default=0)
        small = sorted(L for L in pos if L < min_piece)
        if small:
            warnings.append("原料 %s 短于最短件 %d，永远用不上，建议删除"
                            % (", ".join(str(x) for x in small), min_piece))
    return errors, warnings


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(
        description="1D 下料优化（Project1.exe 算法还原，MIT）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    ap.add_argument("--demo", choices=["1", "2"], help="运行内置示例（对应原程序「例子1/2」）")
    ap.add_argument("--demand", nargs="*", metavar="根数:长度",
                    help="需求表，如 22:3800 11:3750 ...（顺序任意）")
    ap.add_argument("--stock", nargs="*", type=int, help="固定原料长度（最多 4 种）")
    ap.add_argument("--maxbar", nargs="*", type=int,
                    help="各原料的「需要根数」上限，省略=不限（原程序默认 9999）")
    ap.add_argument("--kerf", type=int, default=0, help="切割宽度（锯缝）")
    ap.add_argument("--variable", action="store_true", help="启用可变原料长度模式")
    ap.add_argument("--min", type=int, default=0, help="可变模式：最小原料长（0=自动）")
    ap.add_argument("--max", type=int, default=0, help="可变模式：最大原料长（0=自动）")
    ap.add_argument("--step", type=int, default=500, help="可变模式：单位长（步长）")
    ap.add_argument("--slots", type=int, default=4, choices=(1, 2, 3, 4),
                    help="可变模式：允许的原料长度种类数")
    ap.add_argument("--json", action="store_true", help="以 JSON 输出（供前端/对拍）")
    ap.add_argument("--quiet", action="store_true", help="只输出报表，不打印校验信息")
    args = ap.parse_args(argv)

    if args.demo == "1":
        pieces, stock, maxbar, kerf = (DEMO1_PIECES, DEMO1_STOCK,
                                       DEMO1_MAXBAR, DEMO1_KERF)
        variable = False
        selected: List[int] = []
    elif args.demo == "2":
        pieces, stock, maxbar, kerf = DEMO2_PIECES, [], None, DEMO2_KERF
        variable = True
        selected = []
    else:
        if not args.demand:
            ap.error("需要 --demand 或 --demo")
        pieces = []
        for d in args.demand:
            try:
                cnt, ln = d.split(":", 1)
                pieces.append(Piece(int(ln), int(cnt)))
            except ValueError:
                ap.error("--demand 的格式应为 根数:长度，收到 %r" % d)
        stock = args.stock or []
        maxbar = args.maxbar
        kerf = args.kerf
        variable = args.variable
        selected = []

    try:
        if variable:
            # 原程序例子2 的组合框取资源串 #9「两个长度」→ slots=2（IDR 复盘确认）
            lo, hi, st, slots = ((DEMO2_MIN, DEMO2_MAX, DEMO2_STEP, 2)
                                 if args.demo == "2"
                                 else (args.min, args.max, args.step, args.slots))
            res, selected = solve_variable(pieces, lo, hi, st, kerf, slots)
        else:
            errors, warnings = validate_input(pieces, stock, kerf)
            if not args.quiet:
                for w in warnings:
                    print("[警告] " + w, file=sys.stderr)
            if errors:
                for e in errors:
                    print("[错误] " + e, file=sys.stderr)
                return 2
            res = solve_fixed(pieces, stock, maxbar, kerf)
    except ValueError as exc:
        print("[错误] %s" % exc, file=sys.stderr)
        return 2

    if args.json:
        payload = res.to_dict()
        if variable:
            payload["selected_lengths"] = selected
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        if variable:
            print("选中原料长度: %s" % selected)
        print(format_report(pieces, res, kerf))
    return 0


if __name__ == "__main__":
    sys.exit(main())
