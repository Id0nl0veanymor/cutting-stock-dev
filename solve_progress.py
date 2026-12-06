# -*- coding: utf-8 -*-
"""步进求解脚手架：在编排层复刻内核外层枚举循环，提供进度/停止钩子。

对应《二创任务规划与交接.md》§5.1 反汇编复盘规格（语义保真要求）：

- 停止标志：对应原程序 gvar_00476C18（1 字节语义）。停止按钮处理器
  @0x471F34 只有一句置位；标志复位在每次计算开始（@0x46EF1B/@0x46F097）。
  复盘要求"停止标志在每层枚举循环检查"——冻结内核的 DFS 内层不可插桩，
  由进程级 kill 覆盖（子进程被杀整棵枚举树瞬时消失）；本模块在**编排层
  可达的最外层迭代单元边界**（固定模式=case，可变模式=元组）检查标志，
  粒度忠实对应 @0x46ECB6 起的外层循环检查点。
- 进度：对应 ProgressBar1 @0x46F304——Max = 预计算的循环总量
  （gvar_00476C28，干跑枚举数），每完成一个迭代单元上报一次
  （@0x46F3B4）。粒度 = case/元组级，不是每件料。
- 自动早停：对应 @0x46ECA1——可变模式累计用量达到需求总长（零浪费，
  @0046ec9e）时自动终止搜索。不引入原程序没有的"时间预算"概念。

**不 import 任何内核私有函数，只使用 cutting_stock 公开 API**
（solve_subset / solve_fixed / UNLIMITED）；外层枚举顺序、守卫与去重
逻辑逐行复刻自 cutting_stock.solve_fixed / solve_variable 的公开实现
（idx_sets 顺序表来自内核 0x46f300..0x46f5c7 置零表复盘注释），
与内核严格一致，由黄金等价测试锁死。
"""

from __future__ import annotations

from typing import Callable, List, Optional, Tuple

from cutting_stock import UNLIMITED, CaseResult, Piece, solve_fixed, solve_subset

# ---------------------------------------------------------------------------
# 停止标志（对应 gvar_00476C18）
# ---------------------------------------------------------------------------


class StopFlag:
    """对应原程序 gvar_00476C18 的全局停止标志（1 字节语义）。

    set()  = ButtonstopClick @0x471F34 的 flag:=1（一句置位即返回）；
    reset()= 每次计算开始清 0（@0x46EF1B 案例循环入口 / @0x46F097 固定模式入口）。
    """

    def __init__(self) -> None:
        self._v: int = 0

    def set(self) -> None:
        """置停止位（按钮/信号处理器调用，一句置位即返回）。"""
        self._v = 1

    def reset(self) -> None:
        """清停止位（每次计算开始，忠实 @0x46EF1B/@0x46F097）。"""
        self._v = 0

    @property
    def stopped(self) -> bool:
        return self._v == 1


# 模块级全局停止标志：multi_profile.run_pipeline 每次入口 reset；
# entry_exe 的 SIGTERM/SIGINT 处理器 set（忠实原程序"全局标志位"载体）。
STOP_FLAG = StopFlag()


# 回调类型
ProgressCb = Callable[[dict], None]   # 收到协议 dict（@PROGRESS 同构）
StopCheck = Callable[[], bool]        # 返回 True = 要求停止


# ---------------------------------------------------------------------------
# 固定模式：15-case 外层脚手架复刻（对应 solve_fixed 0x46f300..0x470c86）
# ---------------------------------------------------------------------------

# 规格子集顺序表：逐行复刻自内核 solve_fixed 的 idx_sets（case 1..15 的精确
# 顺序决定同总料方案之间的并列取舍——原程序严格小于才替换）。
_IDX_SETS = (
    (0, 1, 2, 3),                                      # case 1: 全部 4 种
    (1, 2, 3), (0, 2, 3), (0, 1, 3), (0, 1, 2),        # case 2..5: 三种
    (2, 3), (1, 3), (1, 2), (0, 3), (0, 1), (0, 2),    # case 6..11: 两种
    (3,), (1,), (0,), (2,),                            # case 12..15: 一种
)


def _prepare_slots(stock_lengths: List[int],
                   max_bars: Optional[List[Optional[int]]],
                   pieces: List[Piece]) -> Tuple[List[int], List[int]]:
    """复刻 solve_fixed 的槽位归一化（补零 / 9999 安全上界 / 重复棒长合并）。

    逐行对应内核实现：重复槽位的"需要根数"累加；UNLIMITED 及以上视为
    不限并替换为安全上界（件数总和 + 1）。
    """
    ls = list(stock_lengths) + [0] * (4 - len(stock_lengths))
    avail = list(max_bars) if max_bars else [UNLIMITED] * 4
    avail += [UNLIMITED] * (4 - len(avail))
    safe_bound = sum(max(p.demand, 0) for p in pieces) + 1
    avail = [safe_bound if a >= UNLIMITED else a for a in avail]
    # 重复棒长去重（bars_used 以长度为键，不去重根数会被静默覆盖）
    if len([x for x in ls if x > 0]) != len(set(x for x in ls if x > 0)):
        merged: dict = {}
        for L, a in zip(ls, avail, strict=False):
            if L > 0:
                merged[L] = merged.get(L, 0) + a
        ls = list(merged.keys()) + [0] * (4 - len(merged))
        avail = list(merged.values()) + [UNLIMITED] * (4 - len(merged))
    return ls, avail


def precompute_fixed_total(pieces: List[Piece],
                           stock_lengths: List[int]) -> int:
    """干跑 15-case 顺序（与 solve_fixed 的 idx_sets + max(sub_ls) 守卫一致），
    返回将实际求解的 case 数 → 进度 Max（对应 gvar_00476C28 预计算总量）。

    只复刻守卫（max(sub_ls) >= max_dem 才求解）；complete 排除与方案去重
    发生在求解之后，同样计为迭代单元。O(15) 无求解成本。
    """
    ls, _avail = _prepare_slots(stock_lengths, None, pieces)
    max_dem = max((p.length for p in pieces), default=0)
    count = 0
    for idxs in _IDX_SETS:
        sub_ls = [ls[i] for i in idxs]
        if max(sub_ls) < max_dem:
            continue          # 0x46f5c7 处的 maxDemLen<=maxStockLen 守卫
        count += 1
    return count


def solve_fixed_stepwise(
    pieces: List[Piece],
    stock_lengths: List[int],
    max_bars: Optional[List[Optional[int]]],
    kerf: int,
    *,
    flag: StopFlag,
    on_progress: Optional[ProgressCb] = None,
    on_unit_done: Optional[StopCheck] = None,
) -> Tuple[Optional[CaseResult], Optional[str]]:
    """逐 case 复刻 solve_fixed 外层（import 公开 solve_subset 求解单 case）。

    每个通过守卫的 case = 一个迭代单元：solve_subset 完成后发进度
    （on_progress({"done":i,"total":pre})，对应 @0x46F3B4），再经
    on_unit_done() 检查停止（True → 整体返回 (None, "user")，对应
    @0x46ECB6 的"flag=1 即跳出"）。case 顺序/守卫/去重/取 min 与
    solve_fixed 严格一致（黄金等价测试锁死）。

    返回 (result, stop_reason)：正常 reason=None；用户停止 reason="user"；
    无可行方案时抛出与内核相同的 ValueError。
    """
    if flag.stopped:
        return None, "user"
    total = precompute_fixed_total(pieces, stock_lengths)
    ls, avail = _prepare_slots(stock_lengths, max_bars, pieces)
    sorted_pieces = sorted(pieces, key=lambda p: p.length, reverse=True)
    max_dem = max((p.length for p in pieces), default=0)

    results: List[CaseResult] = []
    seen_sigs: set = set()
    done = 0

    for idxs in _IDX_SETS:
        sub_ls = [ls[i] for i in idxs]
        sub_av = [avail[i] for i in idxs]
        if max(sub_ls) < max_dem:
            continue          # 0x46f5c7 守卫
        if flag.stopped:
            return None, "user"       # 循环继续条件上的标志检查（@0x46ECB6 语义）
        r = solve_subset(sorted_pieces, sub_ls, sub_av, kerf)
        done += 1
        if on_progress is not None:
            on_progress({"done": done, "total": total})
        # 单元完成边界：标志位或回调要求停止 → 整体收敛退出
        if flag.stopped or (on_unit_done is not None and on_unit_done()):
            return None, "user"
        if not r.complete:
            continue          # 需求未全部满足的 case 被排除（0x476c48 标志位）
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
    return min(results, key=lambda r: r.total), None


# ---------------------------------------------------------------------------
# 可变模式：sub_46de70 元组四重循环复刻
# ---------------------------------------------------------------------------


def _variable_levels(pieces: List[Piece], min_len: int, max_len: int,
                     step: int, slots: int):
    """归一化参数并按"由粗到细"产出各层 (coarse, r1, rX)。

    逐行复刻 solve_variable 的归一化与粗步长计算：
    - max_len<=0 → 按最长件向上取整；min>max → 重置为最短件长（0x46e074）；
      max_len < 最长件 → 向上取整（0x46e0a7）；
    - 粗步长 = 10^(位数-1)（0x46e40b..0x46e49a），逐轮 /10 收敛到单位长；
    - L1 下界 = max(min_len, ceil(max_dem, st), st)（@0046e506）；
      槽位 2..4 下界 = ceil(max(min_len, min_piece, st), st)（@0046e544）。
    """
    if step <= 0:
        step = 1
    max_dem = max((p.length for p in pieces), default=0)
    min_piece = min((p.length for p in pieces), default=0)   # 0046e03a..0046e072
    if max_len <= 0:
        max_len = ((max_dem + step - 1) // step) * step
    if min_len > max_len:
        min_len = min_piece
    if max_len < max_dem:
        max_len = ((max_dem + step - 1) // step) * step

    nsteps = (max_len - min_len) // step
    if nsteps < 1:
        nsteps = 1
    coarse = 10 ** (len(str(nsteps)) - 1)

    while coarse >= 1:
        st = step * coarse

        def ceil_to(x: int, s: int) -> int:
            return ((x + s - 1) // s) * s

        lo1 = max(min_len, ceil_to(max_dem, st), st)           # @0046e506
        loX = ceil_to(max(min_len, min_piece, st), st)         # @0046e544
        yield coarse, range(lo1, max_len + 1, st), range(loX, max_len + 1, st)
        coarse //= 10


def _iter_variable_units(pieces: List[Piece], min_len: int, max_len: int,
                         step: int, slots: int, seen: set):
    """按内核精确顺序产出通过 重复拒绝 + 排序键查重 的元组 (tup, nz)。

    复刻 sub_46de70 元组四重循环：
    - 槽位各自独立迭代（无顺序约束，允许 L2>L1）；slots<4 的槽位取 0；
    - 含重复非零长度的元组被直接拒绝（0046cda8 的重复标志）；
    - 元组按排序后键查重 check-and-add（0046cd48），跨由粗到细各层级持久。
    seen 由调用方持有（干跑预计算与实跑各自独立 / 跨层级持久）。
    """
    for _coarse, r1, rX in _variable_levels(pieces, min_len, max_len,
                                            step, slots):
        for L1 in r1:
            for L2 in (rX if slots >= 2 else [0]):
                for L3 in (rX if slots >= 3 else [0]):
                    for L4 in (rX if slots >= 4 else [0]):
                        tup = (L1, L2, L3, L4)
                        nz = [x for x in tup if x > 0]
                        if len(set(nz)) != len(nz):
                            continue        # 重复长度 → 0046cda8 拒绝
                        key = tuple(sorted(tup))
                        if key in seen:
                            continue        # 已评估过的组合（排序键查重）
                        seen.add(key)
                        yield tup, nz


def precompute_variable_total(pieces: List[Piece], min_len: int, max_len: int,
                              step: int, slots: int) -> int:
    """干跑 sub_46de70 元组枚举（含重复长度拒绝 + 排序键查重，与内核完全同序），
    返回将实际评估的元组数。O(枚举) 无求解成本。

    注意：可变模式零浪费自动早停会让实跑提前结束，此时实际迭代单元数
    < 预计算总量（进度条未走满即收工，忠实原程序行为）。
    """
    seen: set = set()
    count = 0
    for _tup, _nz in _iter_variable_units(pieces, min_len, max_len, step,
                                          slots, seen):
        count += 1
    return count


def solve_variable_stepwise(
    pieces: List[Piece],
    min_len: int,
    max_len: int,
    step: int,
    kerf: int,
    slots: int,
    *,
    flag: StopFlag,
    on_progress: Optional[ProgressCb] = None,
    on_unit_done: Optional[StopCheck] = None,
) -> Tuple[Optional[CaseResult], List[int], Optional[str]]:
    """逐元组复刻 sub_46de70 外层四重循环（粗细步长、查重、重复拒绝）。

    每元组调内核公开 solve_fixed（case_seen 跨元组持久，对应 00476c24
    在整轮搜索内持久）。每个通过查重的元组 = 一个迭代单元：solve_fixed
    完成后发进度，再检查停止（True → 返回 (None, [], "user")）。
    total == total_demand 时返回早停 (res, ls, "zero_waste")（对应
    @0x46ECA1/@0046ec9e 零浪费自动早停——早停优先于停止检查，忠实原程序
    "算到目标自动收工"语义）。其余行为与 solve_variable 严格一致。
    """
    if flag.stopped:
        return None, [], "user"
    sorted_pieces = sorted(pieces, key=lambda p: p.length, reverse=True)
    total_demand = sum(p.length * p.demand for p in pieces)
    total = precompute_variable_total(pieces, min_len, max_len, step, slots)

    best_res: Optional[CaseResult] = None
    best_ls: List[int] = []
    best_total = 10 ** 9
    seen: set = set()          # 元组查重（排序键），跨层级持久
    case_seen: set = set()     # case 查重，随 00476c24 在整轮搜索内持久
    done = 0

    for _tup, nz in _iter_variable_units(sorted_pieces, min_len, max_len,
                                         step, slots, seen):
        if flag.stopped:
            return None, [], "user"   # 循环继续条件上的标志检查（@0x46ECB6 语义）
        r = solve_fixed(sorted_pieces, nz, None, kerf,
                        try_subsets=True, case_seen=case_seen)
        done += 1
        if on_progress is not None:
            on_progress({"done": done, "total": total})
        if 0 < r.total < best_total:
            best_total, best_res, best_ls = r.total, r, nz
            if r.total == total_demand:          # 0046ec9e 零浪费 → 终止
                return best_res, best_ls, "zero_waste"
        # 单元完成边界：标志位或回调要求停止 → 整体收敛退出
        if flag.stopped or (on_unit_done is not None and on_unit_done()):
            return None, [], "user"

    if best_res is None:
        raise ValueError("可变模式搜索无候选：请检查最小/最大长与单位长（步长）")
    return best_res, best_ls, None
