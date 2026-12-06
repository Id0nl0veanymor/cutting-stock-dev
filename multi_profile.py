# -*- coding: utf-8 -*-
"""
多型材编排层 —— 一次运行同时处理多种型材并输出各组优化结果。

对应 VBA 插件「阳光房易画」模块2 NEW自动优化 的多型材行为
（参考 reference/xlam_阳光房易画/，语义经源码逐行核对）：

- 分组维度：颜色 + 编号（同编号不同颜色不混料），组序 = 首次出现顺序；
- 同一长度的不同切割角度合并进同一个长度桶，角度随件走；
- 角度队列后进先出（LIFO）：放置第 k 件时取队列倒数第 k 个角度
  （VBA: Split(队列,";")(剩余数量-1)，模块2:149）；
- 需求明细 [长度X数量] 按长度降序，每 9 项换行（模块2:157-163）；
- 方案行 5800[90/45]×1 920[90/90]×1 按放置顺序合并同款（模块2:170-172）。

与 VBA 的**有意差异**（VBA 缺陷不复制，见下料算法与源码分析.md 缺陷清单）：
- 每组求解使用逆向内核 cutting_stock（固定/可变模式），不是 VBA 的单定尺 FFD；
- 锯缝口径 = 件间 n−1 刀（与 Delphi 原版一致），VBA 是每件一刀；
- 不做 VBA 的 显示长度+50 与 支数-0.5 修正（记账口径缺陷）；
- 组利用率 = 需求总长 / 原料总长（账实相符口径）。

本模块只做编排（分组/角度/合并/输出），不改动内核。
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import os
import sys
from collections import OrderedDict
from dataclasses import dataclass, field, replace
from typing import Dict, List, Optional, Tuple

from cutting_stock import CaseResult, Piece, solve_fixed, solve_variable
from solve_progress import (STOP_FLAG, precompute_fixed_total,          # noqa: F401
                            precompute_variable_total,
                            solve_fixed_stepwise, solve_variable_stepwise)

# ---------------------------------------------------------------------------
# 输入行 / 分组
# ---------------------------------------------------------------------------


@dataclass
class ProfileRow:
    """型材汇总的一行（对应 VBA 输入表 A-G 列）。"""

    number: str          # 型材编号
    name: str            # 型材名称
    length: float        # 切割长度
    qty: int             # 数量
    angle: str = ""      # 切割角度（可空）
    color: str = ""      # 型材颜色（可空）
    spec: str = ""       # 型材规格（规格库外键，如 "120x120 3.0"）
    stock_override: str = ""   # 行级来料覆盖（逗号分隔，优先级最高）
    mode_override: str = ""    # 行级优化模式覆盖（"" =跟随全局；spec/fixed/variable）


@dataclass
class ProfileGroup:
    """一个「颜色+编号」分组（对应 VBA 的 被切割的材料）。"""

    color: str
    number: str
    name: str
    demand: "OrderedDict[int, int]"            # 长度 -> 件数（首现顺序）
    angles: "OrderedDict[int, List[str]]"      # 长度 -> 角度队列（按行序追加）

    @property
    def key(self) -> Tuple[str, str]:
        return (self.color, self.number)

    @property
    def total_demand(self) -> int:
        return sum(L * n for L, n in self.demand.items())

    @property
    def total_pieces(self) -> int:
        return sum(self.demand.values())


def group_rows(rows: List[ProfileRow]) -> "OrderedDict[Tuple[str, str], ProfileGroup]":
    """
    按「颜色+编号」分组，组序 = 首次出现顺序（VBA 字典插入序）。

    同长度不同角度合并进同一长度桶；角度队列按行序追加
    （与 VBA 数量需求 → 优化单长度汇总2 的构建顺序一致，模块2:100-116）。
    """
    groups: "OrderedDict[Tuple[str, str], ProfileGroup]" = OrderedDict()
    for r in rows:
        key = (r.color, r.number)
        g = groups.get(key)
        if g is None:
            g = ProfileGroup(color=r.color, number=r.number, name=r.name,
                             demand=OrderedDict(), angles=OrderedDict())
            groups[key] = g
        g.demand[r.length] = g.demand.get(r.length, 0) + r.qty
        g.angles.setdefault(r.length, []).extend([r.angle] * r.qty)
    return groups


# ---------------------------------------------------------------------------
# 求解配置与逐组求解
# ---------------------------------------------------------------------------


@dataclass
class SolveConfig:
    """全体组共用的求解参数（固定模式与可变模式二选一）。"""

    mode: str = "spec"                     # "fixed" | "variable" | "spec"
    kerf: int = 5                          # 锯缝（件间 n−1 刀；45°/90° 统一参数）
    stock_lengths: Optional[List[int]] = None   # 固定模式：原料规格（≤4 种）
    max_bars: Optional[List[Optional[int]]] = None  # 固定模式：各规格根数上限
    min_len: int = 0                       # 可变模式：最小长
    max_len: int = 0                       # 可变模式：最大长
    step: int = 0                          # 可变模式：步长
    slots: int = 4                         # 可变模式：槽位数
    remnant_threshold: int = 500           # 余料/废料显示分界（仅标注，不影响计算）


@dataclass
class PlanBar:
    """一根料的方案（同文本合并后带 times）。"""

    bar_len: int
    keys: "OrderedDict[Tuple[int, str], int]"   # (长度, 角度) -> 件数，放置顺序
    text: str
    waste: int
    times: int = 1


@dataclass
class GroupResult:
    """一组的完整结果。error 非 None 表示该组求解失败（不影响其他组）。"""

    group: ProfileGroup
    res: Optional[CaseResult] = None
    bars: List[PlanBar] = field(default_factory=list)
    used_lengths: Tuple[int, ...] = ()
    error: Optional[str] = None
    mode: str = ""         # 该组实际使用的求解模式（含行级覆盖，用户 2026-11-28）

    @property
    def total_bars(self) -> int:
        return sum(b.times for b in self.bars)

    @property
    def material_total(self) -> int:
        if self.res is not None:
            return self.res.total
        return sum(b.bar_len * b.times for b in self.bars)

    @property
    def utilization(self) -> Optional[float]:
        m = self.material_total
        return None if not m else self.group.total_demand / m


def solve_group(group: ProfileGroup, cfg: SolveConfig,
                stock: Optional[List[int]] = None) -> GroupResult:
    """对一组需求调用逆向内核求解。失败返回 error，不抛出。

    spec 模式下 stock 为该组经规格库解析出的候选来料（必传）。
    """
    pieces = [Piece(L, n) for L, n in
              sorted(group.demand.items(), key=lambda kv: -kv[0])]
    try:
        if cfg.mode == "variable":
            res, used = solve_variable(pieces, cfg.min_len, cfg.max_len,
                                       cfg.step, cfg.kerf, cfg.slots)
            return GroupResult(group=group, res=res, used_lengths=tuple(used))
        use_stock = stock if cfg.mode == "spec" else (cfg.stock_lengths or [])
        if cfg.mode == "spec" and not use_stock:
            return GroupResult(group=group, error="规格选型未得到候选来料")
        res = solve_fixed(pieces, use_stock, cfg.max_bars, cfg.kerf)
        return GroupResult(group=group, res=res,
                           used_lengths=tuple(l for l in use_stock if l))
    except Exception as exc:                          # noqa: BLE001
        return GroupResult(group=group, error=str(exc))


def expand_bars(gres: GroupResult, kerf: int) -> List[PlanBar]:
    """
    把内核模式展开成逐根方案，并按 VBA 规则分配角度。

    角度 LIFO：每放置一件取该长度队列的最后一个（模块2:149 取
    Split(队列,";")(剩余数量-1) 后剩余数量递减，等价于从队尾弹出）。
    组内放置顺序 = 模式首现顺序 × 棒内件长降序，与 VBA 的装料顺序同构。
    """
    res = gres.res
    if res is None:
        return []
    queues: Dict[int, List[str]] = {L: list(a) for L, a in gres.group.angles.items()}
    bars: List[PlanBar] = []
    for (bar_len, counts), (times, waste) in res.patterns.items():
        for _ in range(times):
            keys: "OrderedDict[Tuple[int, str], int]" = OrderedDict()
            for c, p in zip(counts, res.pieces, strict=False):
                for _ in range(c):
                    q = queues.get(p.length) or []
                    angle = q.pop() if q else ""
                    k = (p.length, angle)
                    keys[k] = keys.get(k, 0) + 1
            text = "  ".join(_key_text(k, v) for k, v in keys.items())
            bars.append(PlanBar(bar_len=bar_len, keys=keys, text=text, waste=waste))
    # 同文本合并（VBA 切割方案列表，模块2:176-178），保留首现顺序
    merged: "OrderedDict[str, PlanBar]" = OrderedDict()
    for b in bars:
        if b.text in merged:
            merged[b.text].times += 1
        else:
            merged[b.text] = b
    return list(merged.values())


def _key_text(key: Tuple[int, str], count: int) -> str:
    length, angle = key
    if angle:
        return "%d[%s]×%d" % (length, angle, count)
    return "%d×%d" % (length, count)


def _group_mode_map(rows: List[ProfileRow], cfg: SolveConfig,
                    warns: Optional[List[str]] = None) -> "Dict[Tuple[str, str], str]":
    """组 -> 实际求解模式：首条非空行级「优化模式」覆盖全局（用户 2026-11-28）。

    无法识别的行级值告警并忽略（跟随全局）。"""
    rows_by_key: "Dict[Tuple[str, str], List[ProfileRow]]" = {}
    for r in rows:
        rows_by_key.setdefault((r.color, r.number), []).append(r)
    modes: "Dict[Tuple[str, str], str]" = {}
    for key, grp_rows in rows_by_key.items():
        raw = next((x.mode_override for x in grp_rows if x.mode_override), "")
        m = norm_mode_override(raw)
        if raw and not m and warns is not None:
            warns.append("组 %s/%s 行级「优化模式」%r 无法识别，按全局模式 %s 处理"
                         % (key[0], key[1], raw, cfg.mode))
        # T20（2026-12-06）：同组多行填了不同的行级「优化模式」→ 明确告警；
        # 生效语义保持「首条非空」不变（与行级来料覆盖同口径）。
        distinct = sorted({norm_mode_override(x.mode_override) for x in grp_rows
                           if norm_mode_override(x.mode_override)})
        if len(distinct) > 1 and warns is not None:
            warns.append(
                "组 %s/%s 行级「优化模式」冲突（%s），按首条非空 %s 生效"
                % (key[0], key[1],
                   "、".join(_MODE_LABELS_ZH.get(v, v) for v in distinct),
                   _MODE_LABELS_ZH.get(m, m) if m
                   else _MODE_LABELS_ZH.get(cfg.mode, cfg.mode)))
        modes[key] = m or cfg.mode
    return modes


def solve_multi(rows: List[ProfileRow], cfg: SolveConfig,
                group_stock: "Optional[Dict[Tuple[str, str], List[int]]]" = None
                ) -> List[GroupResult]:
    """一次运行处理全部型材：分组 → 逐组求解 → 角度展开。

    spec 模式下 group_stock 提供 (颜色, 编号) -> 候选来料长度；
    行级「优化模式」可按组覆盖（覆盖为 spec 但无候选时按失败组报告）。
    """
    modes = _group_mode_map(rows, cfg)
    out: List[GroupResult] = []
    for g in group_rows(rows).values():
        gcfg = replace(cfg, mode=modes.get(g.key, cfg.mode))
        gres = solve_group(g, gcfg,
                           stock=group_stock.get(g.key) if group_stock else None)
        gres.mode = gcfg.mode
        gres.bars = expand_bars(gres, cfg.kerf)
        out.append(gres)
    return out


# ---------------------------------------------------------------------------
# 报告（结构对齐 VBA「优化方案」：块头 / 需求明细 / 方案行）
# ---------------------------------------------------------------------------


def _demand_detail(group: ProfileGroup) -> str:
    """[长度X数量] 长度降序，每 9 项换行（模块2:157-163）。"""
    parts = ["[%dX%d]" % (L, group.demand[L])
             for L in sorted(group.demand, reverse=True)]
    lines = ["   ".join(parts[i:i + 9]) for i in range(0, len(parts), 9)]
    return ("\n" + "    ").join(lines)


def _waste_tag(waste: int, cfg: SolveConfig) -> str:
    """余料/废料显示标注（仅标注，不影响计算，不建余料库）。"""
    if waste <= 0:
        return ""
    return "（余料）" if waste >= cfg.remnant_threshold else "（废料）"


_MODE_LABELS_ZH = {"spec": "规格选型", "fixed": "固定", "variable": "可变"}


def format_multi_report(results: List[GroupResult], cfg: SolveConfig) -> str:
    out: List[str] = []
    if cfg.mode == "variable":
        out.append("模式: 原料长度可变  范围 %d-%d  步长 %d  槽位 %d  锯缝 %d"
                   % (cfg.min_len, cfg.max_len, cfg.step, cfg.slots, cfg.kerf))
    elif cfg.mode == "spec":
        out.append("模式: 规格选型（按型材规格库，断货规格自动剔除）  锯缝 %d"
                   % cfg.kerf)
    else:
        out.append("模式: 指定原料规格  %s  锯缝 %d"
                   % (",".join(str(s) for s in (cfg.stock_lengths or [])),
                      cfg.kerf))
    total_mat = 0
    for i, r in enumerate(results, 1):
        g = r.group
        out.append("")
        out.append("【%d】%s  编号:%s  颜色:%s  件型 %d 种 / %d 件"
                   % (i, g.name, g.number or "-", g.color or "-",
                      len(g.demand), g.total_pieces))
        if r.mode and r.mode != cfg.mode:
            out.append("    行级优化模式: %s"
                       % _MODE_LABELS_ZH.get(r.mode, r.mode))
        if r.error is not None:
            out.append("    求解失败: %s" % r.error)
            continue
        out.append("    采用棒长: %s" %
                   " ".join(str(x) for x in r.used_lengths))
        out.append("    需求明细: %s" % _demand_detail(g))
        out.append("    切割方案:")
        for j, b in enumerate(r.bars, 1):
            out.append("    %d#  %s   | 长度 %d | %d 根 | 余料 %d%s | 单根利用率 %.1f%%"
                       % (j, b.text, b.bar_len, b.times, b.waste,
                          _waste_tag(b.waste, cfg),
                          100.0 * (b.bar_len - b.waste) / b.bar_len))
        util = r.utilization
        out.append("    支数合计: %d  总原料: %d  需求总长: %d  组利用率: %s"
                   % (r.total_bars, r.material_total, g.total_demand,
                      "%.1f%%" % (100.0 * util) if util is not None else "-"))
        total_mat += r.material_total
    done = [r for r in results if r.error is None]
    if done:
        demand_ok = sum(r.group.total_demand for r in done)
        demand_fail = sum(r.group.total_demand for r in results) - demand_ok
        out.append("")
        out.append("=== 汇总: %d 组（成功 %d / 失败 %d）  总原料 %d  成功组需求 %d  总利用率 %s ==="
                   % (len(results), len(done), len(results) - len(done),
                      total_mat, demand_ok,
                      "%.1f%%" % (100.0 * demand_ok / total_mat) if total_mat else "-"))
        if demand_fail:
            out.append("（失败组需求 %d 未计入总利用率）" % demand_fail)
            if cfg.mode == "variable":
                out.append("  常见原因：组内件型太少，可变模式槽位被迫取同一值"
                           "而被查重拒绝——改用 --mode fixed 单独求解该组，"
                           "或调整最小/最大长与步长。")
            elif cfg.mode == "spec":
                out.append("  常见原因：候选来料全断货或超 4 种上限——"
                           "在规格库维护状态/精简规格，或用行级「来料规格」覆盖；"
                           "也可用行级「优化模式」列让该组单独按 固定/可变 求解。")
    return "\n".join(out)


# ---------------------------------------------------------------------------
# Excel / CSV 输入输出
# ---------------------------------------------------------------------------

_COL_ALIASES = {
    "number": ("型材编号", "编号"),
    "name": ("型材名称", "名称"),
    "spec": ("型材规格", "规格", "截面"),
    "length": ("切割长度", "长度", "件长"),
    "qty": ("型材数量", "数量", "根数"),
    "angle": ("切割角度", "角度"),
    "color": ("型材颜色", "颜色"),
    "stock_override": ("来料规格", "来料覆盖", "选料覆盖"),
    "mode_override": ("优化模式", "优化方式", "求解模式"),
}

# 行级「优化模式」取值归一化：空 = 跟随全局；中英文别名 → 内部值
_MODE_OVERRIDE_ALIASES = {
    "spec": "spec", "规格选型": "spec",
    "fixed": "fixed", "固定": "fixed", "固定来料": "fixed",
    "variable": "variable", "可变": "variable", "可变步长": "variable", "步长": "variable",
}


def norm_mode_override(v: object) -> str:
    """行级模式覆盖值归一化；识别不了返回 ""（调用方负责告警）。"""
    t = str(v or "").strip()
    if not t:
        return ""
    key = t.lower()
    if key in _MODE_OVERRIDE_ALIASES:
        return _MODE_OVERRIDE_ALIASES[key]
    return t if t in set(_MODE_OVERRIDE_ALIASES.values()) else ""


def _map_header(header: List[str]) -> Optional[Dict[str, str]]:
    """列名 → 字段映射；至少要有 编号+长度+数量 才算有效表头。"""
    m: Dict[str, str] = {}
    for field_name, aliases in _COL_ALIASES.items():
        for h in header:
            if h and h.strip() in aliases:
                m[field_name] = h
                break
    if all(k in m for k in ("number", "length", "qty")):
        return m
    return None


def _norm_length(v: object, warns: List[str]) -> int:
    """内核件长为整数；非整数输入四舍五入并告警（VBA 存在小数长度）。"""
    f = float(v)                                  # type: ignore[arg-type]
    r = int(round(f))
    if abs(f - r) > 1e-9:
        warns.append("长度 %s 非整数，已取整为 %d" % (v, r))
    return r


def read_input(path: str) -> Tuple[List[ProfileRow], List[str]]:
    """读 xlsx / csv 输入表。返回 (行列表, 告警)。"""
    warns: List[str] = []
    rows_raw: List[Dict[str, object]] = []
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        ws = wb["型材汇总"] if "型材汇总" in wb.sheetnames else wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_map = None
        header: List[str] = []
        for r in rows_iter:
            if r is None or all(c is None or str(c).strip() == "" for c in r):
                continue
            vals = [str(c).strip() if c is not None else "" for c in r]
            if header_map is None:
                hm = _map_header(vals)
                if hm:
                    header_map, header = hm, vals
                continue
            rows_raw.append({k: r[header.index(h)] for h, k in
                             ((header_map[f], f) for f in header_map)})
    else:
        with open(path, "rb") as fh:
            raw = fh.read()
        text = None
        for enc in ("utf-8-sig", "utf-8", "gbk"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("无法识别文件编码: %s" % path)
        reader = csv.reader(io.StringIO(text))
        header_map = None
        header: List[str] = []
        for vals in reader:
            if not vals or all(not str(c).strip() for c in vals):
                continue
            if header_map is None:
                hm = _map_header([str(v).strip() for v in vals])
                if hm:
                    header_map, header = hm, [str(v).strip() for v in vals]
                continue
            rows_raw.append({k: vals[header.index(h)] for h, k in
                             ((header_map[f], f) for f in header_map)})
    if header_map is None:
        raise ValueError("输入表中未找到表头（需要 编号/长度/数量 列）")

    rows: List[ProfileRow] = []
    for i, rec in enumerate(rows_raw, 1):
        try:
            rows.append(ProfileRow(
                number=str(rec.get("number", "")).strip(),
                name=str(rec.get("name", "")).strip(),
                length=_norm_length(rec.get("length"), warns),
                qty=int(float(rec.get("qty"))),       # type: ignore[arg-type]
                angle=str(rec.get("angle", "") or "").strip(),
                color=str(rec.get("color", "") or "").strip(),
                spec=str(rec.get("spec", "") or "").strip(),
                stock_override=str(rec.get("stock_override", "") or "").strip(),
                mode_override=str(rec.get("mode_override", "") or "").strip()))
        except (TypeError, ValueError) as exc:
            raise ValueError("第 %d 数据行无法解析: %r (%s)" % (i, rec, exc)) from exc
    if not rows:
        raise ValueError("输入表中没有数据行")
    return rows, warns


# 输入契约版本（--from-json，input v1.0；与输出 JSON_VERSION 相互独立）
INPUT_CONTRACT_VERSION = "1.0"


def load_input_json(path: str):
    """读 JSON 输入契约（input v1.0）。

    返回 ``(rows, warns, lib, lib_warns, cfg)``，供 run_pipeline 注入，
    与 xlsx 通道的 read_input + load_spec_library + SolveConfig 等价。
    契约结构见 ``shared/schema``（独立版仓）/ 本文件顶部注释。
    """
    # utf-8-sig 容忍潜在 BOM（契约规定无 BOM，此处仅作健壮性兜底）
    with open(path, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    ver = str(data.get("version", "")).strip()
    if ver and ver != INPUT_CONTRACT_VERSION:
        raise ValueError("不支持的输入契约版本 %r（当前支持 %s）"
                         % (ver, INPUT_CONTRACT_VERSION))
    c = data.get("config") or {}
    mode = str(c.get("mode", "spec"))
    # 镜像 argparse --stock：缺省/空 → None（与 CLI 通道 cfg.stock_lengths 一致）
    sl = c.get("stock_lengths")
    stock_lengths = [int(x) for x in sl] if sl else None
    max_bars = None
    if mode == "fixed" and c.get("max_bars"):
        max_bars = [None if x in (None, "", "-", "None") else int(x)
                    for x in c["max_bars"]]
    cfg = SolveConfig(mode=mode, kerf=int(c.get("kerf", 5)),
                      stock_lengths=stock_lengths, max_bars=max_bars,
                      min_len=int(c.get("min_len", 4000)),
                      max_len=int(c.get("max_len", 7000)),
                      step=int(c.get("step", 500)),
                      slots=int(c.get("slots", 4)),
                      remnant_threshold=int(c.get("remnant_threshold", 500)))

    warns: List[str] = []
    rows: List[ProfileRow] = []
    for i, rec in enumerate(data.get("rows") or [], 1):
        try:
            rows.append(ProfileRow(
                number=str(rec.get("number", "")).strip(),
                name=str(rec.get("name", "")).strip(),
                length=_norm_length(rec.get("length"), warns),
                qty=int(float(rec.get("qty"))),
                angle=str(rec.get("angle", "") or "").strip(),
                color=str(rec.get("color", "") or "").strip(),
                spec=str(rec.get("spec", "") or "").strip(),
                stock_override=str(rec.get("stock_override", "") or "").strip(),
                mode_override=str(rec.get("mode_override", "") or "").strip()))
        except (TypeError, ValueError) as exc:
            raise ValueError("第 %d 数据行无法解析: %r (%s)" % (i, rec, exc)) from exc
    if not rows:
        raise ValueError("输入契约中没有数据行")
    from spec_library import build_library_from_entries
    lib, lib_warns = build_library_from_entries(data.get("spec_library") or [])
    return rows, warns, lib, lib_warns, cfg


def write_excel(results: List[GroupResult], cfg: SolveConfig, path: str) -> None:
    """按 VBA「优化方案」的块状版式写出 xlsx。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "优化方案"
    bold = Font(bold=True)
    r = 1
    ws.cell(row=r, column=1, value="优化下料表").font = Font(bold=True, size=16)
    r += 2
    for gres in results:
        g = gres.group
        if gres.error is not None:
            ws.cell(row=r, column=1, value="型材名称:").font = bold
            ws.cell(row=r, column=2, value=g.name)
            ws.cell(row=r, column=4, value="求解失败: %s" % gres.error)
            r += 3
            continue
        ws.cell(row=r, column=1, value="型材名称:").font = bold
        ws.cell(row=r, column=2, value=g.name)
        ws.cell(row=r, column=3, value="型材编号:").font = bold
        ws.cell(row=r, column=4, value=g.number)
        ws.cell(row=r, column=5, value="型材颜色:").font = bold
        ws.cell(row=r, column=6, value=g.color)
        ws.cell(row=r, column=7, value="锯缝:").font = bold
        ws.cell(row=r, column=8, value=cfg.kerf)
        r += 1
        ws.cell(row=r, column=1, value="需求明细:").font = bold
        ws.cell(row=r, column=2,
                value=" ".join("[%dX%d]" % (L, g.demand[L])
                               for L in sorted(g.demand, reverse=True)))
        r += 1
        for h, c in zip(("序号", "下料方案", "长度", "数量", "余料", "利用率"),
                        range(1, 7), strict=False):
            ws.cell(row=r, column=c, value=h).font = bold
        r += 1
        for j, b in enumerate(gres.bars, 1):
            ws.cell(row=r, column=1, value="%d#" % j)
            ws.cell(row=r, column=2, value=b.text)
            ws.cell(row=r, column=3, value=b.bar_len)
            ws.cell(row=r, column=4, value=b.times)
            ws.cell(row=r, column=5,
                    value="%d%s" % (b.waste, _waste_tag(b.waste, cfg)))
            ws.cell(row=r, column=6,
                    value="%.1f%%" % (100.0 * (b.bar_len - b.waste) / b.bar_len))
            r += 1
        util = gres.utilization
        ws.cell(row=r, column=1, value="支数合计:").font = bold
        ws.cell(row=r, column=2, value=gres.total_bars)
        ws.cell(row=r, column=3, value="总原料:").font = bold
        ws.cell(row=r, column=4, value=gres.material_total)
        ws.cell(row=r, column=5, value="组利用率:").font = bold
        ws.cell(row=r, column=6,
                value="%.1f%%" % (100.0 * util) if util is not None else "-")
        r += 3
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 46
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 12
    wb.save(path)


# ---------------------------------------------------------------------------
# A 通道收口：协议模式 + JSON 契约（架构设计 §3.2/§3.3 冻结稿）
# ---------------------------------------------------------------------------

JSON_VERSION = "1.1"

PROTOCOL_TOKENS = ("@META", "@WARN", "@PROGRESS", "@GROUP",
                   "@EARLY_STOP", "@RESULT", "@DONE")

# 模块级协议模式标记：供 entry_exe 兜底异常时判断是否补发 @DONE（§3.5）
PROTOCOL_ACTIVE = False


class PipelineStopped(Exception):
    """停止标志置位后的收敛退出（对应原程序"整棵枚举树收缩退出、
    当次结果不完整即弃"，见《二创任务规划与交接.md》§5.1）。"""


def _is_json_out(out_path: Optional[str]) -> bool:
    """--out 为 .json → 协议模式（文件进/协议行 stdout/JSON 契约出）。"""
    return bool(out_path) and os.path.splitext(out_path)[1].lower() == ".json"


def _sanitize_warning(text: str) -> str:
    """JSON/协议输出全文不得出现「新增」二字（§3.3 冻结约束）。

    「新增」标记只允许存在于输入规格库（spec_library 写回列）。C5 整改
    （2026-12-06）后告警源头已不再生成该词，此处保留为冻结契约的兜底守卫。
    """
    return str(text).replace("新增", "登记")


def _json_waste_tag(waste: int, threshold: int) -> str:
    """JSON 版余料标注：余料|废料|""（≥阈值为余料，仅显示不影响计算）。"""
    if waste <= 0:
        return ""
    return "余料" if waste >= threshold else "废料"


class ProtocolEmitter:
    """协议行发射器：stdout（行缓冲）+ 可选 --progress-file 边车文件。

    行格式 = @记号 + 空格 + JSON（@WARN 后为裸字符串）；progress-file
    UTF-8 追加写、逐行 flush，供 B 壳 200ms 轮询（ProcessMessages 等价）。
    @RESULT 只走 stdout 与 --out 文件，不写边车（A2 整改，2026-12-06）。
    """

    def __init__(self, progress_file: Optional[str] = None) -> None:
        self._progress_fh = None
        if progress_file:
            self._progress_fh = open(progress_file, "a", encoding="utf-8",
                                     buffering=1)

    def emit(self, token: str, payload: object = "") -> None:
        if token not in PROTOCOL_TOKENS:
            raise ValueError("未知协议记号: %r" % token)
        body = payload if isinstance(payload, str) else \
            json.dumps(payload, ensure_ascii=False)
        line = "%s %s" % (token, body) if body else token
        print(line, flush=True)
        # A2（2026-12-06）：@RESULT 不写边车进度文件——结果本体已落 --out 文件，
        # VBA 轮询也不消费该行；此前把它写进边车导致进度文件被完整结果撑爆
        # （实测 30 万字节、最长单行 27 万字符），200ms 全量轮询成本随结果线性上涨。
        if self._progress_fh is not None and token != "@RESULT":
            self._progress_fh.write(line + "\n")
            self._progress_fh.flush()

    def close(self) -> None:
        if self._progress_fh is not None:
            self._progress_fh.close()
            self._progress_fh = None


@dataclass
class PipelineResult:
    """run_pipeline 的完整产出。

    payload  = §3.3 JSON 契约（@RESULT / emit_protocol 写文件用）；
    results/cfg/report = 人读路径所需（legacy 报表 / xlsx / 文本）。
    """

    payload: dict
    results: List[GroupResult]
    cfg: SolveConfig
    report: str


def run_pipeline(args, emit=None) -> PipelineResult:
    """读入 → 选型 → 步进求解 → 组装 §3.3 JSON 契约（M1）。

    emit=None：传统路径——告警按既有格式即时写 stderr，行为与收口前一致；
    emit=cb ：协议模式——@META/@WARN/@PROGRESS/@GROUP/@EARLY_STOP 逐条回调。

    求解统一走 solve_progress 步进脚手架（只 import 内核公开 API，
    cutting_stock 零改动）；StopFlag 每次 run_pipeline 入口 reset
    （忠实 @0x46EF1B/@0x46F097）。spec/fixed 组走 solve_fixed_stepwise，
    variable 组走 solve_variable_stepwise（M4），零浪费早停经 M6 转发
    @EARLY_STOP。
    """
    STOP_FLAG.reset()

    # 告警双轨：传统路径逐条即时打印（含既有重复打印行为，零变化）；
    # 协议路径缓存去重后随 @META 之后统一发 @WARN。
    payload_warns: List[str] = []
    payload_seen: set = set()

    def _warn(msg: str) -> None:
        if emit is None:
            print("[告警] %s" % msg, file=sys.stderr)
            return
        s = _sanitize_warning(msg)
        if s not in payload_seen:
            payload_seen.add(s)
            payload_warns.append(s)

    injected = getattr(args, "_injected", None)   # --from-json 预加载
    if injected is not None:
        rows, warns, _lib0, _lib_warns0, cfg = injected
        for w in warns:
            _warn(w)
    else:
        rows, warns = read_input(args.input)
        for w in warns:
            _warn(w)
        max_bars = None
        if args.mode == "fixed" and args.maxbars:
            max_bars = [None if x in ("", "-", "None") else int(x)
                        for x in args.maxbars]
        cfg = SolveConfig(mode=args.mode, kerf=args.kerf,
                          stock_lengths=args.stock, max_bars=max_bars,
                          min_len=args.min_len, max_len=args.max_len,
                          step=args.step, slots=args.slots,
                          remnant_threshold=args.remnant)

    group_stock: "Optional[Dict[Tuple[str, str], List[int]]]" = None
    resolve_errors: "Dict[Tuple[str, str], str]" = {}
    group_spec: "Dict[Tuple[str, str], str]" = {}
    group_modes = _group_mode_map(rows, cfg, warns)
    # A3 残留整改（2026-12-06）：行级「来料规格」只在规格选型模式生效。
    # 非 spec 组此前会被静默忽略（甚至先打「覆盖优先，已照用」假告警再按
    # 全局棒长求解）；现对非 spec 组的非空覆盖统一给出明确提示——独立于
    # spec_needed 判断，纯固定/可变运行同样提示。
    for c, n in sorted({(r.color, r.number) for r in rows
                        if r.stock_override
                        and group_modes.get((r.color, r.number), cfg.mode) != "spec"}):
        m = group_modes.get((c, n), cfg.mode)
        _warn("组 %s/%s：行级「来料规格」仅在规格选型模式下生效，当前为%s模式，"
              "该列内容已忽略（来料由全局设置决定）"
              % (c, n, _MODE_LABELS_ZH.get(m, m)))
    # B2（2026-12-06）：内核 4 槽位是结构上限（cutting_stock.solve_fixed 会把
    # 第 5 种起静默补 0 丢弃）；固定模式来料在编排入口显式校验。spec 模式候选
    # 超限已由 resolve_group_stock 报错（MAX_STOCK_KINDS）。
    if "fixed" in set(group_modes.values()) and len(cfg.stock_lengths or []) > 4:
        raise ValueError(
            "固定模式来料规格最多 4 种（收到 %d 种：%s）；请精简来料或分批求解"
            % (len(cfg.stock_lengths or []),
               "、".join(str(x) for x in (cfg.stock_lengths or []))))
    spec_needed = cfg.mode == "spec" or any(
        m == "spec" for m in group_modes.values())
    if spec_needed:
        from spec_library import (load_spec_library, resolve_group_stock,
                                  persist_spec_library, norm_spec_key)
        lib_path = None
        if injected is not None:
            _r, _w, lib, lib_warns, _c = injected
        else:
            lib_path = args.specs or (
                args.input if args.input.lower().endswith((".xlsx", ".xlsm"))
                else None)
            lib, lib_warns = load_spec_library(lib_path)
        for w in lib_warns:
            _warn(w)
        # 组 -> 型材规格（同组必须一致，取首现值并校验；
        # 比较用归一键：x/X 大小写、空格差异不算冲突，登记原文取首现）
        for r in rows:
            key = (r.color, r.number)
            prev = group_spec.get(key)
            if prev is None:
                group_spec[key] = r.spec
            elif r.spec and norm_spec_key(r.spec) != norm_spec_key(prev):
                _warn("组 %s/%s 内出现两种规格 %r/%r，按 %r 处理"
                      % (r.color, r.number, prev, r.spec, prev))
        group_stock = {}
        for r in rows:
            key = (r.color, r.number)
            if key in group_stock:
                continue
            # A3 残留整改（2026-12-06）：只有规格选型组才解析候选来料；
            # 固定/可变组跳过——此前会解析出「覆盖优先，已照用」类假告警，
            # 求解却用全局棒长（_solve_stock_of），提示与结果自相矛盾。
            # 非 spec 组的忽略提示已在上方统一给出。
            if group_modes.get(key, cfg.mode) != "spec":
                continue
            override = next((x.stock_override for x in rows
                             if (x.color, x.number) == key and x.stock_override),
                            "")
            spec = group_spec.get(key, "")
            try:
                group_stock[key] = resolve_group_stock(spec, override, lib,
                                                       warns)
            except ValueError as exc:
                group_stock[key] = []
                resolve_errors[key] = str(exc)
        for w in warns:
            _warn(w)
        # JSON 通道无 lib_path：规格库回写在现网 VBA 流程本就被丢弃（临时文件
        # 末尾删除、VBA 不读回），故此处不持久化，行为与 xlsx 通道等价。
        # A4（2026-12-06）：xlsx 通道默认只读——未经许可改写用户输入工作簿属
        # 越权行为（且该文件可能正被 Excel 打开）；需显式 --update-spec-lib 才写回。
        if injected is None and lib_path and os.path.exists(lib_path):
            if getattr(args, "update_spec_lib", False):
                msg = persist_spec_library(lib_path, lib)
                if msg:
                    print("[提示] %s" % msg, file=sys.stderr)
                else:
                    print("[提示] 规格库已更新（新登记规格标注于「规格库」表新增列）",
                          file=sys.stderr)
            elif getattr(lib, "new_specs", None):
                print("[提示] 新登记规格 %d 项仅在本次求解内存生效；默认不改写"
                      "输入文件，如需写回规格库请加 --update-spec-lib"
                      % len(lib.new_specs), file=sys.stderr)

    groups = list(group_rows(rows).values())
    n_groups = len(groups)

    def _pieces_of(g: ProfileGroup) -> List[Piece]:
        return [Piece(L, q) for L, q in
                sorted(g.demand.items(), key=lambda kv: -kv[0])]

    def _solve_stock_of(g: ProfileGroup) -> List[int]:
        """该组实际送入内核的棒长列表（顺序与 solve_group 完全一致）。"""
        m = group_modes.get(g.key, cfg.mode)
        if m == "spec":
            return list(group_stock.get(g.key) or [])
        return list(cfg.stock_lengths or [])

    def _candidates_of(g: ProfileGroup) -> List[int]:
        """JSON stock_candidates：解析出的候选来料（降序，§3.3）。"""
        m = group_modes.get(g.key, cfg.mode)
        if m == "spec":
            return list(group_stock.get(g.key) or [])
        if m == "fixed":
            return sorted((x for x in (cfg.stock_lengths or []) if x),
                          reverse=True)
        return []

    # 每组迭代单元干跑预计算（对应 gvar_00476C28：固定/spec=通过守卫的
    # case 数，可变=通过查重的元组数），主枚举循环前一次性设表（@0x46F304）。
    unit_grand = 0
    for g in groups:
        pieces = _pieces_of(g)
        if group_modes.get(g.key, cfg.mode) == "variable":
            unit_grand += precompute_variable_total(
                pieces, cfg.min_len, cfg.max_len, cfg.step, cfg.slots)
        else:
            unit_grand += precompute_fixed_total(pieces, _solve_stock_of(g))

    if emit is not None:
        emit("@META", {"version": JSON_VERSION, "mode": cfg.mode,
                       "groups": n_groups, "total_units": unit_grand})
        for s in payload_warns:
            emit("@WARN", s)

    results: List[GroupResult] = []
    done_units = 0
    for gi, g in enumerate(groups, 1):
        if STOP_FLAG.stopped:
            raise PipelineStopped()        # 组边界检查（@0x46EF8C/0x46EFB5）
        gres = GroupResult(group=g)
        gres.mode = group_modes.get(g.key, cfg.mode)
        box = {"done": 0}
        candidates = _candidates_of(g)
        if gres.mode == "spec" and g.key in resolve_errors:
            gres.error = resolve_errors[g.key]
        elif gres.mode == "spec" and not candidates:
            gres.error = "规格选型未得到候选来料"
        else:
            pieces = _pieces_of(g)

            def _progress(info: dict, _gi: int = gi, _box: dict = box,
                          _gt: int = unit_grand,
                          _n: int = n_groups,
                          _du: int = done_units) -> None:
                # _du 默认参数绑定定义时的 done_units（B023：不捕获循环变量；
                # 调用只发生在本组求解期间，done_units 此时尚未累加，语义一致）
                _box["done"] = info["done"]
                if emit is not None:
                    d = _du + info["done"]
                    emit("@PROGRESS", {
                        "group": _gi, "group_total": _n, "done": d,
                        "total": _gt,
                        "percent": round(d * 100.0 / _gt, 1) if _gt else 100.0,
                    })

            use_stock = _solve_stock_of(g)
            try:
                if gres.mode == "variable":
                    res, used, reason = solve_variable_stepwise(
                        pieces, cfg.min_len, cfg.max_len, cfg.step,
                        cfg.kerf, cfg.slots, flag=STOP_FLAG,
                        on_progress=_progress,
                        on_unit_done=lambda: STOP_FLAG.stopped)
                    used_lengths = tuple(used)
                else:
                    res, reason = solve_fixed_stepwise(
                        pieces, use_stock, cfg.max_bars, cfg.kerf,
                        flag=STOP_FLAG, on_progress=_progress,
                        on_unit_done=lambda: STOP_FLAG.stopped)
                    used_lengths = tuple(l for l in use_stock if l)
                if reason == "user":
                    if emit is not None:
                        emit("@GROUP", {"index": gi, "name": g.name,
                                        "status": "stopped"})
                    raise PipelineStopped()
                if reason == "zero_waste" and emit is not None:
                    emit("@EARLY_STOP", {"group": gi, "reason": "zero_waste"})
                gres.res = res
                gres.used_lengths = used_lengths
            except PipelineStopped:
                raise
            except Exception as exc:                      # noqa: BLE001
                gres.error = str(exc)
        gres.bars = expand_bars(gres, cfg.kerf)
        if emit is not None:
            emit("@GROUP", {"index": gi, "name": g.name,
                            "status": "fail" if gres.error is not None
                            else "ok"})
        results.append(gres)
        done_units += box["done"]

    # ---- §3.3 JSON 契约组装（M2）----
    groups_payload: List[dict] = []
    stock_acc: "OrderedDict[Tuple[str, int], List[int]]" = OrderedDict()
    failed: List[dict] = []
    for i, gres in enumerate(results, 1):
        g = gres.group
        ok = gres.error is None
        spec_str = group_spec.get(g.key, "") if gres.mode == "spec" else ""
        entry = {
            "index": i, "name": g.name, "number": g.number, "color": g.color,
            "spec": spec_str,
            "mode": gres.mode,
            "stock_candidates": list(_candidates_of(g)),
            "demand": {str(L): n for L, n in g.demand.items()},
            "error": gres.error,
            "used_lengths": list(gres.used_lengths) if ok else [],
            "total_bars": gres.total_bars if ok else 0,
            "material_total": gres.material_total if ok else 0,
            "demand_total": g.total_demand,
            "utilization": gres.utilization if ok else None,
            "bars": [{
                "text": b.text, "bar_len": b.bar_len, "times": b.times,
                "waste": b.waste,
                "waste_tag": _json_waste_tag(b.waste, cfg.remnant_threshold),
                "keys": [[L, a, n] for (L, a), n in b.keys.items()],
            } for b in gres.bars] if ok else [],
        }
        groups_payload.append(entry)
        if ok:
            for b in gres.bars:
                acc = stock_acc.setdefault((spec_str, b.bar_len), [0, 0])
                acc[0] += b.times
                # piece_len_total = 该规格该棒长下切出件长合计（供 B 提料单交叉校验）
                acc[1] += b.times * sum(L * n for (L, _a), n in b.keys.items())
        else:
            failed.append({"index": i, "name": g.name, "reason": gres.error})

    ok_results = [r for r in results if r.error is None]
    material_ok = sum(r.material_total for r in ok_results)
    demand_ok = sum(r.group.total_demand for r in ok_results)
    payload = {
        "version": JSON_VERSION,
        "config": dict(vars(cfg)),
        "warnings": list(payload_warns),
        "groups": groups_payload,
        "summary": {
            "groups": len(results),
            "ok": len(ok_results),
            "failed": len(results) - len(ok_results),
            "material_total": material_ok,
            "demand_total_ok": demand_ok,
            "utilization": (demand_ok / material_ok) if material_ok else None,
            "stock_summary": [{"spec": k[0], "bar_len": k[1],
                               "bars": v[0], "piece_len_total": v[1]}
                              for k, v in stock_acc.items()],
            "failed_groups": failed,
        },
    }
    # ---- T26（2026-12-04）：版式补丁随 payload 下发。cutter_layout._plan 是
    #      版式唯一真相源；VBA modApply.ApplySheetPatch 消费该补丁一次落笔，
    #      不再二次调 exe --layout。生成失败不阻断优化：payload 不带 layout
    #      键，VBA 按缺补丁回退旧版式路径，原因写进 warnings 提示用户。
    try:
        import cutter_layout
        payload["layout"] = cutter_layout.layout_patch(
            cutter_layout.build_model(payload, kerf=cfg.kerf))
    except Exception as exc:  # noqa: BLE001 —— 版式补丁失败不阻断优化
        payload["warnings"].append("版式补丁生成失败，将使用内置版式：%s" % exc)
    return PipelineResult(payload=payload, results=results, cfg=cfg,
                          report=format_multi_report(results, cfg))


def _exit_code_of(pr: "PipelineResult") -> int:
    """B1（2026-12-06）：部分失败 → 退出码 4，全部成功 → 0。

    @DONE 状态不变（ok/stopped/error），VBA 壳只看协议不受影响；
    CLI/脚本现在可以用退出码区分「全部成功」与「部分组失败」。"""
    try:
        failed = int(pr.payload["summary"]["failed"])
    except (KeyError, TypeError, ValueError):
        failed = 0
    return 4 if failed else 0


def emit_protocol(payload: dict, out_path: str) -> None:
    """把 §3.3 JSON 契约写到 --out 指定的 .json 文件（B 壳读取入口）。"""
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=1)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def _build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        description="多型材一次运行优化（分组语义对齐 VBA 插件，内核为逆向算法）")
    ap.add_argument("input", nargs="?",
                    help="输入表 .xlsx / .csv（列: 型材编号 名称 [型材规格] 切割长度 数量 角度 颜色 [来料规格]）；与 --from-json 二选一")
    ap.add_argument("--from-json", dest="from_json",
                    help="输入契约 .json（input v1.0，自包含 config+rows+spec_library，替代 xlsx 契约簿）")
    ap.add_argument("--mode", choices=("fixed", "variable", "spec"),
                    default="spec",
                    help="spec=按型材规格库选料（断货剔除，新型材默认 6000；默认）")
    ap.add_argument("--kerf", type=int, default=5,
                    help="锯缝 mm（件间 n−1 刀；45°/90° 统一参数，默认 5）")
    ap.add_argument("--specs", help="独立规格库文件 .xlsx/.csv（缺省读输入 xlsx 的「规格库」sheet）")
    ap.add_argument("--update-spec-lib", dest="update_spec_lib",
                    action="store_true",
                    help="把新登记的规格写回规格库文件（xlsx/xlsm；默认只读不改写输入文件，A4 整改）")
    ap.add_argument("--remnant", type=int, default=500,
                    help="余料/废料显示分界 mm（默认 500，仅标注）")
    ap.add_argument("--stock", nargs="*", type=int, help="固定模式: 原料规格（≤4 种）")
    ap.add_argument("--maxbars", nargs="*", help="固定模式: 各规格根数上限（空=不限）")
    ap.add_argument("--min", dest="min_len", type=int, default=4000)
    ap.add_argument("--max", dest="max_len", type=int, default=7000)
    ap.add_argument("--step", type=int, default=500)
    ap.add_argument("--slots", type=int, default=4)
    ap.add_argument("--out", help="输出文件 .txt / .xlsx / .json（.json 切协议模式）")
    ap.add_argument("--progress-file", dest="progress_file",
                    help="协议模式边车进度文件（与 stdout 同一协议行、@RESULT 除外，追加写）")
    return ap


def main(argv: Optional[List[str]] = None) -> int:
    global PROTOCOL_ACTIVE
    ap = _build_parser()
    args = ap.parse_args(argv)
    if not args.input and not args.from_json:
        ap.error("需要输入：位置参数 input 或 --from-json")
    if args.input and args.from_json:
        ap.error("input 与 --from-json 不能同时指定")
    if args.from_json:
        # 预加载输入契约，注入 run_pipeline（只替换「输入获取」，求解循环共享）
        rows, warns, lib, lib_warns, cfg = load_input_json(args.from_json)
        args._injected = (rows, warns, lib, lib_warns, cfg)
        args.input = None
    protocol = _is_json_out(args.out)
    PROTOCOL_ACTIVE = protocol

    if not protocol:
        # ---------- 传统路径（M1：默认行为零变化，报表走 stdout） ----------
        try:
            pr = run_pipeline(args)
        except PipelineStopped:
            print("[停止] 收到停止标志，本次结果不完整即弃", file=sys.stderr)
            return 3
        except ValueError as exc:                    # B2 等入口校验错误
            print("[错误] %s" % exc, file=sys.stderr)
            return 2
        print(pr.report)
        if args.out:
            ext = os.path.splitext(args.out)[1].lower()
            if ext == ".xlsx":
                write_excel(pr.results, pr.cfg, args.out)
            elif ext == ".json":
                # 经 CLI 此分支不可达（.json 已切协议模式）；保守保留旧
                # schema 以兼容绕过 _is_json_out 的直接调用。
                data = {
                    "config": {k: v for k, v in vars(pr.cfg).items()},
                    "groups": [
                        {
                            "name": r.group.name, "number": r.group.number,
                            "color": r.group.color,
                            "demand": {str(L): n for L, n in r.group.demand.items()},
                            "error": r.error,
                            "used_lengths": list(r.used_lengths),
                            "total_bars": r.total_bars,
                            "material_total": r.material_total,
                            "utilization": r.utilization,
                            "bars": [{"text": b.text, "bar_len": b.bar_len,
                                      "times": b.times, "waste": b.waste,
                                      "keys": [[L, a, n] for (L, a), n in
                                               b.keys.items()]}
                                     for b in r.bars],
                        } for r in pr.results],
                }
                with open(args.out, "w", encoding="utf-8") as fh:
                    json.dump(data, fh, ensure_ascii=False, indent=1)
            else:
                with open(args.out, "w", encoding="utf-8") as fh:
                    fh.write(pr.report + "\n")
            print("\n已写出: %s" % args.out, file=sys.stderr)
        return _exit_code_of(pr)                     # B1：部分失败 → 4

    # ---------- 协议路径（M3）：stdout 只出协议行，人读报表转 stderr ----------
    try:
        sys.stdout.reconfigure(line_buffering=True, encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    emitter = ProtocolEmitter(args.progress_file)
    try:
        pr = run_pipeline(args, emitter.emit)
    except PipelineStopped:
        emitter.emit("@DONE", {"status": "stopped"})
        emitter.close()
        return 3
    except Exception as exc:                          # noqa: BLE001
        print("[错误] %s" % exc, file=sys.stderr)
        emitter.emit("@DONE", {"status": "error", "message": str(exc)})
        emitter.close()
        return 2
    print(pr.report, file=sys.stderr)
    emitter.emit("@RESULT", pr.payload)
    emit_protocol(pr.payload, args.out)
    emitter.emit("@DONE", {"status": "ok"})
    emitter.close()
    print("\n已写出: %s" % args.out, file=sys.stderr)
    return _exit_code_of(pr)                         # B1：部分失败 → 4（@DONE 仍 ok）


if __name__ == "__main__":
    raise SystemExit(main())
