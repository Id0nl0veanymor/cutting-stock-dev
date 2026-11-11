# -*- coding: utf-8 -*-
"""
基准测试数据的读取与解析
========================

支持两种等价的数据载体，优先用 xlsx（用户友好），也支持纯 CSV（便于入库）：

1. ``bench/测试数据.xlsx``
   - 工作表「用例清单」：一行一个测试用例，描述原料/锯缝/模式等参数
   - 工作表「需求明细」：长表，``case_id, length, demand``，一行一种零件

2. ``bench/cases.csv`` + ``bench/demands.csv``
   - 与上面两张表列名完全一致

读取优先级：xlsx 存在则用 xlsx，否则读 CSV。两个都存在时以 xlsx 为准。

所有列名统一用 ASCII snake_case，避免中文列名在不同编辑器里的编码坑；
每个字段的中文含义见「说明」工作表。
"""

from __future__ import annotations

import csv
import io
import os
import re
import sys
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from cutting_stock import Piece  # noqa: E402


# ---------------------------------------------------------------------------
# 列定义
# ---------------------------------------------------------------------------

CASE_COLUMNS = [
    "case_id",        # 用例唯一标识（字母数字/下划线/短横线）
    "mode",           # fixed=固定原料规格 | variable=可变原料长度
    "kerf",           # 切割宽度（锯缝，mm），原程序界面叫「切割宽度」
    "stock_lengths",  # 原料长度，逗号分隔，最多 4 种（fixed 模式用）
    "max_bars",       # 每种原料的「需要根数」上限，逗号分隔，留空=不限
    "var_min",        # 可变模式：最小原料长
    "var_max",        # 可变模式：最大原料长
    "var_step",       # 可变模式：步长（单位长）
    "var_slots",      # 可变模式：原料长度种类数 1..4
    "expected_total", # 可选：已知的总原料长度（用于自动校验；留空则由本实现生成基线）
    "notes",          # 备注，随意填
]

DEMAND_COLUMNS = ["case_id", "length", "demand"]


# ---------------------------------------------------------------------------
# 数值解析（容错：单位后缀、千分位、空白）
# ---------------------------------------------------------------------------

_NUM_CLEAN_RE = re.compile(r"[,\s_' ]")


def parse_int(value, field_name: str = "", case_id: str = "") -> Optional[int]:
    """
    把单元格值解析为整数。

    支持：``1200`` / ``"1200"`` / ``"1200mm"`` / ``"1,200"`` / ``"1200 "``。
    空值返回 None（调用方按「未填」处理）。
    小数（``1200.5``）直接报错，不静默取整 —— 与路线图 F2 的要求一致。
    """
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValueError("字段 %r 不应是布尔值" % field_name)
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if abs(value - round(value)) > 1e-9:
            raise ValueError(
                "字段 %s%s 取值 %r 含小数，无法作为整数使用"
                % (field_name, ("（用例 %s）" % case_id) if case_id else "", value))
        return int(round(value))

    text = str(value).strip()
    if not text:
        return None

    # 去掉单位后缀（大小写不敏感）
    text = re.sub(r"(mm|cm|m)$", "", text, flags=re.IGNORECASE).strip()
    if not text:
        return None

    # 千分位 / 空格分隔
    text = _NUM_CLEAN_RE.sub("", text)

    try:
        return int(text)
    except ValueError:
        pass
    try:
        f = float(text)
    except ValueError:
        raise ValueError(
            "字段 %s%s 的取值 %r 无法解析为整数"
            % (field_name, ("（用例 %s）" % case_id) if case_id else "", value))
    if abs(f - round(f)) > 1e-9:
        raise ValueError(
            "字段 %s%s 的取值 %r 含小数，无法作为整数使用"
            % (field_name, ("（用例 %s）" % case_id) if case_id else "", value))
    return int(round(f))


def parse_int_list(value, field_name: str = "", case_id: str = "") -> List[int]:
    """解析逗号/空格分隔的整数列表。整格为空 → 空列表。"""
    if value is None:
        return []
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return [parse_int(value, field_name, case_id)]
    text = str(value).strip()
    if not text:
        return []
    parts = [p for p in re.split(r"[,;\s]+", text) if p]
    return [parse_int(p, field_name, case_id) for p in parts]


def parse_optional_int_list(value, field_name: str = "",
                            case_id: str = "") -> List[Optional[int]]:
    """
    解析「需要根数」上限列表。

    语义与原程序一致：**留空 = 不限**（原程序把空白读作 9999）。
    允许中间留空（``8,,36``），空位同样表示不限。
    """
    if value is None:
        return []
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return [parse_int(value, field_name, case_id)]
    text = str(value).strip()
    if not text:
        return []
    parts = re.split(r"[,;\s]+", text)
    out: List[Optional[int]] = []
    for p in parts:
        if p == "":
            out.append(None)
        else:
            out.append(parse_int(p, field_name, case_id))
    return out


# ---------------------------------------------------------------------------
# 用例数据结构
# ---------------------------------------------------------------------------

@dataclass
class Case:
    """一个测试用例。"""
    case_id: str
    mode: str = "fixed"
    kerf: int = 0
    stock_lengths: List[int] = field(default_factory=list)
    max_bars: List[Optional[int]] = field(default_factory=list)
    var_min: int = 0
    var_max: int = 0
    var_step: int = 500
    var_slots: int = 4
    expected_total: Optional[int] = None
    notes: str = ""
    pieces: List[Piece] = field(default_factory=list)

    def validate(self) -> List[str]:
        """返回问题列表（空列表 = 通过）。"""
        problems: List[str] = []
        if self.mode not in ("fixed", "variable"):
            problems.append("mode 必须是 fixed 或 variable，当前是 %r" % self.mode)
        if self.kerf < 0:
            problems.append("kerf 不能为负")
        if self.mode == "fixed":
            if not self.stock_lengths:
                problems.append("fixed 模式必须填写 stock_lengths")
            elif len(self.stock_lengths) > 4:
                problems.append("stock_lengths 最多 4 种，当前 %d 种" % len(self.stock_lengths))
            if any(L <= 0 for L in self.stock_lengths):
                problems.append("stock_lengths 必须为正整数")
        else:
            if self.var_slots not in (1, 2, 3, 4):
                problems.append("var_slots 必须是 1..4，当前 %r" % self.var_slots)
            if self.var_step <= 0:
                problems.append("var_step 必须为正整数")
        if not self.pieces:
            problems.append("需求明细为空")
        for p in self.pieces:
            if p.length <= 0:
                problems.append("零件长度必须为正整数：%d" % p.length)
            if p.demand < 0:
                problems.append("零件根数不能为负：长度 %d 根数 %d" % (p.length, p.demand))
        if self.mode == "fixed" and self.stock_lengths and self.pieces:
            max_piece = max(p.length for p in self.pieces)
            if max_piece > max(self.stock_lengths):
                problems.append("最长零件 %d 超过最长原料 %d，必然无解"
                                % (max_piece, max(self.stock_lengths)))
        return problems


# ---------------------------------------------------------------------------
# 读取：CSV
# ---------------------------------------------------------------------------

def _is_placeholder_row(header: Sequence[str], row: Sequence[object]) -> bool:
    """
    判断是否是模板自带的占位说明行。

    模板第 2 行的每个单元格形如 ``(case_id)``，用来提示列含义。
    只要所有非空单元格都符合"(...)"形态就判为占位行并跳过。
    """
    cells = [str(c).strip() for c in row if c is not None and str(c).strip() != ""]
    if not cells:
        return True
    return all(c.startswith("(") and c.endswith(")") for c in cells)


def _read_csv_rows(path: str) -> List[Dict[str, str]]:
    """读 CSV，自动识别 utf-8-sig / utf-8 / gbk（Excel 另存为 CSV 常见 GBK）。"""
    with open(path, "rb") as fh:
        raw = fh.read()
    text = None
    for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("无法解码文件 %s" % path)
    # 去掉 Excel 可能留下的空行
    reader = csv.DictReader(io.StringIO(text))
    rows = []
    header = list(reader.fieldnames or [])
    for row in reader:
        clean = {}
        for k, v in row.items():
            if k is None:
                continue
            clean[k.strip()] = (v or "").strip() if isinstance(v, str) else v
        if not any(str(x).strip() for x in clean.values() if x is not None):
            continue
        # 跳过模板占位行（形如 "(case_id)"）
        cells = [str(x).strip() for x in clean.values() if x is not None and str(x).strip() != ""]
        if cells and all(c.startswith("(") and c.endswith(")") for c in cells):
            continue
        rows.append(clean)
    return rows


# ---------------------------------------------------------------------------
# 读取：XLSX
# ---------------------------------------------------------------------------

def _read_xlsx(path: str) -> Tuple[List[Dict[str, object]], List[Dict[str, object]]]:
    """
    读 xlsx 的「用例清单」「需求明细」两张表。

    表头在第一行；缺列按空处理。
    """
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise RuntimeError(
            "读取 xlsx 需要 openpyxl，请先安装：pip install openpyxl\n"
            "（或改用 CSV：bench/cases.csv + bench/demands.csv）")

    wb = load_workbook(path, data_only=True, read_only=True)

    def sheet_rows(name: str) -> List[Dict[str, object]]:
        if name not in wb.sheetnames:
            return []
        ws = wb[name]
        rows_iter = ws.iter_rows(values_only=True)
        try:
            header = next(rows_iter)
        except StopIteration:
            return []
        header = [str(h).strip() if h is not None else "" for h in header]
        # 第 2 行若是"(列名)"形式的占位说明，整行跳过（模板自带）
        out: List[Dict[str, object]] = []
        for idx, r in enumerate(rows_iter):
            if r is None:
                continue
            if all(c is None or str(c).strip() == "" for c in r):
                continue
            if idx == 0 and _is_placeholder_row(header, r):
                continue
            rec = {}
            for i, h in enumerate(header):
                if not h:
                    continue
                rec[h] = r[i] if i < len(r) else None
            out.append(rec)
        return out

    cases = sheet_rows("用例清单")
    demands = sheet_rows("需求明细")
    wb.close()
    return cases, demands


# ---------------------------------------------------------------------------
# 组装
# ---------------------------------------------------------------------------

def _row_to_case(row: Dict[str, object]) -> Optional[Case]:
    cid = str(row.get("case_id", "") or "").strip()
    if not cid:
        return None
    mode = (str(row.get("mode", "") or "fixed").strip().lower() or "fixed")
    kerf = parse_int(row.get("kerf"), "kerf", cid)
    stock = parse_int_list(row.get("stock_lengths"), "stock_lengths", cid)
    maxbars = parse_optional_int_list(row.get("max_bars"), "max_bars", cid)
    return Case(
        case_id=cid,
        mode=mode,
        kerf=kerf if kerf is not None else 0,
        stock_lengths=stock,
        max_bars=maxbars,
        var_min=parse_int(row.get("var_min"), "var_min", cid) or 0,
        var_max=parse_int(row.get("var_max"), "var_max", cid) or 0,
        var_step=parse_int(row.get("var_step"), "var_step", cid) or 500,
        var_slots=parse_int(row.get("var_slots"), "var_slots", cid) or 4,
        expected_total=parse_int(row.get("expected_total"), "expected_total", cid),
        notes=str(row.get("notes", "") or "").strip(),
    )


def load_cases(bench_dir: str) -> Tuple[List[Case], List[str]]:
    """
    载入全部用例。

    返回 ``(cases, errors)``；errors 是数据层面的问题（解析失败 / 用例非法），
    与求解过程中的业务错误分开，便于用户区分「填错了」和「算不出来」。
    """
    bench_dir = os.path.abspath(bench_dir)
    errors: List[str] = []
    case_rows: List[Dict[str, object]] = []
    demand_rows: List[Dict[str, object]] = []

    xlsx_path = os.path.join(bench_dir, "测试数据.xlsx")
    csv_cases = os.path.join(bench_dir, "cases.csv")
    csv_demands = os.path.join(bench_dir, "demands.csv")

    if os.path.exists(xlsx_path):
        try:
            case_rows, demand_rows = _read_xlsx(xlsx_path)
        except Exception as exc:                       # noqa: BLE001
            errors.append("读取 %s 失败：%s" % (xlsx_path, exc))
            case_rows, demand_rows = [], []
    else:
        if os.path.exists(csv_cases):
            case_rows = list(_read_csv_rows(csv_cases))
        if os.path.exists(csv_demands):
            demand_rows = list(_read_csv_rows(csv_demands))
        if not case_rows and not demand_rows:
            errors.append(
                "未找到测试数据。请在 %s 下放置「测试数据.xlsx」，"
                "或 cases.csv + demands.csv" % bench_dir)
            return [], errors

    cases: List[Case] = []
    by_id: Dict[str, Case] = {}
    for row in case_rows:
        try:
            c = _row_to_case(row)
        except ValueError as exc:
            errors.append(str(exc))
            continue
        if c is None:
            continue
        if c.case_id in by_id:
            errors.append("用例 %s 重复定义，后一条被忽略" % c.case_id)
            continue
        by_id[c.case_id] = c
        cases.append(c)

    for row in demand_rows:
        cid = str(row.get("case_id", "") or "").strip()
        if not cid:
            continue
        c = by_id.get(cid)
        if c is None:
            errors.append("需求明细引用了未定义的用例 %s，已忽略该行" % cid)
            continue
        try:
            length = parse_int(row.get("length"), "length", cid)
            demand = parse_int(row.get("demand"), "demand", cid)
        except ValueError as exc:
            errors.append(str(exc))
            continue
        if length is None or demand is None:
            continue
        c.pieces.append(Piece(length, demand))

    # 长度降序，与求解器内部顺序一致（报表口径也对得上）
    for c in cases:
        c.pieces.sort(key=lambda p: p.length, reverse=True)
        problems = c.validate()
        for p in problems:
            errors.append("用例 %s：%s" % (c.case_id, p))

    # 合法用例在前，便于先跑通的先出结果
    good = [c for c in cases if not c.validate()]
    bad = [c for c in cases if c.validate()]
    return good + bad, errors


if __name__ == "__main__":
    bench = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "bench")
    cs, errs = load_cases(bench)
    print("读到 %d 个用例" % len(cs))
    for e in errs:
        print("  [数据问题] %s" % e)
    for c in cs:
        print("  %-20s mode=%-8s kerf=%-3d 零件%2d种 原料=%s"
              % (c.case_id, c.mode, c.kerf, len(c.pieces), c.stock_lengths))
