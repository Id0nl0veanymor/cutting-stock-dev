# -*- coding: utf-8 -*-
"""
规格库与型材选料（R-S1）。

契约要点（见《二创任务规划与交接.md》§1/§3/§4，2026-11-12 定稿）：

- 规格库是**业务数据表**，不写死在代码里。列：型材规格 | 来料长度 | 状态 | 备注。
  状态 ∈ {在售, 断货}（空视为在售）——断货即选型开关，断货规格不参与自动选型。
- 解析优先级：需求行级「来料规格」覆盖 > 规格库（仅取在售）> 默认 6000。
- 库中未登记的新型材：默认登记 6000 并在规格库中标注「新增」；
  **输出报表不携带该标记**（标记只存在于规格库本身）。
- 固定模式内核上限 4 种棒长；候选超限时报错并提示行级覆盖，不静默截断。
- 不做端头损耗（VBA 的 +50 属缺陷，不复刻）；余料/废料仅显示标注，不建余料库。
"""

import os
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

DEFAULT_STOCK = 6000          # 新型材默认登记规格
MAX_STOCK_KINDS = 4           # 内核固定模式棒长上限（Delphi 5 槽结构）
STATUS_OK = "在售"
STATUS_OUT = "断货"

SHEET_NAME = "规格库"
HDR_SPEC = "型材规格"
HDR_LEN = "来料长度"
HDR_STATUS = "状态"
HDR_REMARK = "备注"
HDR_NEW = "新增"


def norm_spec_key(spec: object) -> str:
    """
    规格键归一（T19，2026-11-29 用户确认）：匹配时大小写不敏感（120x120 = 120X120），
    全角空格转半角、压缩连续空格。仅用于查找比较；用户库中登记的原文不改动。
    """
    s = str(spec or "").strip().replace("\u3000", " ").lower()
    return " ".join(s.split())


@dataclass
class SpecLibrary:
    """规格库：型材规格 -> (来料长度 -> 状态)。保持登记顺序。

    查找经 norm_spec_key 归一（大小写/空格不敏感），entries 保留用户原文。
    """

    entries: "Dict[str, Dict[int, str]]" = field(default_factory=dict)
    new_specs: "List[str]" = field(default_factory=list)   # 本次运行新登记的规格

    def _resolve(self, spec: object) -> Optional[str]:
        """按归一键找原文键；未登记返回 None。"""
        k = norm_spec_key(spec)
        if not k:
            return None
        for orig in self.entries:
            if norm_spec_key(orig) == k:
                return orig
        return None

    def known(self, spec: str) -> bool:
        return self._resolve(spec) is not None

    def available(self, spec: str) -> List[int]:
        """该型材当前可选的在售来料长度，降序。"""
        d = self.entries.get(self._resolve(spec) or "", {})
        if not d:
            return []
        return sorted((L for L, s in d.items()
                       if s != STATUS_OUT), reverse=True)

    def out_of_stock(self, spec: str) -> List[int]:
        d = self.entries.get(self._resolve(spec) or "", {})
        return sorted((L for L, s in d.items() if s == STATUS_OUT), reverse=True)

    def register_new(self, spec: str, default: int = DEFAULT_STOCK) -> None:
        """新型材默认登记（幂等；归一后已登记的规格不重复登记）。"""
        s = str(spec or "").strip()
        if not s:
            return
        if self._resolve(s) is not None:
            return
        self.entries[s] = {default: STATUS_OK}
        self.new_specs.append(s)


def _norm_status(v: object) -> str:
    s = str(v or "").strip()
    if s in ("断货", "缺货", "停用"):
        return STATUS_OUT
    return STATUS_OK                      # 空 / 在售 / 未知值一律视为在售


def _iter_lib_rows(path: str):
    """从 xlsx（规格库 sheet）或 csv 读出 (规格, 长度, 状态, 备注) 四元组。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        if SHEET_NAME not in wb.sheetnames:
            return
        ws = wb[SHEET_NAME]
        rows = ws.iter_rows(values_only=True)
        header: List[str] = []
        for r in rows:
            if r is None or all(c is None or str(c).strip() == "" for c in r):
                continue
            if not header:
                header = [str(c).strip() if c is not None else "" for c in r]
                if HDR_SPEC not in header or HDR_LEN not in header:
                    raise ValueError(
                        "规格库表头缺少「%s/%s」列" % (HDR_SPEC, HDR_LEN))
                continue
            get = lambda name, _r=r, _h=header: _r[_h.index(name)] if name in _h else None  # noqa: E731
            yield (str(get(HDR_SPEC) or "").strip(),
                   get(HDR_LEN), get(HDR_STATUS), get(HDR_REMARK))
    else:
        import csv
        import io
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
            raise ValueError("无法识别规格库文件编码: %s" % path)
        for r in csv.reader(io.StringIO(text)):
            if not r or all(not str(c).strip() for c in r):
                continue
            if r[0].strip() in ("", HDR_SPEC):
                continue
            get = lambda i, _r=r: _r[i] if i < len(_r) else None  # noqa: E731
            yield (str(get(0) or "").strip(), get(1), get(2), get(3))


def load_spec_library(path: Optional[str]) -> Tuple[SpecLibrary, List[str]]:
    """读规格库。path 为 None 或文件无该表时返回空库。"""
    lib = SpecLibrary()
    warns: List[str] = []
    if not path or not os.path.exists(path):
        return lib, warns
    for spec, length, status, _remark in _iter_lib_rows(path):
        if not spec:
            continue
        try:
            L = int(round(float(length)))     # type: ignore[arg-type]
        except (TypeError, ValueError):
            warns.append("规格库：规格 %s 的来料长度 %r 无法解析，该行跳过"
                         % (spec, length))
            continue
        if L <= 0:
            warns.append("规格库：规格 %s 的来料长度 %d 无效，该行跳过"
                         % (spec, L))
            continue
        st = _norm_status(status)
        lib.entries.setdefault(spec, {})[L] = st
    return lib, warns


def build_library_from_entries(entries):
    """从内存条目构造 SpecLibrary（镜像 load_spec_library 的行处理，含告警）。

    entries：可迭代的 ``{spec, length, status, remark}`` 字典或四元组。
    返回 ``(SpecLibrary, warns)``，与 load_spec_library 同构，供 --from-json
    输入契约在内存中拼装规格库（无需落盘 xlsx）。
    """
    lib = SpecLibrary()
    warns: List[str] = []
    for entry in entries:
        if isinstance(entry, dict):
            spec = entry.get("spec")
            length = entry.get("length")
            status = entry.get("status")
        else:
            spec = entry[0]
            length = entry[1] if len(entry) > 1 else None
            status = entry[2] if len(entry) > 2 else None
        spec = str(spec or "").strip()
        if not spec:
            continue
        # 空长度归一为 None：与 xlsx 通道 openpyxl 空单元格 → None 一致，
        # 使「无法解析」告警文案逐字相同。
        if length == "":
            length = None
        try:
            L = int(round(float(length)))     # type: ignore[arg-type]
        except (TypeError, ValueError):
            warns.append("规格库：规格 %s 的来料长度 %r 无法解析，该行跳过"
                         % (spec, length))
            continue
        if L <= 0:
            warns.append("规格库：规格 %s 的来料长度 %d 无效，该行跳过"
                         % (spec, L))
            continue
        st = _norm_status(status)
        lib.entries.setdefault(spec, {})[L] = st
    return lib, warns


def resolve_group_stock(spec: str, override: str, lib: SpecLibrary,
                        warns: List[str]) -> List[int]:
    """
    解析一组的候选来料长度（选型主逻辑）。

    优先级：行级覆盖 > 规格库在售 > 默认 6000（并登记为新增）。
    返回降序列表；超过内核上限时抛 ValueError。
    """
    ov = str(override or "").strip()
    if not ov and not str(spec or "").strip():
        # A5（2026-12-06）：空规格此前会先打「已默认登记 6000」告警
        # （register_new("") 直接 return，实际什么都没登记），随后组以
        # 「规格选型未得到候选来料」失败——提示与结果自相矛盾。
        # 现直接给出唯一准确报错；行级覆盖非空时仍走覆盖救急路径。
        raise ValueError("未填写型材规格，无法进行规格选型（请填写「型材规格」列）")
    if ov:
        try:
            lens = sorted({int(round(float(x))) for x in
                           ov.replace("，", ",").split(",") if x.strip()},
                          reverse=True)
        except ValueError:
            raise ValueError("行级来料覆盖 %r 无法解析（应为逗号分隔整数）" % ov) from None
        bad = [L for L in lens if L in lib.out_of_stock(spec)]
        if bad:
            warns.append("规格 %s：行级覆盖包含断货规格 %s（覆盖优先，已照用）"
                         % (spec or "-", bad))
        if not lens:
            raise ValueError("行级来料覆盖为空")
    elif lib.known(spec):
        lens = lib.available(spec)
        if not lens:
            raise ValueError("规格 %s 在规格库中全部断货，无可用来料"
                             "（可临时用行级「来料规格」覆盖救急）" % spec)
        oos = lib.out_of_stock(spec)
        if oos:
            warns.append("规格 %s：断货规格 %s 已从选型剔除"
                         % (spec, oos))
    else:
        lib.register_new(spec)
        lens = lib.available(spec)
        # C5（2026-12-06）：告警源头不再生成「新增」措辞（JSON/协议输出全文
        # 禁用该词，§3.3 冻结约束）；是否写回规格库由 --update-spec-lib 决定，
        # 写回提示走 stderr，不在此断言。
        warns.append("规格 %s 不在规格库中，已默认登记 %d"
                     % (spec or "-", DEFAULT_STOCK))

    if len(lens) > MAX_STOCK_KINDS:
        raise ValueError(
            "规格 %s 候选来料 %d 种超过内核上限 %d（%s）；"
            "请精简规格库或用行级「来料规格」覆盖指定"
            % (spec or "-", len(lens), MAX_STOCK_KINDS, lens))
    return lens


def persist_spec_library(path: str, lib: SpecLibrary) -> Optional[str]:
    """
    把新登记的规格写回规格库（xlsx 输入文件或独立规格库 xlsx）。

    只追加缺失行，不动已有行；新行「新增」列标「是」。
    csv 目标不支持写回，返回提示串；成功返回 None。
    """
    if not lib.new_specs:
        return None
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".xlsx", ".xlsm"):
        return "输入为 %s 文件，新登记规格未持久化（%s）；请改用 xlsx 输入" \
               % (ext, ",".join(lib.new_specs))
    from openpyxl import load_workbook
    wb = load_workbook(path)                      # 保留公式，不用 data_only
    if SHEET_NAME in wb.sheetnames:
        ws = wb[SHEET_NAME]
        header = [str(ws.cell(row=1, column=c).value or "").strip()
                  for c in range(1, ws.max_column + 1)]
        if HDR_NEW not in header:                 # 旧表补「新增」列表头
            ws.cell(row=1, column=len(header) + 1, value=HDR_NEW)
        existing = set()
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r and str(r[0] or "").strip():
                existing.add((str(r[0]).strip(),))
    else:
        ws = wb.create_sheet(SHEET_NAME)
        for c, h in enumerate((HDR_SPEC, HDR_LEN, HDR_STATUS, HDR_REMARK,
                               HDR_NEW), 1):
            ws.cell(row=1, column=c, value=h)
        existing = set()
    from openpyxl.styles import Font
    r = ws.max_row + 1
    for spec in lib.new_specs:
        if (spec,) in existing:
            continue
        for L in sorted(lib.entries[spec], reverse=True):
            ws.cell(row=r, column=1, value=spec)
            ws.cell(row=r, column=2, value=L)
            ws.cell(row=r, column=3, value=lib.entries[spec][L])
            ws.cell(row=r, column=5, value="是").font = Font(bold=True)
            r += 1
    wb.save(path)
    return None
