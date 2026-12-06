# -*- coding: utf-8 -*-
"""
线材优化下料方案 · 版式引擎（A4 横版 / 黑白线框版，无大面积填充）
============================================================
用途：不管插件是"往模板里填"还是"自己新建表"，跑完用它统一重排出可打印的版式。

两种用法：
  1) 已经写好的表 → 读回来 → 重排出打印稿
        python cutter_layout.py --in 原表.xlsx --sheet 优化方案 --out 打印稿.xlsx
  2) 已经是打印稿，原地重排（自动留 .bak）
        python cutter_layout.py --in 原表.xlsx --sheet 优化方案 --in-place

作为库调用：
    from cutter_layout import read_model, render_workbook, apply_layout
    model = read_model(ws)                 # dict: {'title':.., 'groups':[..]}
    render_workbook(model, '输出.xlsx')    # 生成新文件

数据模型（也是给插件约定的 JSON 结构）：
    {
      "title": "优化下料表",
      "groups": [
        {
          "name": "120X120X3.0-方管", "color": "灰色", "kerf": "5",
          "req": "[5020 x1]  [4625 x2]  [2400 x3]  [2200 x3]",
          "bars": [ {"seq":"1#","plan":"5020[90-90]×1","len":"6000",
                     "qty":"1","waste":"980（余料）","util":"83.67%"} , ... ],
          "sum": {"l1":"支数合计:","v1":"6","l2":"总原料:","v2":"30000",
                  "l3":"组利用率:","v3":"93.57%"}
        }, ...
      ]
    }
注意：所有值按【文本】原样保留，不要把 "6000"/"83.67%" 转成数字，
      否则列宽/换行会变、还会带出百分比格式。
"""
from __future__ import annotations

import argparse
import io
import json
import math
import os
import re
import shutil
import sys
import unicodedata

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties

# ---------------- 版式常量（改版式只改这里） ----------------
BLACK = 'FF000000'
FONT_CN = '微软雅黑'
GRAY_LINE = 'FFA6A6A6'      # 仅用于明细行之间的细分线，不用作填充

COL_W = {'A': 18, 'B': 46, 'C': 16, 'D': 8, 'E': 8, 'F': 6, 'G': 16, 'H': 8}
LAST_COL = 8

BC_MIN, BC_MAX = 80, 90   # B:C 总宽自适应范围（下料方案区，2026-11-30 用户定稿：
                          # 按各组下料方案最长行的显示宽换算，最少 80 最多 90）。
                          # 口径统一（2026-11-30）：COL_W/BC 值 = Excel 界面列宽值
                          # （Normal=等线 11 口径，见 render_workbook）

H_TITLE = 46      # 标题行
H_NAME = 45       # 型材名称行（16pt 固定）
H_HDR = 26        # 表头行（14 加粗）
H_SUM = 30        # 支数合计行
H_GAP = 10        # 组间空白行（A:H 合并、无边框无底纹）

H_REQ = 55        # 需求明细行：固定 55 起；每行最多 9 个片段，每多一行 +24
REQ_PIECES = 10
REQ_CAP_DW = 104  # 需求明细单行显示宽上限（dw）：只按片段数断行时，行宽超过
                  # Excel 可容纳宽度会被自动折出半个片段（如 "x20]" 掉到下一行）。
                  # 实测锚点：14pt 微软雅黑下 112dw 可容纳、116dw 折行，取 104 留余量
REQ_LINE_H = 24.0
REQ_SEP = '    '  # 需求明细片段间隔：4 个空格
PLAN_SEP = '      '  # 下料方案片段间隔：6 个空格
PLAN_PIECES = 5      # 下料方案每行片段上限（试点口径）

# 需求明细片段内：长度与数量之间的大写 X → 空格 + 小写 x（区分大小写）
# 例：5020X1 → 5020 x1；锚定到片段右括号 ]，不动型材名称里的 X
REQ_X_RE = re.compile(r'(?<=\d)X(?=\d+\])')

PLAN_MIN = 26     # 明细行：最小 26（13pt 单行），内容真折行才按行数加高
CPL_PLAN = 58     # 下料方案列（B:D 合并，78 单位≈144mm）在 13pt 下自然换行的“数字宽”
SZ_DATA = 13
SZ_SUM_L, SZ_SUM_V = 14, 16
SZ_TITLE = 20
SZ_NAME_L, SZ_NAME_V = 16, 16
SZ_REQ, SZ_HDR = 14, 14

LABEL_NAME = '型材名称'
LABEL_SUM = '支数合计'
NO_FILL = PatternFill(fill_type=None)


# ---------------- 基础工具 ----------------
def dw(text) -> int:
    """显示宽度：全角/宽字符按 2，其余按 1"""
    return sum(2 if unicodedata.east_asian_width(ch) in ('F', 'W') else 1
               for ch in str(text or ''))


def wrap_lines(text, cap) -> int:
    """估算 Excel 自动换行后的行数（连续空格优先断行，贪心）"""
    lines = 0
    for para in str(text or '').split('\n'):
        toks = re.split(r'(\s{2,})', para)
        cur, n = 0, 1
        for tok in toks:
            w = dw(tok)
            if not w:
                continue
            if cur + w <= cap:
                cur += w
            elif w <= cap:
                n += 1
                cur = w
            else:
                extra = int(math.ceil(w / float(cap)))
                n += extra if cur == 0 else extra + 1
                cur = w - cap * (extra - 1)
        lines += n
    return max(1, lines)


def break_text(text, cap=None, cap_pieces=None, sep='  ') -> str:
    """在“片段边界”插入受控换行，避免 Excel 自动折出半个片段（如只剩 "×1"）。
    cap       = 单行显示宽度上限（数字宽）
    cap_pieces= 单行片段个数上限（如需求明细一行最多 9 个）
    换行只落在片段之间。"""
    t = re.sub(r'\s*\n\s*', sep, str(text or '')).strip()
    if not t:
        return ''
    parts = [p for p in re.split(r'\s{2,}', t) if p]
    lines, cur, curw = [], [], 0
    for piece in parts:
        w = dw(piece)
        if cur and (
            (cap_pieces is not None and len(cur) >= cap_pieces)
            or (cap is not None and curw + dw(sep) + w > cap)
        ):
            lines.append(sep.join(cur))
            cur, curw = [piece], w
        elif cur:
            cur.append(piece)
            curw += dw(sep) + w
        else:
            cur, curw = [piece], w
    if cur:
        lines.append(sep.join(cur))
    return '\n'.join(lines)


def _txt(v) -> str:
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def normalize_req(text) -> str:
    """需求明细片段内的大写 X 归一为空格+小写 x（5020X1 → 5020 x1）。"""
    return REQ_X_RE.sub(' x', str(text or ''))


# ---------------- 从求解 JSON 构建数据模型（T25，2026-12-04） ----------------
def _pct(x) -> str:
    """利用率文本：整数百分比（VBA Format$(x,"0%") 口径，四舍五入到个位、
    0.5 按半进位处理与 VBA 一致）。None → 空串。"""
    if x is None:
        return ''
    return '%d%%' % int(x * 100 + 0.5)


def _waste_text(b) -> str:
    """余料文本（对齐 modData.WritePlanGroups 现行口径）：
    0 → 留空；waste_tag 非空 → "980（余料）"；否则裸数字。"""
    w = int(b.get('waste') or 0)
    tag = str(b.get('waste_tag') or '')
    if w == 0:
        return ''
    if tag:
        return '%d（%s）' % (w, tag)
    return str(w)


def build_model(payload: dict, kerf=5) -> dict:
    """求解 JSON payload → 版式模型。失败组也产块（error 非空 → 名称行 +
    「求解失败:」行），整表可进引擎渲染，VBA 不再需要 PlanGroupsAllOk 整表跳过。

    口径对齐 modData.WritePlanGroups：需求明细长度降序 "[LXn]" 片段 4 空格分隔、
    明细行利用率=单根 (bar_len-waste)/bar_len、合计行 l1/v1/l3/v3（无总原料）。"""
    groups = []
    for g in payload.get('groups') or []:
        if g.get('error'):
            groups.append({'name': _txt(g.get('name')), 'color': _txt(g.get('color')),
                           'kerf': '', 'req': '', 'error': _txt(g.get('error')),
                           'bars': [], 'sum': {}})
            continue
        demand = sorted(((int(L), int(n)) for L, n in (g.get('demand') or {}).items()),
                        reverse=True)
        bars = []
        for i, b in enumerate(g.get('bars') or []):
            bar_len = float(b.get('bar_len') or 0)
            waste = float(b.get('waste') or 0)
            util = (bar_len - waste) / bar_len if bar_len > 0 else 0.0
            bars.append({'seq': '%d#' % (i + 1), 'plan': _txt(b.get('text')),
                         'len': _txt(b.get('bar_len')), 'qty': _txt(b.get('times')),
                         'waste': _waste_text(b), 'util': _pct(util)})
        groups.append({'name': _txt(g.get('name')), 'color': _txt(g.get('color')),
                       'kerf': _txt(kerf),
                       'req': REQ_SEP.join('[%dX%d]' % (L, n) for L, n in demand),
                       'error': '', 'bars': bars,
                       'sum': {'l1': '支数合计:', 'v1': _txt(g.get('total_bars')),
                               'l3': '组利用率:', 'v3': _pct(g.get('utilization'))}})
    return {'title': '优化下料表', 'groups': groups}


# ---------------- 读回数据模型 ----------------
def read_model(ws) -> dict:
    """从一张已经写满数据的「优化方案」表里读出结构（不依赖具体行号）"""
    title = _txt(ws.cell(1, 1).value)
    groups = []
    r, max_row = 1, ws.max_row
    while r <= max_row:
        if _txt(ws.cell(r, 1).value).startswith(LABEL_NAME):
            d = {
                'name': _txt(ws.cell(r, 2).value),
                'color': _txt(ws.cell(r, 6).value),
                'kerf': _txt(ws.cell(r, 8).value),
                'req': _txt(ws.cell(r + 1, 2).value),
                'bars': [],
                'sum': {},
            }
            j = r + 3
            while j <= max_row and not _txt(ws.cell(j, 1).value).startswith(LABEL_SUM):
                if _txt(ws.cell(j, 1).value) or _txt(ws.cell(j, 2).value):
                    d['bars'].append({
                        'seq': _txt(ws.cell(j, 1).value),
                        'plan': _txt(ws.cell(j, 2).value),
                        'len': _txt(ws.cell(j, 5).value),
                        'qty': _txt(ws.cell(j, 6).value),
                        'waste': _txt(ws.cell(j, 7).value),
                        'util': _txt(ws.cell(j, 8).value),
                    })
                j += 1
            if j <= max_row:
                # 合计行两种口径：新版式（2026-11-30 定稿）A:E 合并标签、
                # v1=F、l3=G、v3=H；旧版式（豆包样板/历史文件）v1=D、
                # l2=E「总原料:」、v2=F。按 E 列标签识别，读回兼容。
                if _txt(ws.cell(j, 5).value) == '总原料:':
                    d['sum'] = {
                        'l1': _txt(ws.cell(j, 1).value) or '支数合计:',
                        'v1': _txt(ws.cell(j, 4).value),
                        'l2': _txt(ws.cell(j, 5).value),
                        'v2': _txt(ws.cell(j, 6).value),
                        'l3': _txt(ws.cell(j, 7).value) or '组利用率:',
                        'v3': _txt(ws.cell(j, 8).value),
                    }
                else:
                    d['sum'] = {
                        'l1': _txt(ws.cell(j, 1).value) or '支数合计:',
                        'v1': _txt(ws.cell(j, 6).value),
                        'l3': _txt(ws.cell(j, 7).value) or '组利用率:',
                        'v3': _txt(ws.cell(j, 8).value),
                    }
            groups.append(d)
            r = j + 1
        else:
            r += 1
    return {'title': title or '优化下料表', 'groups': groups}


# ---------------- 渲染 ----------------
def _side(style, color=BLACK):
    """版式计划线径 → openpyxl Side。'' / None → 无边框；
    thin_gray = 细分灰线（明细行之间专用，不用作填充）。"""
    if not style:
        return None
    return Side(style=('thin' if style == 'thin_gray' else style),
                color=(GRAY_LINE if style == 'thin_gray' else color))


def _plan(model) -> dict:
    """数据模型 → 渲染器无关的版式计划（apply_layout 与 layout_patch 的
    唯一真相源；禁止两处各算一遍）。

    输出结构（与 openpyxl / VBA 无关）：
      col_widths  {"A":18,...}             Excel 界面列宽值（B 列含 B:C 自适应）
      row_heights [[行号, 磅], ...]
      merges      ["A1:H1", ...]           按写入顺序
      cells       [{"r","c","v"?,"f":[字号,加粗],"a":"left|center|right",
                    "i"?:缩进,"w"?:换行,"fmt"?:NumberFormat}, ...]
                                           fmt="@"：先置文本格式再写值
                                           （"83%" 防被强转数值——T23 教训）
      borders     [{"r","c","e":{"left|right|top|bottom":
                                "thin|thin_gray|medium|thick"}}]  仅记非空边
      page        打印版式（A4 横版；margins = 英寸 [左右上下页眉页脚]）
      view        {"gridlines": False, "zoom": 70}
      stats       渲染统计（apply_layout 返回值用；layout_patch 不序列化）
    """
    col_widths = dict(COL_W)
    # ---- B:C 自适应（2026-11-30 用户定稿）：按各组下料方案最长行的显示宽换算
    #      （CPL_PLAN 口径：B:D 合并 78 单位在 13pt 下 ≈ 58dw），clamp 到 [80, 90]；
    #      C 保持 16，B 吃余量。D/E/H 固定见 COL_W。
    plan_dw = 0
    for g in model['groups']:
        for bar in g['bars']:
            for ln in str(bar.get('plan', '') or '').split('\n'):
                plan_dw = max(plan_dw, dw(ln))
    bc = int(math.ceil(plan_dw * 78.0 / CPL_PLAN)) - COL_W['D'] + 2
    bc = max(BC_MIN, min(BC_MAX, bc))
    col_widths['B'] = bc - COL_W['C']

    row_heights, merges, cells, borders = [], [], [], []
    stats = []

    def cell(r, c, v=None, size=SZ_DATA, bold=False, align='center',
             indent=0, wrap=False, fmt=None):
        rec = {'r': r, 'c': c, 'f': [size, bool(bold)], 'a': align}
        if indent:
            rec['i'] = indent
        if wrap:
            rec['w'] = True
        if v is not None and str(v) != '':
            rec['v'] = str(v)
            # T26b（2026-12-04）：带值单元格一律先置文本格式再写值（fmt="@"）。
            # 引擎渲染簿全部值都是文本（openpyxl 字符串）；VBA .Value 赋值会把
            # "5"/"6000"/"83%" 强转数值（T23 教训的完整形态），黄金等价与
            # read_model 往返都要求保持文本，故全部带 @。
            rec['fmt'] = fmt or '@'
        elif fmt:
            rec['fmt'] = fmt
        cells.append(rec)

    def row(r, size, bold, spec=None):
        """整行 8 列按 (size, bold, 居中) 铺底；spec = {列: 覆盖字段}。
        对齐 apply_layout 旧实现的 _style_row + 逐格覆盖口径。"""
        for cc in range(1, LAST_COL + 1):
            kw = dict(spec.get(cc, {}) if spec else {})
            cell(r, cc, v=kw.pop('v', None), size=kw.pop('size', size),
                 bold=kw.pop('bold', bold), align=kw.pop('align', 'center'),
                 indent=kw.pop('indent', 0), wrap=kw.pop('wrap', False),
                 fmt=kw.pop('fmt', None))

    def border(r, c, left='', right='', top='', bottom=''):
        if not (left or right or top or bottom):
            return
        e = {}
        for k, v in (('left', left), ('right', right),
                     ('top', top), ('bottom', bottom)):
            if v:
                e[k] = v
        borders.append({'r': r, 'c': c, 'e': e})

    # ---- 标题（左右不加竖边框，只有底部分隔线）----
    merges.append('A1:H1')
    cell(1, 1, model.get('title') or '优化下料表', size=SZ_TITLE, bold=True)
    for cc in range(1, LAST_COL + 1):
        border(1, cc, bottom='thin')
    row_heights.append([1, H_TITLE])

    r = 2
    for g in model['groups']:
        # ---- 失败组块（T25）：名称行 + 「求解失败:」行（B:H 合并）+ 组间空行 ----
        # 形态对齐 modData.WritePlanGroups 失败块（型材名称/颜色 + 求解失败原因），
        # 线框随组：组首粗线、组底粗线，错误文本按 REQ_CAP_DW 受控换行加高。
        if g.get('error'):
            name_r, err_r, gap_r = r, r + 1, r + 2
            err_text = break_text(g.get('error', ''), cap=REQ_CAP_DW, sep=REQ_SEP)
            err_lines = err_text.count('\n') + 1 if err_text else 1
            err_h = 30 + (err_lines - 1) * REQ_LINE_H
            row_heights += [[name_r, H_NAME], [err_r, err_h], [gap_r, H_GAP]]
            merges.append('B%d:D%d' % (name_r, name_r))
            merges.append('B%d:H%d' % (err_r, err_r))
            merges.append('A%d:H%d' % (gap_r, gap_r))
            row(name_r, SZ_NAME_L, True, spec={
                1: {'v': '型材名称:', 'align': 'left'},
                2: {'v': g['name'], 'align': 'left', 'indent': 1},
                5: {'v': '颜色:', 'align': 'right'},
                6: {'v': g.get('color', '')},
            })
            row(err_r, SZ_REQ, True, spec={
                1: {'v': '求解失败:', 'align': 'left'},
                2: {'v': err_text, 'align': 'left', 'indent': 1, 'wrap': True},
            })
            for rr in (name_r, err_r):
                for cc in range(1, LAST_COL + 1):
                    top = 'thick' if rr == name_r else ''
                    bottom = 'thin' if rr == name_r else 'thick'
                    right = 'medium' if cc == LAST_COL else 'thin'
                    if rr == err_r and cc == 2:
                        right = 'medium'
                    border(rr, cc,
                           left='medium' if cc == 1 else 'thin',
                           right=right, top=top, bottom=bottom)
            stats.append({'name': g['name'], 'bars': 0, 'failed': True,
                          'height_pt': round(H_NAME + err_h + H_GAP, 1)})
            r = gap_r + 1
            continue

        name_r, req_r, hdr_r = r, r + 1, r + 2
        data_r0 = r + 3
        data_r1 = data_r0 + len(g['bars']) - 1
        sum_r, gap_r = data_r1 + 1, data_r1 + 2

        # ---- 行高：型材名称 45 固定；需求明细 55 起（每行最多 9 个片段，每多一行 +24）；明细最小 26 ----
        row_heights.append([name_r, H_NAME])
        # 先归一（X → " x"，每片段宽 +1）再按宽度断行：否则宽度上限按归一前的
        # 片段计算，9 个片段恰好压线放行，渲染后超宽被 Excel 二次自动折出孤行
        req_text = break_text(normalize_req(g.get('req', '')), cap=REQ_CAP_DW,
                              cap_pieces=REQ_PIECES, sep=REQ_SEP)
        req_lines = req_text.count('\n') + 1 if req_text else 1
        req_h = max(H_REQ, H_REQ + (req_lines - 1) * REQ_LINE_H)
        row_heights.append([req_r, req_h])
        row_heights.append([hdr_r, H_HDR])
        data_h = 0.0
        for idx, bar in enumerate(g['bars']):
            plan_text = bar.get('plan', '')          # 原文不动，交给 Excel 自动换行
            lines = wrap_lines(plan_text, CPL_PLAN)  # 只用来算行高
            h = PLAN_MIN if lines <= 1 else lines * 17.0 + 4
            row_heights.append([data_r0 + idx, h])
            data_h += h
        row_heights += [[sum_r, H_SUM], [gap_r, H_GAP]]

        # ---- 合并区（与插件写入坐标一致）----
        merges.append('B%d:D%d' % (name_r, name_r))
        merges.append('B%d:H%d' % (req_r, req_r))
        merges.append('B%d:D%d' % (hdr_r, hdr_r))
        for rr in range(data_r0, data_r1 + 1):
            merges.append('B%d:D%d' % (rr, rr))
        merges.append('A%d:E%d' % (sum_r, sum_r))
        merges.append('A%d:H%d' % (gap_r, gap_r))

        # ---- 型材名称行：16pt 固定，全加粗 ----
        row(name_r, SZ_NAME_L, True, spec={
            1: {'v': '型材名称:', 'align': 'left'},
            2: {'v': g['name'], 'align': 'left', 'indent': 1},
            5: {'v': '颜色:', 'align': 'right'},
            6: {'v': g.get('color', '')},
            7: {'v': '锯缝:', 'align': 'right'},
            8: {'v': g.get('kerf', '')},
        })

        # ---- 需求明细行：14pt，标签与数据项加粗（2026-11-30 用户口径）----
        row(req_r, SZ_REQ, False, spec={
            1: {'v': '需求明细:', 'bold': True, 'align': 'left'},
            2: {'v': req_text, 'bold': True, 'align': 'left', 'indent': 1,
                'wrap': True},
        })

        # ---- 表头行：14 加粗；G 列整列右对齐口径（2026-11-30）----
        row(hdr_r, SZ_HDR, True, spec={
            1: {'v': '序号'}, 2: {'v': '下料方案'}, 5: {'v': '长度'},
            6: {'v': '数量'}, 7: {'v': '余料', 'align': 'right'},
            8: {'v': '利用率'},
        })

        # ---- 明细行：13pt（G 列真右对齐：indent=0 贴边，不学 E 列的 indent=1；
        #      余料 0 留空不回填；百分比文本先置文本格式——T23 教训）----
        for idx, bar in enumerate(g['bars']):
            rr = data_r0 + idx
            waste = bar.get('waste', '')
            util = bar.get('util', '')
            row(rr, SZ_DATA, False, spec={
                1: {'v': bar.get('seq', ''), 'bold': True},
                2: {'v': bar.get('plan', ''), 'align': 'left', 'indent': 1,
                    'wrap': True},
                5: {'v': bar.get('len', ''), 'align': 'right', 'indent': 1},
                6: {'v': bar.get('qty', '')},
                7: {'v': '' if waste == '0' else waste, 'align': 'right'},
                8: {'v': util,
                    'fmt': '@' if str(util).endswith('%') else None},
            })

        # ---- 合计行（2026-11-30 用户定稿）：移除「总原料」；
        #      A:E 合并放「支数合计:」右对齐，支数 F / 组利用率: G / 值 H ----
        s = g.get('sum') or {}
        v3 = s.get('v3', '')
        row(sum_r, SZ_SUM_L, True, spec={
            1: {'v': s.get('l1', '支数合计:'), 'align': 'right', 'indent': 1},
            6: {'v': s.get('v1', ''), 'size': SZ_SUM_V},
            7: {'v': s.get('l3', '组利用率:'), 'align': 'right'},
            8: {'v': v3, 'size': SZ_SUM_V,
                'fmt': '@' if str(v3).endswith('%') else None},
        })

        # ---- 边框：不用底色，靠线宽分层 ----
        #    组首：粗线(3pt)   名称行底：细线   抬头块底/表头底：中粗(2pt)
        #    明细行底：细分灰线  合计行上下：中粗   组底：粗线
        for rr in range(name_r, sum_r + 1):
            for cc in range(1, LAST_COL + 1):
                top = bottom = ''
                if rr == name_r:
                    top, bottom = 'thick', 'thin'
                elif rr == req_r:
                    bottom = 'medium'
                elif rr == hdr_r:
                    bottom = 'medium'
                elif data_r0 <= rr <= data_r1:
                    bottom = 'thin_gray'
                elif rr == sum_r:
                    top, bottom = 'medium', 'thick'
                # 需求明细行 B:H 合并区：Excel 保存时用左上角(B)样式覆盖全区，
                # 右缘(H)线径必须写在 B.right 上，否则右边框变细（左右不对称）
                right = 'medium' if cc == LAST_COL else 'thin'
                if rr == req_r and cc == 2:
                    right = 'medium'
                border(rr, cc,
                       left='medium' if cc == 1 else 'thin',
                       right=right, top=top, bottom=bottom)

        # 组间空白行：无边框、无底纹（空白新表默认态，无需记录）
        stats.append({'name': g['name'], 'bars': len(g['bars']),
                      'height_pt': round(H_NAME + req_h + H_HDR + data_h
                                         + H_SUM + H_GAP, 1)})
        r = gap_r + 1

    last_row = r - 1
    return {
        'col_widths': col_widths,
        'row_heights': row_heights,
        'merges': merges,
        'cells': cells,
        'borders': borders,
        'page': {'orientation': 'landscape', 'paper': 9, 'fit_width': 1,
                 'fit_height': 0, 'center_h': True,
                 'margins': [0.4, 0.4, 0.5, 0.45, 0.2, 0.2],
                 'title_rows': '1:1', 'area': 'A1:H%d' % last_row,
                 'footer': '第 &P 页 / 共 &N 页',
                 'footer_font': FONT_CN, 'footer_size': 9},
        'view': {'gridlines': False, 'zoom': 70},
        'stats': {'last_row': last_row, 'groups': stats},
    }


def apply_layout(ws, model) -> list:
    """把版式计划铺到 ws（ws 必须是空白新表）。全表不上底色，靠线框与字号分层。

    T26：渲染动作由 _plan(model) 描述（版式唯一真相源），本函数只做
    openpyxl 翻译；VBA modApply.ApplySheetPatch 消费同一计划的补丁形态
    （layout_patch）。返回 {'last_row', 'groups': 统计}。"""
    p = _plan(model)
    ws.title = '优化方案'
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    for col, width in p['col_widths'].items():
        ws.column_dimensions[col].width = width
    for r, h in p['row_heights']:
        ws.row_dimensions[r].height = h
    for rec in p['cells']:
        c = ws.cell(rec['r'], rec['c'])
        if 'v' in rec:
            c.value = rec['v']
        if rec.get('fmt'):
            c.number_format = rec['fmt']
        c.fill = NO_FILL
        c.font = Font(name=FONT_CN, size=rec['f'][0], bold=rec['f'][1], color=BLACK)
        c.alignment = Alignment(horizontal=rec['a'], vertical='center',
                                indent=rec.get('i', 0),
                                wrap_text=rec.get('w', False))
    for m in p['merges']:
        ws.merge_cells(m)
    for b in p['borders']:
        e = b['e']
        ws.cell(b['r'], b['c']).border = Border(
            left=_side(e.get('left')), right=_side(e.get('right')),
            top=_side(e.get('top')), bottom=_side(e.get('bottom')))
    pg = p['page']
    ws.page_setup.orientation = pg['orientation']
    ws.page_setup.paperSize = pg['paper']
    ws.page_setup.fitToWidth = pg['fit_width']
    ws.page_setup.fitToHeight = pg['fit_height']        # 高度不限，按内容自然分页
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = pg['center_h']
    m_l, m_r, m_t, m_b, m_h, m_f = pg['margins']
    ws.page_margins = PageMargins(left=m_l, right=m_r, top=m_t, bottom=m_b,
                                  header=m_h, footer=m_f)
    ws.print_title_rows = pg['title_rows']              # 每页重复标题行
    ws.print_area = pg['area']
    ws.oddFooter.right.text = pg['footer']
    ws.oddFooter.right.size = pg['footer_size']
    ws.oddFooter.right.font = pg['footer_font']

    # ---- 目标列宽随表携带（sheet 级定义名称，fallback 路径的 RunLayoutPass
    #      仍需要；T26 补丁路径整表由 modApply 落笔，不再产生该名称）----
    # 口径统一（2026-11-30）：COL_W 值 = Excel 界面列宽值。openpyxl 的 width
    # 写入 Excel 后显示值有 ~0.92 系数偏差（MDW 语义差），跨簿拷贝还会二次
    # 换算——所以列宽的最终落点由 VBA 拷回后在用户簿内按此名称重设（同簿
    # 赋值零换算，显示值精确=引擎常量）。无此名称时（旧渲染/回退路径）跳过。
    ref = '"' + ','.join(
        '%.2f' % ws.column_dimensions[c].width for c in 'ABCDEFGH') + '"'
    ws.defined_names['LAYOUT_COLW'] = DefinedName('LAYOUT_COLW', attr_text=ref)
    st = p['stats']
    return {'last_row': st['last_row'], 'groups': st['groups']}


def layout_patch(model) -> dict:
    """版式计划 → VBA modApply.ApplySheetPatch 的补丁 dict（T26）。

    与 apply_layout 消费同一个 _plan（版式唯一真相源）；返回值整体嵌入
    求解 payload["layout"]（JSON v1.1）。列宽=Excel 界面列宽值、行高=磅、
    边距=英寸，与 modApply 落笔口径一一对应；stats 不入补丁。"""
    p = _plan(model)
    return {k: p[k] for k in ('col_widths', 'row_heights', 'merges',
                              'cells', 'borders', 'page', 'view')}


def render_workbook(model, out_path) -> dict:
    """数据模型 → 全新工作簿（只含「优化方案」一张表）"""
    wb = Workbook()
    info = apply_layout(wb.active, model)
    wb.save(out_path)
    total = H_TITLE + sum(g['height_pt'] for g in info['groups'])
    info['height_pt_total'] = round(total, 1)
    info['height_mm'] = round(total * 25.4 / 72, 1)
    info['pages_est'] = round(total / 527.0, 2)     # A4 横版每页约 527pt
    return info


# ---------------- 两个场景的入口 ----------------
def from_workbook(src, sheet='优化方案', out=None, in_place=False) -> dict:
    """场景：插件已经把数据写进 src.xlsx 的某一页 → 重排出打印稿"""
    src = os.path.abspath(src)
    wb = load_workbook(src, data_only=True)
    if sheet not in wb.sheetnames:
        raise SystemExit('找不到工作表：%s（实际有：%s）' % (sheet, ', '.join(wb.sheetnames)))
    model = read_model(wb[sheet])
    wb.close()
    if not model['groups']:
        raise SystemExit('表里没有解析到「型材名称」分组，别是插件把表结构改了吧？先看一眼。')
    if in_place:
        bak = src + '.bak'
        if not os.path.exists(bak):
            shutil.copy2(src, bak)
        info = render_workbook(model, src)
        info['out'], info['backup'] = src, bak
    else:
        out = out or os.path.splitext(src)[0] + '_打印稿.xlsx'
        info = render_workbook(model, out)
        info['out'] = out
    info['group_count'] = len(model['groups'])
    return info


def from_json(js_path, out_path) -> dict:
    """场景：插件只吐 JSON/CSV，表由我们建"""
    with io.open(js_path, encoding='utf-8') as f:
        model = json.load(f)
    if not model.get('groups'):
        raise SystemExit('JSON 里没有 groups')
    return render_workbook(model, out_path)


def main(argv=None):
    ap = argparse.ArgumentParser(description='线材优化下料方案 · 版式引擎')
    ap.add_argument('--in', dest='src', required=False, help='输入 xlsx 或 json')
    ap.add_argument('--from-result', dest='from_result', default=None,
                    help='求解 JSON（multi_profile payload，T25：build_model 直读，失败组也渲染）；与 --in 互斥')
    ap.add_argument('--sheet', default='优化方案')
    ap.add_argument('--out', default=None)
    ap.add_argument('--in-place', action='store_true', help='原地重排（自动留 .bak）')
    a = ap.parse_args(argv)
    if bool(a.src) == bool(a.from_result):
        raise SystemExit('必须且只能提供 --in <xlsx|json> 或 --from-result <result.json> 之一')
    if a.from_result:
        # T25：求解 payload 直读（字段见 multi_profile.run_pipeline 的 groups[]），
        # 失败组也渲染；锯缝取 payload.config.kerf（缺省 5）
        with io.open(a.from_result, encoding='utf-8') as f:
            payload = json.load(f)
        if not (payload.get('groups') or []):
            raise SystemExit('JSON 里没有 groups')
        kerf = (payload.get('config') or {}).get('kerf', 5)
        model = build_model(payload, kerf=kerf)
        out = a.out or os.path.splitext(a.from_result)[0] + '_打印稿.xlsx'
        info = render_workbook(model, out)
        info['out'] = out
        info['group_count'] = len(model['groups'])
    elif a.src.lower().endswith('.json'):
        info = from_json(a.src, a.out or os.path.splitext(a.src)[0] + '.xlsx')
        print('OK ->', a.out)
    else:
        info = from_workbook(a.src, a.sheet, a.out, a.in_place)
        print('OK ->', info.get('out'), '| 分组', info.get('group_count'),
              '| 备份', info.get('backup', '-'))
    print('高度 %.1fmm ≈ %.2f 页' % (info.get('height_mm', 0), info.get('pages_est', 0)))
    for g in info.get('groups', []):
        print('   ', g)
    return 0


if __name__ == '__main__':
    sys.exit(main())
