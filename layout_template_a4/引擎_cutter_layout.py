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
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties

# ---------------- 版式常量（改版式只改这里） ----------------
BLACK = 'FF000000'
FONT_CN = '微软雅黑'
GRAY_LINE = 'FFA6A6A6'      # 仅用于明细行之间的细分线，不用作填充

COL_W = {'A': 18, 'B': 46, 'C': 16, 'D': 16, 'E': 12.5, 'F': 10.5, 'G': 16, 'H': 12}
LAST_COL = 8

H_TITLE = 46      # 标题行
H_NAME = 45       # 型材名称行（16pt 固定）
H_HDR = 26        # 表头行（14 加粗）
H_SUM = 30        # 支数合计行
H_GAP = 10        # 组间空白行（A:H 合并、无边框无底纹）

H_REQ = 55        # 需求明细行：固定 55 起；每行最多 10 个片段，每多一行 +24
REQ_PIECES = 10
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
SZ_SUM_L, SZ_SUM_V = 14, 14
SZ_TITLE = 20
SZ_NAME_L, SZ_NAME_V = 16, 16
SZ_REQ, SZ_HDR = 14, 14

thin_black = Side(style='thin', color=BLACK)
med_black = Side(style='medium', color=BLACK)
thick_black = Side(style='thick', color=BLACK)
thin_gray = Side(style='thin', color=GRAY_LINE)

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
                d['sum'] = {
                    'l1': _txt(ws.cell(j, 1).value) or '支数合计:',
                    'v1': _txt(ws.cell(j, 4).value),
                    'l2': _txt(ws.cell(j, 5).value) or '总原料:',
                    'v2': _txt(ws.cell(j, 6).value),
                    'l3': _txt(ws.cell(j, 7).value) or '组利用率:',
                    'v3': _txt(ws.cell(j, 8).value),
                }
            groups.append(d)
            r = j + 1
        else:
            r += 1
    return {'title': title or '优化下料表', 'groups': groups}


# ---------------- 渲染 ----------------
def _style_row(ws, row, font_size=12, bold=False, color=BLACK,
               halign='center', wrap=False):
    for cc in range(1, LAST_COL + 1):
        cl = ws.cell(row, cc)
        cl.fill = NO_FILL
        cl.font = Font(name=FONT_CN, size=font_size, bold=bold, color=color)
        cl.alignment = Alignment(horizontal=halign, vertical='center', wrap_text=wrap)


def apply_layout(ws, model) -> list:
    """把数据模型铺到 ws（ws 必须是空白新表）。全表不上底色，靠线框与字号分层。"""
    ws.title = '优化方案'
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    for col, width in COL_W.items():
        ws.column_dimensions[col].width = width

    # ---- 标题（左右不加竖边框，只有底部分隔线）----
    r = 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=LAST_COL)
    c = ws.cell(r, 1, model.get('title') or '优化下料表')
    c.fill = NO_FILL
    c.font = Font(name=FONT_CN, size=SZ_TITLE, bold=True, color=BLACK)
    c.alignment = Alignment(horizontal='center', vertical='center')
    for cc in range(1, LAST_COL + 1):
        ws.cell(r, cc).border = Border(bottom=thin_black)
    ws.row_dimensions[r].height = H_TITLE

    r = 2
    stats = []
    for g in model['groups']:
        name_r, req_r, hdr_r = r, r + 1, r + 2
        data_r0 = r + 3
        data_r1 = data_r0 + len(g['bars']) - 1
        sum_r, gap_r = data_r1 + 1, data_r1 + 2

        # ---- 行高：型材名称 45 固定；需求明细 55 起（每行最多 10 个片段，每多一行 +24）；明细最小 26 ----
        ws.row_dimensions[name_r].height = H_NAME
        req_text = normalize_req(break_text(g.get('req', ''), cap_pieces=REQ_PIECES, sep=REQ_SEP))
        req_lines = req_text.count('\n') + 1 if req_text else 1
        ws.row_dimensions[req_r].height = max(H_REQ, H_REQ + (req_lines - 1) * REQ_LINE_H)
        ws.row_dimensions[hdr_r].height = H_HDR
        bar_h, plan_texts = [], []
        for idx, bar in enumerate(g['bars']):
            plan_text = bar.get('plan', '')          # 原文不动，交给 Excel 自动换行
            lines = wrap_lines(plan_text, CPL_PLAN)  # 只用来算行高
            h = PLAN_MIN if lines <= 1 else lines * 17.0 + 4
            ws.row_dimensions[data_r0 + idx].height = h
            bar_h.append(h)
            plan_texts.append(plan_text)
        ws.row_dimensions[sum_r].height = H_SUM
        ws.row_dimensions[gap_r].height = H_GAP

        # ---- 合并区（与插件写入坐标一致）----
        ws.merge_cells(start_row=name_r, start_column=2, end_row=name_r, end_column=4)
        ws.merge_cells(start_row=req_r, start_column=2, end_row=req_r, end_column=8)
        ws.merge_cells(start_row=hdr_r, start_column=2, end_row=hdr_r, end_column=4)
        for rr in range(data_r0, data_r1 + 1):
            ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
        ws.merge_cells(start_row=sum_r, start_column=1, end_row=sum_r, end_column=3)
        ws.merge_cells(start_row=gap_r, start_column=1, end_row=gap_r, end_column=8)

        # ---- 型材名称行：白底，16pt 固定，全加粗 ----
        _style_row(ws, name_r, font_size=SZ_NAME_L, bold=True)
        ws.cell(name_r, 1, '型材名称:').alignment = Alignment(horizontal='left', vertical='center')
        ws.cell(name_r, 2, g['name']).font = Font(name=FONT_CN, size=SZ_NAME_V, bold=True, color=BLACK)
        ws.cell(name_r, 2).alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.cell(name_r, 5, '颜色:').alignment = Alignment(horizontal='right', vertical='center')
        ws.cell(name_r, 6, g.get('color', ''))
        ws.cell(name_r, 7, '锯缝:').alignment = Alignment(horizontal='right', vertical='center')
        ws.cell(name_r, 8, g.get('kerf', ''))

        # ---- 需求明细行：白底 14pt ----
        _style_row(ws, req_r, font_size=SZ_REQ)
        ws.cell(req_r, 1, '需求明细:').font = Font(name=FONT_CN, size=SZ_REQ, bold=True, color=BLACK)
        ws.cell(req_r, 1).alignment = Alignment(horizontal='left', vertical='center')
        ws.cell(req_r, 2, req_text).alignment = Alignment(
            horizontal='left', vertical='center', wrap_text=True, indent=1)

        # ---- 表头行：白底 14 加粗（上下各一道中粗线当"表头带"）----
        _style_row(ws, hdr_r, font_size=SZ_HDR, bold=True)
        for col_idx, label in ((1, '序号'), (2, '下料方案'), (5, '长度'),
                               (6, '数量'), (7, '余料'), (8, '利用率')):
            ws.cell(hdr_r, col_idx, label)

        # ---- 明细行：白底 14pt ----
        for idx, bar in enumerate(g['bars']):
            row = data_r0 + idx
            _style_row(ws, row, font_size=SZ_DATA)
            ws.cell(row, 1, bar.get('seq', '')).font = Font(
                name=FONT_CN, size=SZ_DATA, bold=True, color=BLACK)
            ws.cell(row, 2, plan_texts[idx]).alignment = Alignment(
                horizontal='left', vertical='center', wrap_text=True, indent=1)
            ws.cell(row, 5, bar.get('len', '')).alignment = Alignment(
                horizontal='right', vertical='center', indent=1)
            # 数量 / 余料 / 利用率：13pt 粗体；长度 E 列保持常规
            for col in (6, 7, 8):
                ws.cell(row, col, bar.get(
                    {6: 'qty', 7: 'waste', 8: 'util'}[col], '')).font = Font(
                    name=FONT_CN, size=SZ_DATA, bold=True, color=BLACK)

        # ---- 合计行：白底，标签 14 / 数值 14 加粗 ----
        s = g.get('sum') or {}
        _style_row(ws, sum_r, font_size=SZ_SUM_L, bold=True)
        ws.cell(sum_r, 1, s.get('l1', '支数合计:')).alignment = Alignment(
            horizontal='right', vertical='center', indent=1)
        ws.cell(sum_r, 4, s.get('v1', '')).font = Font(
            name=FONT_CN, size=SZ_SUM_V, bold=True, color=BLACK)
        ws.cell(sum_r, 5, s.get('l2', '总原料:')).alignment = Alignment(
            horizontal='right', vertical='center')
        ws.cell(sum_r, 6, s.get('v2', '')).font = Font(
            name=FONT_CN, size=SZ_SUM_V, bold=True, color=BLACK)
        ws.cell(sum_r, 7, s.get('l3', '组利用率:')).alignment = Alignment(
            horizontal='right', vertical='center')
        ws.cell(sum_r, 8, s.get('v3', '')).font = Font(
            name=FONT_CN, size=SZ_SUM_V, bold=True, color=BLACK)

        # ---- 边框：不用底色，靠线宽分层 ----
        #    组首：粗线(3pt)   名称行底：细线   抬头块底/表头底：中粗(2pt)
        #    明细行底：细分灰线  合计行上下：中粗   组底：粗线
        for rr in range(name_r, sum_r + 1):
            for cc in range(1, LAST_COL + 1):
                top = bottom = None
                if rr == name_r:
                    top, bottom = thick_black, thin_black
                elif rr == req_r:
                    bottom = med_black
                elif rr == hdr_r:
                    bottom = med_black
                elif data_r0 <= rr <= data_r1:
                    bottom = thin_gray
                elif rr == sum_r:
                    top, bottom = med_black, thick_black
                ws.cell(rr, cc).border = Border(
                    left=med_black if cc == 1 else thin_black,
                    right=med_black if cc == LAST_COL else thin_black,
                    top=top, bottom=bottom)

        # 组间空白行：无边框、无底纹
        for cc in range(1, LAST_COL + 1):
            ws.cell(gap_r, cc).border = Border()
            ws.cell(gap_r, cc).fill = NO_FILL

        data_h = sum((ws.row_dimensions[rr].height or 15)
                     for rr in range(data_r0, data_r1 + 1))
        stats.append({'name': g['name'], 'bars': len(g['bars']), 'height_pt': round(
            H_NAME + ws.row_dimensions[req_r].height + H_HDR
            + data_h + H_SUM + H_GAP, 1)})
        r = gap_r + 1

    last_row = r - 1

    # ---- 打印版式：A4 横版 ----
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4          # 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0                       # 高度不限，按内容自然分页
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.45,
                                  header=0.2, footer=0.2)
    ws.print_title_rows = '1:1'                         # 每页重复标题行
    ws.print_area = 'A1:H%d' % last_row
    ws.oddFooter.right.text = '第 &P 页 / 共 &N 页'
    ws.oddFooter.right.size = 9
    ws.oddFooter.right.font = FONT_CN
    return {'last_row': last_row, 'groups': stats}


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
    ap.add_argument('--in', dest='src', required=True, help='输入 xlsx 或 json')
    ap.add_argument('--sheet', default='优化方案')
    ap.add_argument('--out', default=None)
    ap.add_argument('--in-place', action='store_true', help='原地重排（自动留 .bak）')
    a = ap.parse_args(argv)
    if a.src.lower().endswith('.json'):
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
