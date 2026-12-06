# -*- coding: utf-8 -*-
"""T23 版式引擎冒烟测试（A4 横版黑白线框版）。

覆盖 §3.5 测试口径：
  1) 样板读回 → read_model → render → roundtrip 无损（组数 4、字段逐一一致）；
  2) 版式常量（行高 45/26/30/10、零填充、A4 横版 paperSize=9）；
  3) 数据一律按文本（不出现数值/百分比单元格）；
  4) normalize_req / break_text 归一口径（5020X1 → 5020 x1；[] 内逐字保留）。
"""
import importlib.util
import os
import re
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENGINE = os.path.join(ROOT, "cutter_layout.py")
SAMPLE = os.path.join(
    ROOT, "layout_template_a4", "样板_下料方案模板_A4横版.xlsx")
OUT = os.path.join(ROOT, "build", "test_run", "layout_smoke.xlsx")
# B4（2026-12-06）：build/ 被 gitignore，干净克隆后输出目录不存在会直接报错；
# 模块加载时自建（exist_ok，幂等）。
os.makedirs(os.path.dirname(OUT), exist_ok=True)

_spec = importlib.util.spec_from_file_location("cutter_layout", ENGINE)
cl = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(cl)


def _load_model(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    model = cl.read_model(wb["优化方案"])
    wb.close()
    return model


def _pieces(text):
    """需求明细片段序列（无损比对口径：换行/分隔差异不算丢失）。"""
    return [p for p in re.split(r"\s{2,}|\n+", str(text or "").strip()) if p]


class TestSampleRoundtrip(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        from openpyxl import load_workbook
        cls.m1 = _load_model(SAMPLE)
        cls.info = cl.render_workbook(cls.m1, OUT)
        cls.m2 = _load_model(OUT)
        # 供常量断言复用
        cls.ws = load_workbook(OUT)["优化方案"]

    @classmethod
    def tearDownClass(cls):
        cls.ws.parent.close()

    def test_sample_has_four_groups(self):
        self.assertEqual(self.m1["title"], "优化下料表")
        self.assertEqual(len(self.m1["groups"]), 4)      # 样板固定 4 组
        self.assertEqual(len(self.m2["groups"]), 4)

    def test_roundtrip_fields_lossless(self):
        bar_fields = ("seq", "plan", "len", "qty", "waste", "util")
        # 合计行 2026-11-30 定稿：移除「总原料」，渲染后无 l2/v2
        sum_fields = ("l1", "v1", "l3", "v3")
        for g1, g2 in zip(self.m1["groups"], self.m2["groups"]):
            for k in ("name", "color", "kerf"):
                self.assertEqual(g1.get(k, ""), g2.get(k, ""),
                                 (g1.get("name"), k))
            # 需求明细：引擎渲染做 X 归一 + 受控换行（源内 \n 也归一为片段分隔），
            # 无损口径 = 片段序列一致
            self.assertEqual(_pieces(cl.normalize_req(g1.get("req", ""))),
                             _pieces(g2.get("req", "")))
            self.assertEqual(len(g1["bars"]), len(g2["bars"]), g1.get("name"))
            for b1, b2 in zip(g1["bars"], g2["bars"]):
                for k in bar_fields:
                    v1, v2 = b1.get(k, ""), b2.get(k, "")
                    if k == "waste" and v1 == "0":
                        v1 = ""                     # 2026-11-30 口径：余料 0 留空
                        v2 = ""
                    self.assertEqual(v1, v2, (b1, k))
            for k in sum_fields:
                self.assertEqual(str(g1["sum"].get(k) or ""),
                                 str(g2["sum"].get(k) or ""))
            self.assertNotIn("l2", g2["sum"])
            self.assertNotIn("v2", g2["sum"])


class TestLayoutConstants(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        from openpyxl import load_workbook
        cls.wb = load_workbook(OUT)
        cls.ws = cls.wb["优化方案"]

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()

    def test_page_setup_a4_landscape(self):
        self.assertEqual(int(self.ws.page_setup.paperSize), 9)   # A4
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)
        self.assertEqual(self.ws.page_setup.fitToHeight, 0)
        self.assertEqual(self.ws.print_title_rows, "$1:$1")

    def test_zero_fill_everywhere(self):
        for row in self.ws.iter_rows():
            for c in row:
                self.assertIsNone(c.fill.fill_type, c.coordinate)

    def test_row_height_constants(self):
        seen = {"name": [], "hdr": [], "sum": [], "gap": []}
        gap_rows = []
        for r in range(1, self.ws.max_row + 1):
            a = str(self.ws.cell(r, 1).value or "")
            if a == "型材名称:":
                seen["name"].append(self.ws.row_dimensions[r].height)
            elif a == "序号":
                seen["hdr"].append(self.ws.row_dimensions[r].height)
            elif a.startswith("支数合计"):
                seen["sum"].append(self.ws.row_dimensions[r].height)
                seen["gap"].append(self.ws.row_dimensions[r + 1].height)
                gap_rows.append(r + 1)
        self.assertTrue(seen["name"])
        self.assertTrue(all(h == 45 for h in seen["name"]))
        self.assertTrue(seen["hdr"])
        self.assertTrue(all(h == 26 for h in seen["hdr"]))
        self.assertTrue(seen["sum"])
        self.assertTrue(all(h == 30 for h in seen["sum"]))
        self.assertTrue(seen["gap"])
        self.assertTrue(all(h == 10 for h in seen["gap"]))

    def test_gap_rows_borderless(self):
        """组间空白行：无边框无底纹（三线分组的留白段）。"""
        for r in range(1, self.ws.max_row + 1):
            if str(self.ws.cell(r, 1).value or "").startswith("支数合计"):
                for cc in range(1, 9):
                    b = self.ws.cell(r + 1, cc).border
                    for side in (b.top, b.bottom, b.left, b.right):
                        self.assertTrue(
                            side is None or side.style is None, (r + 1, cc))

    def test_column_widths(self):
        """2026-11-30 口径统一（Excel 界面列宽值，Normal=等线 11）：
        D/E/F/H=8 固定；B:C 总和 80~90 自适应。"""
        expect = {"A": 18, "D": 8, "E": 8, "F": 6, "G": 16, "H": 8}
        for col, w in expect.items():
            self.assertEqual(self.ws.column_dimensions[col].width, w, col)
        bc = (self.ws.column_dimensions["B"].width
              + self.ws.column_dimensions["C"].width)
        self.assertGreaterEqual(bc, 80, "B:C 总宽下限 80")
        self.assertLessEqual(bc, 90, "B:C 总宽上限 90")

    def test_sum_row_layout(self):
        """合计行：A:E 合并、无「总原料」、支数在 F、组利用率标签/值在 G/H。"""
        for r in range(1, self.ws.max_row + 1):
            if str(self.ws.cell(r, 1).value or "").startswith("支数合计"):
                mc = self.ws.cell(r, 1)
                self.assertEqual(mc.alignment.horizontal, "right", r)
                self.assertTrue(self.ws.cell(r, 6).value, r)      # F=支数
                self.assertTrue(self.ws.cell(r, 7).value, r)      # G=组利用率:
                self.assertTrue(self.ws.cell(r, 8).value, r)      # H=值
                self.assertIsNone(self.ws.cell(r, 5).value, r)    # E 已并入 A:E 合并

    def test_waste_zero_blank_and_right_align(self):
        """G 列整列右对齐（表头/明细/合计）；余料 0 留空不回填。"""
        for r in range(1, self.ws.max_row + 1):
            a = str(self.ws.cell(r, 1).value or "")
            if a == "余料":
                self.assertEqual(self.ws.cell(r, 7).alignment.horizontal,
                                 "right", r)   # 表头行
            if a.endswith("#") and str(self.ws.cell(r, 2).value or ""):
                g = self.ws.cell(r, 7)
                self.assertEqual(g.alignment.horizontal, "right", r)
                self.assertEqual(g.alignment.indent, 0, r)   # 真右对齐贴边
                self.assertNotEqual(str(g.value or ""), "0", r)

    def test_all_values_as_text(self):
        """数据一律按文本写（不转数值不设百分比格式）。"""
        for row in self.ws.iter_rows():
            for c in row:
                if c.value is not None:
                    self.assertIsInstance(c.value, str, c.coordinate)

    def test_req_row_data_bold(self):
        """需求明细数据项加粗（2026-11-30 用户口径）。"""
        for r in range(1, self.ws.max_row + 1):
            if str(self.ws.cell(r, 1).value or "") == "需求明细:":
                self.assertTrue(self.ws.cell(r, 2).font.bold, r)

    def test_req_row_merged_border_right_medium(self):
        """T23 真机回归：需求明细行 B:H 合并区右缘线径写在左上角 B.right
        （Excel 保存时用左上角样式覆盖全区），保证左右外框对称。"""
        for r in range(1, self.ws.max_row + 1):
            if str(self.ws.cell(r, 1).value or "") == "需求明细:":
                self.assertEqual(self.ws.cell(r, 2).border.right.style,
                                 "medium", r)            # B.right = 外缘线径
                self.assertEqual(self.ws.cell(r, 1).border.left.style,
                                 "medium", r)            # A.left 外缘


class TestNormalize(unittest.TestCase):

    def test_normalize_req_x(self):
        self.assertEqual(cl.normalize_req("[5020X1]  [4625X2]"),
                         "[5020 x1]  [4625 x2]")

    def test_normalize_req_keeps_angle(self):
        self.assertEqual(cl.normalize_req("[90-90]"), "[90-90]")

    def test_normalize_req_keeps_spec_name(self):
        self.assertEqual(cl.normalize_req("120X60X3.0-方管"),
                         "120X60X3.0-方管")     # 型材名不动（无 ] 锚）

    def test_break_text_piece_cap(self):
        self.assertEqual(
            cl.break_text("[5020 x1]  [4625 x2]  [2400 x3]",
                          cap_pieces=2, sep="    "),
            "[5020 x1]    [4625 x2]\n[2400 x3]")

    def test_break_text_width_cap_no_half_piece(self):
        """T23 真机回归：宽度超限必须断在片段边界，不得依赖 Excel 自动折行
        （否则半个片段如 "x20]" 掉到下一行）。"""
        pieces = ["[5820 x1]", "[5496 x1]", "[5020 x8]", "[3890 x1]",
                  "[3574 x1]", "[3550 x2]", "[1350 x2]", "[1300 x1]",
                  "[1230 x3]", "[853 x20]", "[841 x20]", "[800 x2]"]
        text = cl.break_text("  ".join(pieces), cap=cl.REQ_CAP_DW,
                             cap_pieces=cl.REQ_PIECES, sep=cl.REQ_SEP)
        out = [p for line in text.split("\n") for p in line.split(cl.REQ_SEP)]
        self.assertEqual(out, pieces)                    # 片段序列不丢不重排
        for line in text.split("\n"):
            self.assertLessEqual(cl.dw(line.replace(cl.REQ_SEP, "    ")),
                                 cl.REQ_CAP_DW)          # 每行宽 ≤ 上限
            self.assertLessEqual(len(line.split(cl.REQ_SEP)),
                                 cl.REQ_PIECES)          # 每行片段 ≤ 10

    def test_render_req_lines_within_cap_after_normalize(self):
        """真机回归：宽度上限必须按归一后的片段（"L x n"）计算。9 个四位片段
        归一前恰好 104dw 压线放行，归一后 113dw 被 Excel 二次自动折行，
        折出只剩一个片段的孤行。"""
        demand = [4480, 4095, 3665, 3385, 3000, 2500, 1900, 1795, 1770,
                  1600, 1180, 830, 510, 200]
        payload = {"groups": [{"name": "阳光房型材", "color": "白色",
                              "spec": "s", "demand": {"%d" % L: 1 for L in demand},
                              "bars": [], "total_bars": 0, "utilization": 1.0}]}
        patch = cl.layout_patch(cl.build_model(payload, kerf=5))
        cells = {(c["r"], c["c"]): c.get("v") for c in patch["cells"]}
        req_r = next(r for (r, c), v in cells.items() if c == 1 and v == "需求明细:")
        lines = str(cells[(req_r, 2)]).split("\n")
        self.assertEqual([p for ln in lines for p in ln.split(cl.REQ_SEP)],
                         ["[%d x1]" % L for L in demand])   # 片段不丢不重排
        for ln in lines:
            self.assertLessEqual(cl.dw(ln), cl.REQ_CAP_DW, ln)  # 行宽 ≤ 上限
        self.assertGreaterEqual(len(lines[0].split(cl.REQ_SEP)), 2, lines[0])
        self.assertGreaterEqual(len(lines[-1].split(cl.REQ_SEP)), 2, lines[-1])


class TestBuildModelFromResult(unittest.TestCase):
    """T25：build_model（求解 payload → 版式模型）与失败组块渲染。"""

    @classmethod
    def setUpClass(cls):
        cls.payload = {
            "config": {"kerf": 5},
            "groups": [
                {"name": "120X120X3.0-方管", "color": "灰色",
                 "demand": {"6000": 2, "4500": 3, "2400": 1},
                 "error": None, "total_bars": 4, "utilization": 0.9234,
                 "bars": [
                     {"text": "4500[1500-1500]×1", "bar_len": 6000,
                      "times": 2, "waste": 0, "waste_tag": None},
                     {"text": "2400[3550]×1", "bar_len": 6000,
                      "times": 1, "waste": 504, "waste_tag": "余料"},
                     {"text": "6000×1", "bar_len": 6000,
                      "times": 1, "waste": 2040, "waste_tag": None},
                 ]},
                {"name": "坏料组", "color": "黑色", "demand": {"6000": 5},
                 "error": "无可行解：来料长度不足", "total_bars": 0,
                 "utilization": None, "bars": []},
            ],
        }
        cls.model = cl.build_model(cls.payload, kerf=5)
        out = os.path.join(ROOT, "build", "test_run", "layout_from_result.xlsx")
        cls.info = cl.render_workbook(cls.model, out)
        from openpyxl import load_workbook
        cls.ws = load_workbook(out)["优化方案"]

    @classmethod
    def tearDownClass(cls):
        cls.ws.parent.close()

    def test_ok_group_fields_align_vba(self):
        g = self.model["groups"][0]
        self.assertEqual(g["kerf"], "5")
        self.assertEqual(g["req"], "[6000X2]    [4500X3]    [2400X1]")  # 长度降序
        self.assertEqual([b["seq"] for b in g["bars"]], ["1#", "2#", "3#"])
        self.assertEqual(g["bars"][1]["waste"], "504（余料）")   # 带余料注记
        self.assertEqual(g["bars"][0]["waste"], "")              # 0 留空
        self.assertEqual(g["bars"][0]["util"], "100%")
        self.assertEqual(g["bars"][1]["util"], "92%")            # 单根 (6000-504)/6000
        self.assertEqual(g["sum"], {"l1": "支数合计:", "v1": "4",
                                    "l3": "组利用率:", "v3": "92%"})

    def test_failed_group_block_rendered(self):
        """失败组渲染出「求解失败:」块，apply_layout 不抛异常。"""
        rows = [r for r in range(1, self.ws.max_row + 1)
                if str(self.ws.cell(r, 1).value or "").startswith("求解失败")]
        self.assertEqual(len(rows), 1)
        r = rows[0]
        self.assertIn("无可行解", str(self.ws.cell(r, 2).value))
        merged = {str(m) for m in self.ws.merged_cells.ranges}
        self.assertIn("B%d:H%d" % (r, r), merged)               # B:H 合并
        self.assertEqual(self.ws.cell(r, 2).alignment.wrap_text, True)
        self.assertTrue(self.ws.cell(r, 1).border.top is None
                        or self.ws.cell(r, 1).border.top.style is None)  # 非组首行
        self.assertEqual(self.ws.cell(r, 2).border.bottom.style, "thick")  # 组底粗线

    def test_failed_group_name_row_kept(self):
        """失败组仍有名称行（型材名称/颜色），与 VBA 失败块同构。"""
        rows = [r for r in range(1, self.ws.max_row + 1)
                if str(self.ws.cell(r, 1).value or "") == "型材名称:"]
        self.assertEqual(len(rows), 2)
        name_r = rows[1]
        self.assertEqual(self.ws.cell(name_r, 2).value, "坏料组")
        self.assertEqual(self.ws.cell(name_r, 6).value, "黑色")

    def test_all_values_as_text(self):
        for row in self.ws.iter_rows():
            for c in row:
                if c.value is not None and c.row > 1:
                    self.assertIsInstance(c.value, str, (c.coordinate, c.value))


def _apply_patch_openpyxl(ws, patch):
    """测试辅助：按 VBA modApply.ApplySheetPatch 的落笔语义用 openpyxl 应用补丁。
    与 apply_layout（同一 _plan 的 openpyxl 翻译）构成黄金等价对照。"""
    from openpyxl.styles import Alignment, Border, Font
    ws.title = '优化方案'
    for rng in list(ws.merged_cells.ranges):        # 步骤 0：清空既有合并
        ws.unmerge_cells(str(rng))
    for rec in patch['cells']:                      # 步骤 1：fmt 先置后写
        if rec.get('fmt'):
            ws.cell(rec['r'], rec['c']).number_format = rec['fmt']
    vals = [(rec['r'], rec['c'], rec['v'])          # 步骤 2：值 2D 等价写法
            for rec in patch['cells'] if 'v' in rec]
    if vals:
        arr = {}
        for r, c, v in vals:
            arr[(r, c)] = v
        for (r, c), v in arr.items():
            ws.cell(r, c).value = v
    for rec in patch['cells']:                      # 步骤 3：样式
        size, bold = rec['f']
        cell = ws.cell(rec['r'], rec['c'])
        cell.fill = cl.NO_FILL
        cell.font = Font(name=cl.FONT_CN, size=size, bold=bold, color=cl.BLACK)
        cell.alignment = Alignment(horizontal=rec['a'], vertical='center',
                                   indent=rec.get('i', 0),
                                   wrap_text=rec.get('w', False))
    for m in patch['merges']:                       # 步骤 4：合并
        ws.merge_cells(m)
    for r, h in patch['row_heights']:               # 步骤 5：行高
        ws.row_dimensions[r].height = h
    for col, w in patch['col_widths'].items():      # 步骤 6：列宽
        ws.column_dimensions[col].width = w
    for b in patch['borders']:                      # 步骤 7：边框
        e = b['e']
        ws.cell(b['r'], b['c']).border = Border(
            left=cl._side(e.get('left')), right=cl._side(e.get('right')),
            top=cl._side(e.get('top')), bottom=cl._side(e.get('bottom')))
    pg = patch['page']                              # 步骤 8：打印版式
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.page_setup.orientation = pg['orientation']
    ws.page_setup.paperSize = pg['paper']
    ws.page_setup.fitToWidth = pg['fit_width']
    ws.page_setup.fitToHeight = pg['fit_height']
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = pg['center_h']
    m_l, m_r, m_t, m_b, m_h, m_f = pg['margins']
    ws.page_margins = PageMargins(left=m_l, right=m_r, top=m_t, bottom=m_b,
                                  header=m_h, footer=m_f)
    ws.print_title_rows = pg['title_rows']
    ws.print_area = pg['area']
    ws.oddFooter.right.text = pg['footer']
    ws.oddFooter.right.size = pg['footer_size']
    ws.oddFooter.right.font = pg['footer_font']
    # 步骤 9：视图（窗口属性，openpyxl 只存 sheet_view 位；VBA 侧由
    # ActiveWindow.DisplayGridlines/Zoom 落笔，此处等价设置）
    ws.sheet_view.showGridLines = patch['view']['gridlines']
    ws.sheet_view.zoomScale = patch['view']['zoom']


class TestLayoutPatch(unittest.TestCase):
    """T26：_plan → layout_patch（版式补丁）与 apply_layout 黄金等价。
    两路输出逐格一致 = VBA modApply 落笔结果与引擎渲染簿一致。"""

    @classmethod
    def setUpClass(cls):
        from openpyxl import Workbook
        payload = TestBuildModelFromResult.payload  # 含失败组，覆盖两块形态
        cls.model = cl.build_model(payload, kerf=5)
        cls.patch = cl.layout_patch(cls.model)

        wb1 = Workbook()
        cls.info = cl.apply_layout(wb1.active, cls.model)
        cls.ws_engine = wb1.active

        wb2 = Workbook()
        _apply_patch_openpyxl(wb2.active, cls.patch)
        cls.ws_patch = wb2.active

    @staticmethod
    def _cell_sig(c):
        return (
            None if c.value is None else str(c.value),
            c.number_format,
            (c.font.name, float(c.font.size), bool(c.font.bold),
             c.font.color.rgb if c.font.color else None),
            (c.alignment.horizontal, c.alignment.vertical,
             c.alignment.indent, bool(c.alignment.wrap_text)),
            (c.fill.patternType is None,),
            tuple((s.style if s and s.style else None,
                   s.color.rgb if s and s.color else None)
                  for s in (c.border.left, c.border.right,
                            c.border.top, c.border.bottom)),
        )

    def _compare_full(self):
        ws1, ws2 = self.ws_engine, self.ws_patch
        max_r = max(ws1.max_row, ws2.max_row)
        max_c = max(ws1.max_column, ws2.max_column)
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                self.assertEqual(self._cell_sig(ws1.cell(r, c)),
                                 self._cell_sig(ws2.cell(r, c)),
                                 "单元格不一致：%s%d" % (chr(64 + c), r))
        self.assertEqual({str(m) for m in ws1.merged_cells.ranges},
                         {str(m) for m in ws2.merged_cells.ranges}, "合并区不一致")
        h1 = {k: v.height for k, v in ws1.row_dimensions.items() if v.height}
        h2 = {k: v.height for k, v in ws2.row_dimensions.items() if v.height}
        self.assertEqual(h1, h2, "行高不一致")
        w1 = {k: v.width for k, v in ws1.column_dimensions.items() if v.width}
        w2 = {k: v.width for k, v in ws2.column_dimensions.items() if v.width}
        self.assertEqual(w1, w2, "列宽不一致")
        ps1, ps2 = ws1.page_setup, ws2.page_setup
        for attr in ('orientation', 'paperSize', 'fitToWidth', 'fitToHeight'):
            self.assertEqual(getattr(ps1, attr), getattr(ps2, attr),
                             'page_setup.%s 不一致' % attr)
        self.assertEqual(ws1.print_title_rows, ws2.print_title_rows, "标题行不一致")
        self.assertEqual(str(ws1.print_area), str(ws2.print_area), "打印区域不一致")
        self.assertEqual(ws1.page_margins, ws2.page_margins, "页边距不一致")
        self.assertEqual(ws1.oddFooter.right.text, ws2.oddFooter.right.text,
                         "页脚不一致")
        self.assertEqual(ws1.sheet_view.showGridLines,
                         ws2.sheet_view.showGridLines, "网格线不一致")
        self.assertEqual(ws1.sheet_view.zoomScale, ws2.sheet_view.zoomScale,
                         "缩放不一致")

    def test_golden_equivalence(self):
        self._compare_full()

    def test_patch_schema(self):
        self.assertEqual(set(self.patch), {"col_widths", "row_heights",
                                           "merges", "cells", "borders",
                                           "page", "view"})
        self.assertEqual(self.patch['page']['paper'], 9)
        self.assertEqual(self.patch['page']['orientation'], 'landscape')
        self.assertTrue(self.patch['page']['area'].startswith('A1:H'))
        for rec in self.patch['cells']:
            self.assertIn(rec['a'], ('left', 'center', 'right'))
            self.assertTrue(1 <= rec['c'] <= 8)
            if 'i' in rec:
                self.assertNotEqual(rec['a'], 'center')  # 缩进不配居中
        # 百分比文本必须带 fmt="@"（T23 教训：防 VBA 写值时被强转数值）
        pct_cells = [rec for rec in self.patch['cells']
                     if str(rec.get('v', '')).endswith('%')]
        self.assertTrue(pct_cells)
        for rec in pct_cells:
            self.assertEqual(rec.get('fmt'), '@', rec)
        # B:C 自适应范围与 stats 不入补丁
        bc = (self.patch['col_widths']['B'] + self.patch['col_widths']['C'])
        self.assertTrue(80 <= bc <= 90, bc)
        self.assertNotIn('stats', self.patch)

    def test_patch_cells_no_value_only_styles(self):
        """样式记录允许无 v（如名称行合并区内空格）；有 v 必为非空字符串。"""
        for rec in self.patch['cells']:
            if 'v' in rec:
                self.assertIsInstance(rec['v'], str)
                self.assertNotEqual(rec['v'], '')


if __name__ == "__main__":
    unittest.main()
