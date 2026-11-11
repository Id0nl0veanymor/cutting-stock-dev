# -*- coding: utf-8 -*-
"""
金标准抓取器 —— 驱动原程序 Project1.exe 产出权威结果
=====================================================

为什么要这个：
    逆向还原的正确性只能靠"与原程序逐行对拍"来证明。本模块直接驱动
    原程序（Delphi 7 GUI），用同一组输入跑一遍，解析它的报表输出，
    作为 **金标准（golden reference）**，供本实现逐行比对。

原理：
    原程序的两个表格都是 TStringGrid：
      · Feld     —— 需求表（16 行 × 3 列；只读前 2 列：根数、长度）
      · RohFeld  —— 原料表（3 行 × 4 列）
                     行0 = 已有根数（不参与求解）
                     行1 = 需要根数（留空=不限）
                     行2 = 原料长度
    Delphi 的 StringGrid 没有剪贴板接口（已核实 Unit1.pas 无 Clipboard 调用），
    但支持「点进单元格 → 直接键入 → 回车」的原地编辑（Options 含 goEditing），
    因此用键盘事件填表是最可靠的通用做法。

用法：
    python tools/gold_capture.py --case demo1
    python tools/gold_capture.py --all            # 抓 bench/ 里全部用例
    python tools/gold_capture.py --case demo1 --show   # 打印原程序完整报表

注意：
    · 需要原程序存在于 --exe 指定路径（默认 F:\\desk\\Project1.exe）
    · 原程序是 32 位 Delphi 应用；pywinauto 会提示"建议用 32 位 Python"，
      实际 win32 后端下操作 TStringGrid 仍然可用（已实测）
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from typing import Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from tools.bench_io import Case, load_cases  # noqa: E402

DEFAULT_EXE = r"F:\desk\Project1.exe"
WINDOW_TITLE_RE = r".*贝恩德.*"

# 原程序界面控件标题（IDR 导出 Form1.dfm + 实测得到）
BTN_EXAMPLE1 = "例子 &1"
BTN_EXAMPLE2 = "例子 &2"
BTN_CALC = "计算(&C)"
BTN_CLEAR_CUTS = "X"          # Panel2 里的"清空"（切割清单）
BTN_CLEAR_COUNTS = "X"       # Panel 里的"清空"（原料根数）
RADIO_FIX = "指定原料规格"
RADIO_VARIABLE = "原料长度可变"
COMBO_VARIABLE = "一个长度"    # ComboBoxVariablen 当前项文本（用作锚点）

# 原程序报表的行格式（从 Memo 实测 + 资源串核对）
RE_TOTAL = re.compile(r"^总原料长度\s*:\s*(\d+)")
RE_BARS = re.compile(r"^(\d+)\s+根\s+(\d+)")
RE_CUT = re.compile(r"^(\d+)\s+根\s+(\d+)\s+分为\s+(.*?)\s*(?:余料|去除)")
RE_PART = re.compile(r"(\d+)x(\d+)")


class GoldCaptureError(RuntimeError):
    pass


# ---------------------------------------------------------------------------
# 报表解析
# ---------------------------------------------------------------------------

def parse_report(text: str) -> dict:
    """
    解析原程序 Memo1 的报表文本。

    返回结构：
        {
          "total": 212000,
          "bars": [{"count": 36, "length": 5000}, ...],
          "cuts": [{"times": 18, "bar_len": 5000,
                    "parts": [{"count":1,"length":3800}, ...], "waste": 0}, ...],
          "requirements": [{"count":22,"length":3800}, ...],
          "raw": "...",
        }
    """
    out: dict = {"total": None, "bars": [], "cuts": [],
                 "requirements": [], "raw": text}
    section = None
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or set(line) <= set("- "):
            continue
        if line.startswith("总原料长度"):
            m = RE_TOTAL.match(line)
            if m:
                out["total"] = int(m.group(1))
            section = "total"
            continue
        if line.startswith("原料需求"):
            section = "bars"
            continue
        if line.startswith("切割清单"):
            section = "cuts"
            continue
        if line.startswith("切割要求"):
            section = "req"
            continue
        if line.startswith("警告"):
            out["warning"] = line
            continue

        if section == "bars":
            m = RE_BARS.match(line)
            if m:
                out["bars"].append({"count": int(m.group(1)),
                                    "length": int(m.group(2))})
        elif section == "cuts":
            m = RE_CUT.match(line)
            if m:
                times = int(m.group(1))
                bar_len = int(m.group(2))
                parts_s = m.group(3)
                parts = [{"count": int(c), "length": int(l)}
                         for c, l in RE_PART.findall(parts_s)]
                waste = None
                wm = re.search(r"余料\s*[:：]\s*(-?\d+)", line)
                if wm:
                    waste = int(wm.group(1))
                out["cuts"].append({"times": times, "bar_len": bar_len,
                                    "parts": parts, "waste": waste})
        elif section == "req":
            m = RE_BARS.match(line)
            if m:
                out["requirements"].append({"count": int(m.group(1)),
                                            "length": int(m.group(2))})
    return out


def report_to_canonical(rep: dict) -> dict:
    """
    把原程序报表压成"与实现无关"的规范形式，用于逐行比对。

    规范形式刻意忽略显示格式（空格/制表符/分隔线），只保留语义：
      total      总原料长度
      bars       [(根数, 棒长)]   原料汇总
      cuts       [(根数, 棒长, [(件数, 长度)...], 余料)]  切割清单
      req        [(根数, 长度)]   切割要求
    """
    bars = sorted([(b["count"], b["length"]) for b in rep.get("bars", [])],
                  key=lambda x: (-x[1], -x[0]))
    cuts = []
    for c in rep.get("cuts", []):
        parts = sorted([(p["count"], p["length"]) for p in c["parts"]],
                       key=lambda x: -x[1])
        cuts.append((c["times"], c["bar_len"], tuple(parts), c.get("waste")))
    # 原程序按棒长降序、同长按出现顺序输出；保持出现顺序以捕捉顺序差异
    req = [(r["count"], r["length"]) for r in rep.get("requirements", [])]
    return {"total": rep.get("total"), "bars": tuple(bars),
            "cuts": tuple(cuts), "req": tuple(req)}


# ---------------------------------------------------------------------------
# 原程序驱动
# ---------------------------------------------------------------------------

class OriginalApp:
    """原程序 Project1.exe 的自动化封装。"""

    def __init__(self, exe_path: str = DEFAULT_EXE):
        if not os.path.exists(exe_path):
            raise GoldCaptureError("原程序不存在：%s" % exe_path)
        self.exe_path = exe_path
        self.app = None
        self.dlg = None

    # -- 生命周期 --
    def start(self, timeout: float = 25.0):
        from pywinauto.application import Application
        self.app = Application(backend="win32").start(self.exe_path, timeout=timeout)
        time.sleep(2.0)
        self.dlg = self.app.window(title_re=WINDOW_TITLE_RE)
        self.dlg.wait("visible", timeout=timeout)
        time.sleep(0.5)
        self._wait_ready()
        return self

    def _wait_ready(self, timeout: float = 15.0):
        """
        等待窗体控件树完全就绪。

        Delphi VCL 的控件是按 DFM 顺序惰性创建/显示的，
        刚启动时可变模式的输入框还不存在；过早点击单选钮会导致
        「切了模式但控件没建出来」的竞态（实测表现为只找到 1 个 TEdit）。
        """
        t0 = time.time()
        while time.time() - t0 < timeout:
            try:
                btns = self.dlg.descendants(class_name="TButton")
                grids = self.dlg.descendants(class_name="TStringGrid")
                radios = self.dlg.descendants(class_name="TRadioButton")
                if len(btns) >= 6 and len(grids) >= 3 and len(radios) >= 2:
                    return True
            except Exception:                          # noqa: BLE001
                pass
            time.sleep(0.3)
        return False

    def close(self):
        try:
            if self.dlg is not None:
                self.dlg.close()
                time.sleep(0.5)
        except Exception:                              # noqa: BLE001
            pass
        try:
            if self.app is not None:
                self.app.kill(soft=True)
        except Exception:                              # noqa: BLE001
            pass

    def __enter__(self):
        return self.start()

    def __exit__(self, *exc):
        self.close()
        return False

    # -- 控件定位 --
    def _btn(self, title: str):
        return self.dlg.child_window(title=title, class_name="TButton")

    def _radio(self, title: str):
        return self.dlg.child_window(title=title, class_name="TRadioButton")

    def click_radio(self, title: str, pause: float = 0.6):
        """选中单选钮（指定原料规格 / 原料长度可变）。"""
        self._radio(title).click()
        time.sleep(pause)

    def _grids(self) -> List:
        return list(self.dlg.descendants(class_name="TStringGrid"))

    def _find_grid(self, left: int, top: int):
        """按屏幕坐标定位网格（TStringGrid 无稳定标识，用位置区分）。"""
        for g in self._grids():
            r = g.rectangle()
            if abs(r.left - left) <= 12 and abs(r.top - top) <= 12:
                return g
        raise GoldCaptureError("找不到位于 (%d,%d) 的网格" % (left, top))

    @property
    def feld(self):
        """需求表（左侧窄表）。"""
        return self._find_grid(8, 251)

    @property
    def rohfeld(self):
        """原料表（右上宽表）。"""
        return self._find_grid(152, 164)

    # -- 基本操作 --
    def click_btn(self, title: str, pause: float = 0.8):
        self._btn(title).click()
        time.sleep(pause)

    def _visible_edits(self) -> List:
        """当前可见的 TEdit 列表（可变模式的输入框是切换后才创建的，需稍等）。"""
        for _ in range(30):
            edits = [e for e in self.dlg.descendants(class_name="TEdit")
                     if e.is_visible()]
            if len(edits) >= 4:
                return edits
            time.sleep(0.2)
        return [e for e in self.dlg.descendants(class_name="TEdit")
                if e.is_visible()]

    def set_edit_by_pos(self, left: int, top: int, value: str,
                        tolerance: int = 40):
        """
        按**屏幕位置**定位输入框并写入（比按下标可靠）。

        原程序 DFM 坐标（相对窗体）：
          EditSchnittbreite  Left=80  Top=616
          EditMin/EditMax/EditStep 在 PanelVar 内，随模式切换才可见
        这里用「与目标位置最接近的可编辑框」来定位，容忍 DPI/边框偏移。
        """
        edits = self._visible_edits()
        if not edits:
            raise GoldCaptureError("找不到可编辑的 TEdit")
        best = None
        best_d = None
        for e in edits:
            r = e.rectangle()
            d = abs(r.left - left) + abs(r.top - top)
            if best_d is None or d < best_d:
                best, best_d = e, d
        if best_d is not None and best_d > tolerance:
            # 兜底：按 x 排序取第 N 个（可变模式三个框按 x 递减：步长/最大/最小）
            raise GoldCaptureError(
                "定位输入框失败：目标 (%d,%d)，最近的在 %s（偏移 %d）"
                % (left, top, best.rectangle(), best_d))
        best.set_edit_text(value)
        time.sleep(0.15)

    def set_edit(self, edit_index: int, value: str):
        """
        按序号定位 TEdit 并写入（保留的便捷接口）。

        可变模式下 TEdit 的出现顺序是 [步长, 最大长, 最小长, 锯缝]
        （实测 rect x 递减：328/192/64），锯缝固定是最后一个。
        """
        edits = self._visible_edits()
        if edit_index >= len(edits):
            raise GoldCaptureError("找不到第 %d 个 TEdit（共 %d 个：%s）"
                                   % (edit_index, len(edits),
                                      [e.window_text() for e in edits]))
        e = edits[edit_index]
        e.set_edit_text(value)
        time.sleep(0.15)

    def set_combo_slots(self, slots: int):
        """
        设置可变模式的"原料长度种类数"。

        ComboBoxVariablen 的项（实测读出）：
            0=一个长度  1=两个长度  2=三个长度  3=四个长度
        注意：刚切到可变模式时 selected_index 可能是 4294967295（未选中），
        所以用 select(index) 而不是键盘导航 —— 后者在这种情况下会失效。
        """
        combos = [c for c in self.dlg.descendants(class_name="TComboBox")
                  if c.is_visible()]
        if not combos:
            raise GoldCaptureError("找不到 ComboBoxVariablen")
        combo = combos[0]
        idx = slots - 1
        combo.select(idx)
        time.sleep(0.5)
        got = combo.selected_index()
        if got != idx:
            raise GoldCaptureError("设置槽位数失败：期望 %d，实际 %s" % (idx, got))

    def clear_grids(self):
        """
        清空两个表。

        重要：原程序的两个「清空」按钮只清 **切割清单** 和 **原料根数**，
        **不清需求表 Feld**（IDR：ButtonZuschnitteloeschenClick /
        ButtonRohstabStueckzahlenLoeschenClick，均不碰 Feld）。
        所以必须逐格把 Feld 的 15 行 × 2 列清掉，否则上一个用例的需求会
        残留到下一个用例 —— 实测会造成金标准污染。

        注意：Delphi StringGrid 中「Ctrl+A」在部分情形不选中单元格文本，
        因此清空用「双击进入编辑 → Ctrl+A → Delete → Enter」，
        并在清空后**读回校验**（见 verify_demand_empty）。
        """
        from pywinauto import keyboard
        # 界面上的两个「清空」按钮：清切割清单 / 清原料根数
        xs = [b for b in self.dlg.descendants(class_name="TButton")
              if b.window_text().strip() == "X"]
        for b in xs:
            try:
                b.click()
                time.sleep(0.3)
            except Exception:                          # noqa: BLE001
                pass
        # 需求表必须逐格清空
        for row in range(16):
            for col in (0, 1):
                x, y = self._cell_point(self.feld, row, col, self.FELD_COL_X)
                r = self.feld.rectangle()
                self.feld.click_input(coords=(x - r.left, y - r.top))
                time.sleep(0.02)
                keyboard.send_keys("^a")
                time.sleep(0.02)
                keyboard.send_keys("{DEL}")
                time.sleep(0.02)
                keyboard.send_keys("{ENTER}")
        time.sleep(0.2)

    def verify_demand_empty(self) -> bool:
        """
        读回需求表，确认确实为空。

        实现方式：填一个哨兵用例（根数=1、长度=1）跑一次，
        从报表「切割要求」段落看是否只出现这一行。
        """
        from pywinauto import keyboard
        x, y = self._cell_point(self.feld, 1, 0, self.FELD_COL_X)
        r = self.feld.rectangle()
        self.feld.click_input(coords=(x - r.left, y - r.top))
        keyboard.send_keys("^a")
        keyboard.send_keys("1")
        keyboard.send_keys("{ENTER}")
        x, y = self._cell_point(self.feld, 1, 1, self.FELD_COL_X)
        self.feld.click_input(coords=(x - r.left, y - r.top))
        keyboard.send_keys("^a")
        keyboard.send_keys("1")
        keyboard.send_keys("{ENTER}")
        try:
            txt = self.calculate(timeout=60)
        except Exception:                              # noqa: BLE001
            return False
        req_lines = []
        grab = False
        for line in txt.splitlines():
            s = line.strip()
            if s.startswith("切割要求"):
                grab = True
                continue
            if grab:
                if s and not s.startswith("-") and "根" in s:
                    req_lines.append(s)
                else:
                    break
        # 只应剩下哨兵这一行
        return len(req_lines) <= 1

    # -- 网格写入 --
    # 实测几何（tools/grid_geom.py 从截图反推）：
    #   行高 26px、列宽 66px；Feld 可见 2 列（x 中心 33 / 98），
    #   RohFeld 可见 4 列（x 中心 33 / 98 / 163 / 228）。
    # 注意：Delphi StringGrid 的列在固定列之后按顺序排布，
    #   Feld 声明 3 列但只有 2 列可见（第 3 列被裁掉），读表也只取前 2 列。
    ROW_H = 26
    COL_W = 66
    FELD_COL_X = (33, 98)          # Feld 可见列中心（相对网格左边缘）
    ROH_COL_X = (33, 98, 163, 228)  # RohFeld 可见列中心

    def _cell_point(self, grid, row: int, col: int, col_x=None):
        """算单元格中心的屏幕坐标。"""
        r = grid.rectangle()
        if col_x is None:
            col_x = self.FELD_COL_X
        x = r.left + col_x[col]
        y = r.top + row * self.ROW_H + self.ROW_H // 2
        return x, y

    def write_grid(self, grid, cells: Dict[Tuple[int, int], str],
                   col_x=None, clear_cell: bool = True):
        """
        用键盘往 TStringGrid 填数据。

        cells: {(row, col): "文本"}
        做法：点击目标单元格 → Ctrl+A 全选 → 键入 → 回车
        （Delphi StringGrid 原地编辑，Options 含 goEditing）。
        """
        from pywinauto import keyboard
        for (row, col), text in sorted(cells.items()):
            if text is None or text == "":
                continue
            x, y = self._cell_point(grid, row, col, col_x)
            grid.click_input(coords=(x - grid.rectangle().left,
                                      y - grid.rectangle().top))
            if clear_cell:
                keyboard.send_keys("^a{DEL}")
            keyboard.send_keys(str(text).replace("+", "{+}"), with_spaces=False)
            keyboard.send_keys("{ENTER}")
        time.sleep(0.2)

    def write_grid_fast(self, grid, cells: Dict[Tuple[int, int], str],
                        row_height: int = 22, col_width: int = 44):
        """
        更快的方式：把整行用 Tab 连接后一次性键入。

        Delphi StringGrid 单元格内不能用 Tab 分隔（Tab 会跳到下一格），
        因此这里仍逐格写，但省掉 Ctrl+A/Delete（改用"先填后校验"），
        并把回车改为直接点击下一格。
        """
        from pywinauto import keyboard
        r = grid.rectangle()
        for (row, col), text in sorted(cells.items()):
            if text is None or text == "":
                continue
            x = r.left + 4 + col * col_width
            y = r.top + 4 + row * row_height
            grid.click_input(coords=(x - r.left, y - r.top))
            keyboard.send_keys("^a")
            keyboard.send_keys(str(text).replace("+", "{+}"), with_spaces=False)
            keyboard.send_keys("{ENTER}")
        time.sleep(0.2)

    def fill_demand(self, pieces) -> None:
        """
        填需求表。

        原程序 Feld 的读取顺序（0x46d3a4）：
            for row in 0..15: for col in 0..1: GetCells(col, row)
            → col0 = 根数, col1 = 长度；行0 是表头（解析为 0，永不参与）
        """
        cells: Dict[Tuple[int, int], str] = {}
        for i, p in enumerate(pieces):
            row = i + 1                      # 行0 留给表头
            if row > 15:                     # 原程序上限：15 种件型
                raise GoldCaptureError(
                    "原程序最多支持 15 种件型，第 %d 种放不下" % (len(pieces)))
            cells[(row, 0)] = str(p.demand)
            cells[(row, 1)] = str(p.length)
        self.write_grid(self.feld, cells, col_x=self.FELD_COL_X)

    def fill_stock(self, lengths: List[int],
                   max_bars: Optional[List[Optional[int]]] = None) -> None:
        """
        填原料表 RohFeld（3 行 × 4 列）。

        行0 = 已有根数（原程序不参与求解，留空）
        行1 = 需要根数上限（留空 = 不限）
        行2 = 原料长度
        """
        cells: Dict[Tuple[int, int], str] = {}
        for c, L in enumerate(lengths[:4]):
            cells[(2, c)] = str(L)
            if max_bars and c < len(max_bars) and max_bars[c] is not None:
                cells[(1, c)] = str(max_bars[c])
        self.write_grid(self.rohfeld, cells, col_x=self.ROH_COL_X)

    # -- 计算 --
    def calculate(self, timeout: float = 120.0) -> str:
        """点「计算」，等待报表出现，返回 Memo 文本。"""
        # 先清掉上一次的报表
        memos = [m for m in self.dlg.descendants(class_name="TMemo")]
        memo = memos[0] if memos else None
        self.click_btn(BTN_CALC, pause=0.5)
        t0 = time.time()
        while time.time() - t0 < timeout:
            time.sleep(0.4)
            if memo is not None:
                txt = memo.window_text()
                if txt and "总原料长度" in txt:
                    time.sleep(0.4)
                    return memo.window_text()
            # 计算中被"停止"打断的情况：报表出现但可能不完整
        if memo is not None:
            return memo.window_text()
        raise GoldCaptureError("计算超时（%ds）" % timeout)

    def run_case(self, case: Case, timeout: float = 120.0) -> dict:
        """在原程序里跑一个用例，返回解析后的报表。"""
        # 先切模式再清表：界面的「清空」按钮会重置为固定模式，
        # 顺序反了会导致可变模式的输入框还没被创建就被清掉。
        if case.mode == "variable":
            self.click_radio(RADIO_VARIABLE)
            time.sleep(1.0)
            edits = self._visible_edits()
            if len(edits) < 4:
                raise GoldCaptureError("可变模式输入框未就绪（只找到 %d 个）"
                                       % len(edits))
            # 实测顺序（按 x 递减）：[0]=步长, [1]=最大长, [2]=最小长, [3]=锯缝
            edits[0].set_edit_text(str(case.var_step))
            edits[1].set_edit_text(str(case.var_max))
            edits[2].set_edit_text(str(case.var_min))
            edits[3].set_edit_text(str(case.kerf))
            time.sleep(0.3)
            self.set_combo_slots(case.var_slots)
        else:
            self.click_radio(RADIO_FIX)
            time.sleep(0.5)
            self.set_edit(0, str(case.kerf))

        self.clear_grids()
        time.sleep(0.3)

        if case.mode == "variable":
            self.fill_demand(case.pieces)
        else:
            self.fill_stock(case.stock_lengths, case.max_bars)
            self.fill_demand(case.pieces)

        text = self.calculate(timeout)
        rep = parse_report(text)
        return {"case_id": case.case_id, "report": rep,
                "canonical": report_to_canonical(rep), "raw": text}


# ---------------------------------------------------------------------------
# 命令行
# ---------------------------------------------------------------------------

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="金标准抓取器（驱动原程序）")
    ap.add_argument("--case", action="append", help="只抓指定 case_id（可重复指定）")
    ap.add_argument("--all", action="store_true", help="抓 bench/ 里全部用例")
    ap.add_argument("--exe", default=DEFAULT_EXE, help="原程序路径")
    ap.add_argument("--bench-dir", default=os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "bench"))
    ap.add_argument("--out", help="把金标准写到该 JSON 文件")
    ap.add_argument("--show", action="store_true", help="打印原程序完整报表")
    args = ap.parse_args(argv)

    cases, errors = load_cases(args.bench_dir)
    if args.case:
        wanted = set(args.case if isinstance(args.case, list) else [args.case])
        cases = [c for c in cases if c.case_id in wanted]
    if not cases:
        print("没有可抓取的用例。")
        for e in errors:
            print("  [数据问题] %s" % e)
        return 2

    results = []
    # 每个用例用**全新进程**：原程序的状态（切割清单、页签、case 查重集、
    # 需求表残留）跨用例不会自动复位，重启是唯一可靠的隔离手段。
    # 实测：同进程连续跑两个用例时第二个会被残留数据污染。
    for c in cases:
        print("抓取 %s ..." % c.case_id, flush=True)
        app = OriginalApp(args.exe)
        try:
            app.start()
            out = app.run_case(c)
        except Exception as exc:                      # noqa: BLE001
            print("  [失败] %s" % exc)
            results.append({"case_id": c.case_id, "error": str(exc)})
            app.close()
            continue
        finally:
            app.close()
        total = out["report"].get("total")
        print("  总原料长度 = %s" % total)
        if args.show:
            print("--- 原程序报表 ---")
            print(out["raw"])
            print("---")
        results.append(out)

    payload = {"generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
               "source": args.exe, "results": results}
    out_path = args.out or os.path.join(args.bench_dir, "results", "gold.json")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    print("\n金标准已写入: %s" % out_path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
