# -*- coding: utf-8 -*-
"""
Delphi TStringGrid 网格几何探测
================================

原程序的输入表都是 TStringGrid（Delphi 自绘控件）：
  · 不支持剪贴板粘贴（已核实 Unit1.pas 无 Clipboard 调用）
  · UIA 后端不暴露单元格（实测 Table 数量为 0）
  · 唯一可行的通用写入方式 = 「点进单元格 → 键入 → 回车」

而点击需要精确的行列像素位置。Delphi 不公开行高列宽，
本模块用**图像分析**反推：从网格截图里找出横竖网格线的位置。

原理：
  TStringGrid 用 ddraw/直接绘制的网格线是浅灰/深灰的等差像素行，
  而单元格文字是黑色。因此：
  · 水平方向：对每一行像素统计「非白且非文字色」的像素数，
    出现明显峰值的位置即网格线
  · 垂直方向：同理

用法：
    python tools/grid_geom.py            # 探测并打印
    python tools/grid_geom.py --json     # 输出 JSON
"""

from __future__ import annotations

import argparse
import json
import sys
import os
from typing import List, Tuple

try:
    from PIL import Image
except ImportError:
    print("需要 pillow：pip install pillow")
    raise


def detect_grid_lines(img, axis: str = "h",
                      min_run: int = 1) -> List[int]:
    """
    检测网格线位置。

    axis="h" → 返回水平网格线的 y 坐标（行分隔线）
    axis="v" → 返回垂直网格线的 x 坐标（列分隔线）
    """
    w, h = img.size
    px = img.convert("L").load()
    scores = []
    if axis == "h":
        for y in range(h):
            cnt = 0
            for x in range(w):
                v = px[x, y]
                # 网格线是浅灰（约 192~224），文字是深色（< 100）
                if 150 <= v <= 240:
                    cnt += 1
            scores.append(cnt)
    else:
        for x in range(w):
            cnt = 0
            for y in range(h):
                v = px[x, y]
                if 150 <= v <= 240:
                    cnt += 1
            scores.append(cnt)

    thr = max(2, (w if axis == "h" else h) // 4)
    lines = []
    for i, s in enumerate(scores):
        if s >= thr:
            lines.append(i)
    # 合并相邻
    merged = []
    for p in lines:
        if merged and p - merged[-1][-1] <= 2:
            merged[-1].append(p)
        else:
            merged.append([p])
    return [int(sum(g) / len(g)) for g in merged]


def row_centers(lines: List[int], height: int) -> List[int]:
    """
    由分隔线推算每一行的中心 y。

    lines 是网格线的 y 坐标（含首尾边框）。第 i 行的中心 =
    第 i 与第 i+1 条线的中点。
    """
    if len(lines) < 2:
        return []
    centers = []
    for i in range(len(lines) - 1):
        centers.append((lines[i] + lines[i + 1]) // 2)
    return centers


def col_centers(lines: List[int], width: int) -> List[int]:
    if len(lines) < 2:
        return []
    centers = []
    for i in range(len(lines) - 1):
        centers.append((lines[i] + lines[i + 1]) // 2)
    return centers


def analyze(path: str) -> dict:
    img = Image.open(path)
    h_lines = detect_grid_lines(img, "h")
    v_lines = detect_grid_lines(img, "v")
    return {
        "path": path,
        "size": img.size,
        "h_lines": h_lines,
        "v_lines": v_lines,
        "row_centers": row_centers(h_lines, img.size[1]),
        "col_centers": col_centers(v_lines, img.size[0]),
        "row_height": (h_lines[1] - h_lines[0]) if len(h_lines) > 1 else None,
        "col_width": (v_lines[1] - v_lines[0]) if len(v_lines) > 1 else None,
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="TStringGrid 网格几何探测")
    ap.add_argument("image", nargs="?", help="网格截图路径")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    if not args.image:
        print(__doc__)
        return 1
    info = analyze(args.image)
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0
    print("图片: %s  尺寸 %s" % (info["path"], info["size"]))
    print("水平网格线 y: %s" % info["h_lines"])
    print("垂直网格线 x: %s" % info["v_lines"])
    print("行高: %s   列宽: %s" % (info["row_height"], info["col_width"]))
    print("行中心 y (前12): %s" % info["row_centers"][:12])
    print("列中心 x (前6): %s" % info["col_centers"][:6])
    return 0


if __name__ == "__main__":
    sys.exit(main())
