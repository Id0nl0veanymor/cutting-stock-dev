# 基准测试与金标准对拍

本目录用于**用真实数据验证实现**，并与原程序 `Project1.exe` 逐行对拍。

## 一、数据从哪来、怎么给我

**推荐方式（最省事）**：直接填 `测试数据.xlsx`，然后运行对拍命令。
你在 Excel 里填好 → 保存 → 跑两条命令即可，全程不需要手写任何期望值。

也可以用纯 CSV（便于入库 / CI）：`cases.csv` + `demands.csv`，列名与 xlsx 完全一致。

### 表结构

`测试数据.xlsx` 有 4 张表：

| 工作表 | 用途 |
|---|---|
| **说明** | 填表指引 |
| **用例清单** | 一行一个测试用例：原料规格、锯缝、模式 |
| **需求明细** | 长表，一行一种零件：`case_id, length, demand` |
| **列说明** | 每个列的中文含义、必填性、示例 |

### 列速查

**用例清单**：`case_id`（唯一标识）、`mode`（`fixed`/`variable`）、`kerf`（锯缝 mm）、
`stock_lengths`（原料长度，逗号分隔，最多 4 种）、`max_bars`（各原料的「需要根数」上限，留空=不限）、
`var_min`/`var_max`/`var_step`/`var_slots`（可变模式参数）、`expected_total`（可选，已知总长）、`notes`

**需求明细**：`case_id`、`length`（零件长度 mm）、`demand`（根数）

> 长度单位一律 mm，内部不换算。需求明细里的 `case_id` 必须与用例清单对得上。

## 二、怎么跑

```bash
# 1) 跑本实现，看结果与耗时
python tools/bench_run.py

# 2) 驱动原程序抓金标准（需要 F:\desk\Project1.exe 存在）
python tools/gold_capture.py --all

# 3) 逐行对拍：本实现 vs 原程序
python tools/compare_gold.py
```

`compare_gold.py` 比对四个维度：总原料长度、原料汇总、切割清单、切割要求。
任一维度不符即判 FAIL 并打印具体差异行。

### 其他命令

```bash
python tools/bench_run.py --case demo1        # 只跑一个用例
python tools/bench_run.py --write-baseline    # 用本实现结果回写 expected_total
python tools/gold_capture.py --case demo1 --show   # 打印原程序完整报表
python tools/compare_gold.py --case demo1
```

## 三、原程序自动化的实现要点

原程序是 Delphi 7 GUI 自动化，踩过的坑都记在 `tools/gold_capture.py` 里：

- **控件树可用 win32 后端拿到**（窗口标题「切割优化由贝恩德迪策尔提供 版本2010」）；
  UIA 后端不暴露 TStringGrid 单元格（Table 数量为 0）。
- **TStringGrid 不支持剪贴板**（已核实 `Unit1.pas` 无 Clipboard 调用），
  唯一可行的写入方式是「点进单元格 → Ctrl+A → 键入 → Enter」。
- **网格几何靠图像分析反推**（`tools/grid_geom.py`）：行高 26px、列宽 66px；
  需求表 Feld 可见 2 列，原料表 RohFeld 可见 4 列。
- **原程序的「清空」按钮不清需求表**（只清切割清单与原料根数），
  所以需求表必须逐格清空。
- **每个用例必须用全新进程**：原程序的状态（切割清单、页签、case 查重集、
  需求表残留）跨用例不会自动复位，同进程连跑第二个用例会被残留数据污染 ——
  实测会导致金标准出现假的「总长不符」。

## 四、结果产物

| 文件 | 内容 |
|---|---|
| `results/gold.json` | 原程序报表（金标准），含原文与规范化形式 |
| `results/compare.json` | 对拍明细（通过/失败 + 差异行） |
| `results/<时间戳>.json` | 每次运行的机读结果 |
| `results/latest.json` | 最新一次运行结果 |
