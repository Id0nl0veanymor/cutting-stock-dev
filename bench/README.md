# 基准与样本数据

本目录存放**基准测试与参考样本**，覆盖三种使用方式：
内核填表基准（`bench_run`）、Excel 加载项端到端演示、各模式参考样本。

## 一、目录内容

| 文件 | 用途 |
|---|---|
| `测试数据.xlsx` | **内核基准填表入口**：4 张表（说明/用例清单/需求明细/列说明），填好直接跑 |
| `端到端演示.xlsx` | **Excel 加载项端到端验收输入**（`tools/test_addin.ps1` G0 断言依赖）：断货剔除/行级覆盖/新型材登记/缺米重五场景 |
| `规格选型演示.xlsx` | 规格选型模式验收输入（见 `docs/真机测试指南.md`） |
| `可变模式样本数据.xlsx` | **可变模式参考样本**（4 组 / 34 行真实订单结构），配合主 README §1.4 使用；预期 4 组全部成功、方管组利用率约 95% |
| `results/`（不入库） | `bench_run` 每次运行的机读结果（时间戳 json + `latest.json`），已被 .gitignore 排除 |

## 二、怎么跑内核基准

```bash
# 跑全部用例，看结果与耗时
python tools/bench_run.py

# 只跑一个用例
python tools/bench_run.py --case demo1

# 用本实现结果回写 expected_total 基线
python tools/bench_run.py --write-baseline
```

`测试数据.xlsx` 填表要点：

- **用例清单**：`case_id`（唯一）、`mode`（`fixed`/`variable`）、`kerf`（锯缝 mm）、
  `stock_lengths`（固定模式原料，逗号分隔 ≤4 种）、`max_bars`（各原料根数上限，留空=不限）、
  `var_min`/`var_max`/`var_step`/`var_slots`（可变模式参数）、`expected_total`（可选已知总长）；
- **需求明细**：`case_id`、`length`（mm）、`demand`（根数）；`case_id` 必须与用例清单对应；
- 长度单位一律 mm。

## 三、Excel 加载项演示

`端到端演示.xlsx` 主要供自动化验收；人工体验建议直接用 Ribbon「新建模板」
建七列「型材需求」表填数（或复制 `可变模式样本数据.xlsx` 的「型材汇总」数据），
操作步骤见主 [README](../README.md) §1。

## 四、历史说明

- 原程序金标准对拍（`gold_capture`/`compare_gold`）随 REA 工具链于 2026-12-05 移除，
  逆向期截图/对拍 json/临时脚本已移出仓库（本地归档留存）；
- 算法与原程序两个官方例子的逐行对拍结论保留在 `cutting_stock.py --demo 1/2`
  的黄金断言与 `tests/test_cutting_stock.py` 中，可持续回归。
