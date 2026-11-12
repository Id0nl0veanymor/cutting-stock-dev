# 架构设计：A 内核收口 + B Excel 壳

> 架构师：Bob（Gao）｜ 2026-11-12 ｜ 上游：《二创任务规划与交接.md》C 契约 v1 + §5.1 进度/停止复盘规格
> 本文档是 A/B 两个实现会话的**直接施工依据**，函数签名与协议格式照抄即可。
> 铁律：`cutting_stock.py` **零改动**；一切新能力放编排层/外围；输出不得出现「新增」标记。

---

## 1. 实现方案与框架选型

### 1.1 核心矛盾与解法（先读）

**矛盾**：§5.1 要求"停止标志在每层枚举循环检查"，但内核 `solve_fixed/solve_variable` 已冻结，内部循环无法插桩。

**解法（三层收口）**：

1. **外层（组循环）**：编排层 `solve_multi` 的逐组循环——每组开始前检查停止标志（对应原程序案例层 @0x46EF8C/0x46EFB5）。
2. **中层（case/元组循环）**：新增 `solve_progress.py`，**在编排层复刻内核的外层枚举脚手架**——固定模式复刻 15-case 循环（逐 case 调内核公开函数 `solve_subset`），可变模式复刻 sub_46de70 的元组四重循环（逐元组调内核 `solve_fixed`，含查重/去重/粗细步长）。每完成一个迭代单元：检查停止标志 + 发一条进度（对应 @0x46ECB6 四层与 @0x46F285/@0x46F8D0，粒度忠实为"外层迭代单元"）。**内核文件不动，只 import 其公开函数**。
3. **内层（单根棒内 DFS 枚举）**：冻结不可插桩。由**进程级 kill 覆盖**——子进程被杀时整棵枚举树瞬间消失，观测行为与"任何一层发现停止位即整树收缩退出"一致（甚至更快）。

**等价性风险控制**：stepwise 复刻脚手架与内核原版结果**必须逐字段相等**，用黄金等价测试锁死（§7）。

### 1.2 框架/库选型

| 通道 | 选型 | 理由 |
|---|---|---|
| A | 纯标准库 + 既有 openpyxl | 零新依赖；argparse/json/signal 全覆盖需求 |
| A 打包 | **PyInstaller --onefile --console** | 单 exe 便于 VBA `Shell` 调用与分发；console 保留 stdout 协议通道 |
| B | VBA（无任何外部运行时） | 用户环境 win32 Excel；模块化 .bas 文件直接导入 |
| B JSON 解析 | **JsonConverter.bas**（VBA-JSON，MIT，单文件，纯 VBA） | 64 位 Excel 可用（ScriptControl 已废）；免注册 |
| B 进程控制 | WMI `Win32_Process.Create`（拿 PID）+ `taskkill /PID n /F` | 免 Declare API 声明，64 位安全 |

架构模式：**CLI 子进程 = 计算引擎，Excel = 胖客户端**。数据流单向：Excel 取数 → 临时输入 xlsx（§4 契约）→ exe → JSON → Excel 写回三 sheet。

---

## 2. 进度/停止机制载体决策（✅ 已定，回填交接文档 §5.1）

**决策：「子进程 + 协议行 stdout/进度文件 + kill」**，不用工作线程。理由：

1. **B 壳调用方式就是"调 exe"**：PyInstaller 产出的 exe 本来就是独立进程，VBA 与它天然是父子进程关系；线程方案反而要求 VBA 进程内跑 Python（pyembed/COM 服务），复杂度暴涨且与打包目标冲突。
2. **停止语义最忠实**：Delphi 原程序的停止按钮 = 置全局标志 + 循环层检查。子进程方案中，停止按钮 = `taskkill`，OS 层面**同时**作用于所有枚举层级（包括冻结内核的 DFS 内层）——语义上等价于"任何一层发现停止位整树收缩退出"，且不受"内核不可插桩"限制。原程序没有"优雅取消保留半成品"行为（停止后当次结果不完整即弃），kill 与之一致。
3. **进度通道双sink**：协议行同时写 stdout（A 通道测试/调试）与 `--progress-file` 边车文件（B 通道轮询）。VBA 侧用 `DoEvents + Sleep 200ms` 轮询进度文件——这正是 Delphi `TApplication.ProcessMessages`（@0x46E866/@0x46F8CB）的等价物，机制同构。
4. **崩溃隔离**：求解崩溃不拖垮 Excel；退出码可判别错误类型。

**停止按钮行为链（B 壳）**：点击停止 → `modRunner.StopOptimize(pid)`（taskkill）→ 轮询发现进程退出且无 `@DONE` → 界面提示"已取消"，**不写回任何 sheet**（对齐原程序：停止即弃当前计算）。

**优雅停止（A 通道测试用）**：`entry_exe.py` 安装 SIGTERM/SIGINT 处理器 → 置 `StopFlag` → stepwise 求解器在中层迭代单元边界退出 → 发 `@DONE {"status":"stopped"}` → 退出码 3。用于单测验证"逐层检查"语义，不改变 kill 主路径。

---

## 3. A 通道模块设计

### 3.1 CLI 契约（文件进 / JSON 出）

```
切割优化V2010二创.exe <input.xlsx|csv> --mode spec --kerf 5 --remnant 500
    --out result.json --progress-file prog.txt
    [--specs 规格库.csv] [--stock 6000 4800] [--maxbars ...]
    [--min 4000 --max 7000 --step 500 --slots 4]
```

- 既有参数**全部保留不变**（向后兼容，51 项测试不动）；`--out *.json` 时进入**协议模式**。
- 协议模式下：stdout **只**输出协议行；人类可读报表改走 stderr；`--progress-file` 指定后同一协议行追加写入该文件（UTF-8，无缓冲——`entry_exe.py` 里 `sys.stdout.reconfigure(line_buffering=True)`）。
- 无 `--out` 或 `--out` 为 .txt/.xlsx 时：行为与现状完全一致。

### 3.2 stdout 协议行格式（冻结）

每行 = `@` + 大写记号 + 空格 + JSON（`@WARN`/`@FAIL` 后为裸字符串）。顺序保证：

```
@META {"version":"1.0","mode":"spec","groups":7,"total_units":123}
@WARN 断货规格 7000 已从选型剔除
@PROGRESS {"group":2,"group_total":7,"done":12,"total":48,"percent":25.0}
@GROUP {"index":2,"name":"立柱","status":"ok"}          ← 每组结束时一条（status: ok|fail|stopped）
@EARLY_STOP {"group":3,"reason":"zero_waste"}           ← 可变模式零浪费自动早停时
@RESULT {...完整 JSON 契约（§3.3）...}                   ← 必为最后一行数据（成功时）
@DONE {"status":"ok"}                                    ← 收尾行；status ∈ ok|stopped|error
```

- `percent` = 已完成迭代单元 / 预计算总量 ×100（忠实 §5.1 进度口径，粒度 = case/元组级）。
- `total_units` = 全部组的预计算迭代单元之和（固定/spec：通过守卫的 case 数；可变：通过查重的元组数，干跑预计算）。
- 失败（输入错误/求解错误）：stderr 打 `[错误] ...`，stdout 发 `@DONE {"status":"error","message":"..."}`，退出码 2；**不发 @RESULT**。
- 用户停止（SIGTERM 优雅路径）：`@DONE {"status":"stopped"}`，退出码 3；被 kill：无 @DONE，退出码 -9/1。

### 3.3 JSON 输出 schema（冻结，B 壳按此写回）

```jsonc
{
  "version": "1.0",
  "config": { "mode":"spec", "kerf":5, "remnant_threshold":500,
              "min_len":4000, "max_len":7000, "step":500, "slots":4,
              "stock_lengths":null, "max_bars":null },
  "warnings": ["规格 120x120 3.0：断货规格 [7000] 已从选型剔除"],
  "groups": [{
      "index":1, "name":"立柱", "number":"LC-01", "color":"黑色",
      "spec":"120x120 3.0",                       // ← A③ 补：spec 模式必填，其他模式为 ""
      "stock_candidates":[7000,6000,4800],        // ← A③ 补：解析出的候选来料（降序）
      "demand":{"5800":2,"920":1},                // 长度->件数（字符串键，JSON 约束）
      "error":null,                               // 失败组：非 null 字符串（含分模式提示）
      "used_lengths":[6000,4800],
      "total_bars":12, "material_total":72000, "demand_total":67240,
      "utilization":0.934,                        // 小数，非百分号文本
      "bars":[{"text":"5800[90/90]×1  920[45/45]×2","bar_len":6000,"times":4,
               "waste":180, "waste_tag":"余料",   // 余料|废料|""（≥remnant_threshold 为余料）
               "keys":[[5800,"90/90",1],[920,"45/45",2]]}]   // [长度, 角度, 件数]
  }],
  "summary": {
      "groups":7, "ok":6, "failed":1,
      "material_total":430000, "demand_total_ok":401000,
      "utilization":0.9326,                       // 仅计成功组（§3 口径）
      "stock_summary":[                           // ← 提料单数据源：按 (spec,来料长度) 汇总
          {"spec":"120x120 3.0","bar_len":6000,"bars":8,"piece_len_total":46440},
          {"spec":"120x120 2.0","bar_len":4800,"bars":3,"piece_len_total":13100}],
      "failed_groups":[{"index":4,"name":"横梁","reason":"候选来料全断货…"}]
  }
}
```

约束：**任何字段值不得含「新增」二字**（既有测试守护口径延伸到 JSON）；`utilization` 用小数，B 壳负责格式化为百分号；`stock_summary.piece_len_total` = 该规格该棒长下切出件长合计（供 B 提料单交叉校验）。

### 3.4 新增模块 `solve_progress.py`（签名定稿）

```python
# -*- coding: utf-8 -*-
"""步进求解脚手架：在编排层复刻内核外层枚举循环，提供进度/停止钩子。
不 import 任何内核私有函数，只使用 cutting_stock 公开 API。"""

class StopFlag:
    """对应原程序 gvar_00476C18 的全局停止标志（1 字节语义）。"""
    def __init__(self) -> None: ...
    def set(self) -> None: ...            # ButtonstopClick @0x471F34 的 flag:=1
    def reset(self) -> None: ...          # 每次计算开始清 0（@0x46EF1B/@0x46F097）
    @property
    def stopped(self) -> bool: ...

ProgressCb = Callable[[dict], None]       # 收到协议 dict（@PROGRESS 同构）
StopCheck = Callable[[], bool]            # 返回 True = 要求停止

def precompute_fixed_total(pieces, stock_lengths) -> int:
    """干跑 15-case 顺序（与 solve_fixed 的 idx_sets + max(sub_ls) 守卫一致），
    返回将实际求解的 case 数 → 进度 Max（对应 gvar_00476C28 预计算总量）。"""

def precompute_variable_total(pieces, min_len, max_len, step, slots) -> int:
    """干跑 sub_46de70 元组枚举（含重复长度拒绝 + 排序键查重，与内核完全同序），
    返回将实际评估的元组数。O(枚举) 无求解成本。"""

def solve_fixed_stepwise(pieces, stock_lengths, max_bars, kerf, *,
                         flag: StopFlag, on_progress: ProgressCb | None = None,
                         on_unit_done: StopCheck | None = None,
                        ) -> tuple[CaseResult | None, str | None]:
    """逐 case 复刻 solve_fixed 外层（import solve_subset 求解单 case）。
    每个 case 完成：on_unit_done() 检查停止（True→整体返回 (None,"user")）；
    on_progress({"done":i,"total":pre...})。case 顺序/守卫/去重/取 min 与
    solve_fixed 严格一致（黄金等价测试锁死）。返回 (result, stop_reason)。"""

def solve_variable_stepwise(pieces, min_len, max_len, step, kerf, slots, *,
                            flag: StopFlag, on_progress=None, on_unit_done=None,
                           ) -> tuple[CaseResult | None, list[int], str | None]:
    """逐元组复刻 sub_46de70 外层四重循环（粗细步长、查重、重复拒绝）。
    每元组调内核 solve_fixed(case_seen 跨元组持久)。total==total_demand 时
    返回早停 (res, ls, "zero_waste")（对应 @0x46ECA1/@0046ec9e 自动早停）。"""
```

### 3.5 新增模块 `entry_exe.py`（PyInstaller 入口薄壳）

```python
def main() -> int:
    signal.signal(signal.SIGTERM, _handler)   # _handler: STOP_FLAG.set()
    signal.signal(signal.SIGINT, _handler)
    sys.stdout.reconfigure(line_buffering=True, encoding="utf-8")
    return multi_profile.main()               # multi_profile 侧感知 --out *.json 进入协议模式
# 退出码：0 成功 / 2 输入或求解错误 / 3 用户停止 / 其他异常统一 2 并 @DONE error
```

### 3.6 `multi_profile.py` 最小改动点清单（编排层，逐条）

| # | 改动 | 位置 | 内容 |
|---|---|---|---|
| M1 | main() 拆分 | main() | 抽出 `run_pipeline(args) -> dict`（读入→选型→solve_multi→组装 payload）与 `emit_protocol(...)`；main 只做 argparse + 分派。**默认行为零变化** |
| M2 | JSON 增强 | `--out *.json` 分支 | 按 §3.3 schema 补 `spec`/`stock_candidates`/`demand_total`/`waste_tag`/`warnings`/`summary.stock_summary`/`summary.failed_groups`/`version` |
| M3 | 协议模式 | `--out *.json` 时 | stdout 切协议行；报表转 stderr；`--progress-file` 双写；`@META/@PROGRESS/@GROUP/@DONE` 发射 |
| M4 | 组循环接 stepwise | solve_multi / run_pipeline | spec/fixed 组内改调 `solve_fixed_stepwise`，variable 组调 `solve_variable_stepwise`；flag=模块级 `StopFlag`（每次 run_pipeline 入口 reset，忠实 @0x46EF1B） |
| M5 | CLI 参数 | argparse | 增 `--progress-file`（其余不动；不增时间预算类参数） |
| M6 | 早停转发 | run_pipeline | 可变模式早停时发 `@EARLY_STOP`（内核零浪费语义已内置于 stepwise） |

不动的：read_input / write_excel / format_multi_report / group_rows / expand_bars / solve_group（solve_group 保留供既有测试，run_pipeline 内部改走 stepwise 但结果必须与 solve_group 相等——等价测试覆盖）。

---

## 4. B 通道模块设计（Excel VBA 壳）

### 4.1 模块结构与职责

| 模块文件 | 职责 | 关键过程 |
|---|---|---|
| `vba/modConfig.bas` | 常量与路径 | `EXE_PATH`（默认同工作簿目录 `\切割优化V2010二创.exe`）、`KERF_DEFAULT=5`、`REMNANT_DEFAULT=500`、`POLL_MS=200`、`MODE_DEFAULT="spec"` |
| `vba/JsonConverter.bas` | JSON 解析 | 第三方 VBA-JSON（MIT），`ParseJson`/`ConvertToJson`，原样引入不改 |
| `vba/modRunner.bas` | 进程生命周期 | 见 4.2 |
| `vba/modData.bas` | 取数/写回 | 见 4.3 |
| `vba/modLayout.bas` | 三 sheet 排版 | 见 4.4 |
| `vba/导入说明.md` | 交付物 | 导入步骤、使用说明、**手工验收清单**（§7.3） |

工作簿约定 sheet：`型材汇总`（输入，前 6 列兼容 VBA 契约 + 型材规格/来料规格列）、`规格库`（可选）、`米重表`（可选：列 = 型材规格｜米重 kg/m）、`优化方案`/`提料单`/`汇总与告警`（输出）。`modData` 生成**临时输入 xlsx**（%TEMP% 下，含 型材汇总数据行 + 规格库副本 + 米重表副本），严格按 §4 C 契约列名写。

### 4.2 `modRunner.bas`（调 exe + 进度 + 停止）

```vb
Public gPid As Long          ' 当前子进程 PID，0=空闲

Function RunOptimize(inputPath As String, outJsonPath As String,
                     progressPath As String) As Boolean
    ' 1) WMI: Set p = GetObject("winmgmts:").Get("Win32_Process").Create( _
    '      """" & EXE_PATH & """ """ & inputPath & """ --mode spec --kerf 5 " & _
    '      "--out """ & outJsonPath & """ --progress-file """ & progressPath & """", workdir, null, gPid)
    ' 2) 删旧 progress/out 文件；RunOptimize = (p = 0)

Sub PollAndPump()             ' 由用户表单/按钮循环调用（ProcessMessages 等价物）
    ' 读 progressPath 自上次偏移到 EOF，逐行解析：
    '   @PROGRESS → 更新状态栏/进度条 Application.StatusBar = "组 x/y  25.0%"
    '   @WARN     → 收集到全局告警列表
    '   @DONE     → 置 gFinished
    ' DoEvents + Sleep(POLL_MS)（Sleep 声明 WinAPI kernel32，64 位 PtrSafe）

Sub StopOptimize()            ' 停止按钮：忠实 @0x471F34 一句置位即返回的风格
    ' Shell "taskkill /PID " & gPid & " /F", vbHide: gPid = 0
    ' 轮询循环随后发现进程消失且无 @DONE → 提示"已取消"，不写回

Function WaitFinish(timeoutSec As Long) As Long   ' 0=ok(@DONE ok) 1=stopped 2=error 3=超时
```

### 4.3 `modData.bas`（取数 / 写回）

```vb
Function ExportInput(tmpDir As String) As String
    ' 从「型材汇总」读 A2 起数据行 → 写临时 xlsx：sheet「型材汇总」(列名用 C 契约别名
    '   型材编号/型材名称/型材规格/切割长度/型材数量/切割角度/型材颜色/来料规格)；
    '   sheet「规格库」原样复制（无则不建）；sheet「米重表」原样复制（无则不建）。
    ' 返回 "" 或错误描述。空需求/数量非正整数 → 拒绝并 MsgBox。

Function WriteBack(jsonText As String) As String
    ' ParseJson → 三 sheet 全量重建（每次覆盖写入，不加「新增」列）：
    '   优化方案 ← groups[]（modLayout.LayoutPlanSheet 负责版式）
    '   提料单   ← summary.stock_summary + 米重表 VLOOKUP（见 4.5）
    '   汇总与告警 ← summary + warnings + failed_groups
    ' 返回 "" 或错误描述。
```

### 4.4 `modLayout.bas`（排版移植要点，逐条对应模块15）

**优化方案**（移植 `优化单排版` + XCYH 收尾，口径改账实相符）：
- UsedRange 边框 `LineStyle=1`、全表 Bold 12 号楷体居中；列宽 A=12 B=30 C=30 D=25 E..G=6 H=9（模块15:474-483 + 439-442）。
- `[A1]="优化下料表"`，A1:H1 合并、RowHeight 30、20 号、居中；`[A2]="项目名称:"`（B2:C2 合并，读工作簿 B2）、`[D2]="项目编号:"`（E2:H2 合并，读 F2）、16 号。
- 每组块：`型材名称:｜编号:｜颜色:｜锯缝: 5` → `需求明细: [长X数量]…` → 表头 `序号/下料方案/长度/数量/余料/利用率`（B:D 合并同 VBA）→ 方案行（行高 75 仅当该组有图位，模块15:503-510；本版无图片导入则统一 22）→ 合计行 `支数合计/总原料/组利用率`。
- 页面设置：`PrintTitleRows="$1:$2"`、页脚 `"第 &P 页，共 &N 页"`、分页预览 Zoom 65。**利用率字段**：用 JSON 的真实 `组利用率`（需求总长÷原料总长），不复刻 VBA `+50/-0.5` 虚高口径（模块2:234/242 明确不移植）。

**提料单**（移植 `XCTL` + `型材提料签名栏目`，见 4.5 口径）：标题 `[A1]="型材备料单"`（25 号，A1:K1 合并，RowHeight 30）；楷体 12 号加粗居中边框；列宽 A=4 B=20 C=20 D=15 E/F/G=10；A2 行 `项目名称：` `项目编号：`；数据区 + 合计行（F/G/H/K 列 SUM，E 列"合计"，I 列"支"）；签名栏目行 `设计:/校对:/审核:/仓库:/采购:/领料:`（两两合并，RowHeight 30）；横向打印。

**汇总与告警**（新增 sheet，无 VBA 原型，风格对齐）：区块 ①各组利用率表（组名/编号/颜色/支数/总原料/组利用率）；②失败组及原因（JSON failed_groups，含分模式提示）；③告警列表（warnings 原文，含断货剔除告警）；④总利用率。**全部内容不得出现「新增」**。

### 4.5 提料单米重/总重计算口径（VBA XCTL 源码核对结论）

**VBA 原口径**（模块15:551-606）：
- `J列米重 = VLOOKUP(型材编号, 型材汇总!A:I, 9)` —— 米重按**型材编号**查挂在「型材汇总」第 9 列「型材米重」的表（模块15:536 处 `[J1]="型材米重"`）。
- `H采购数量 = ROUNDUP(G备料数量)`；`K总重 = 件长(E)/1000 × 采购数量(H) × 米重(J)`（模块15:585/589 公式逐项核对：K 列 RC[-6]=E、RC[-3]=H、RC[-1]=J）。
- **判定**：K 公式把"每件件长 × 成品支数"当用料重计——把整根来料上的多件误当作一件长×根数，属 VBA 记账口径缺陷（与 `+50/-0.5` 同类），**不移植**。

**本实现口径**（账实相符，对齐 §3 决裂原则）：
- 提料单按 `(型材规格, 来料长度)` 聚合，一行 = `summary.stock_summary` 一项；列：序号｜型材规格｜来料长度｜根数｜单位(支)｜米重｜总重。
- **米重** = 按**型材规格**查「米重表」sheet（列：型材规格｜米重 kg/m；B 壳侧 VLOOKUP 等价实现，读到内存字典）。米重表缺失/规格未登记 → 米重与总重留空 + 汇总与告警 sheet 记一条告警"型材规格 X 缺米重，总重未计"。
- **总重(kg) = 来料长度/1000 × 根数 × 米重**（整支来料实重，采购口径）。
- 合计行 SUM 根数与总重；`stock_summary.piece_len_total` 用于校验行（需求净重 = Σ件长×件数×米重，可作备注列，暂不单列）。
- 默认决策（待明确不阻塞）：米重表 sheet 名 `米重表`；单位 kg/m 保留 2 位小数。

### 4.6 PyInstaller 打包规格

```
tools/build_exe.bat:
  pyinstaller --onefile --console --clean ^
    --name 切割优化V2010二创 ^
    --hidden-import openpyxl --hidden-import et_xmlfile ^
    entry_exe.py
  rem 产物 dist/切割优化V2010二创.exe → 复制到工作簿同目录（modConfig.EXE_PATH）
```

- 入口 `entry_exe.py`；`--onefile` 单文件分发；`--console` 保留 stdout 协议与崩溃栈。
- 隐藏依赖：openpyxl + et_xmlfile（openpyxl 动态导入偶发漏收，显式声明）。
- 不带 icon/--key/UPX（保持简单）；Python 3.10+ 运行时随包。
- 验收：exe 在**无 Python 环境的干净目录**对 `bench/规格选型演示.xlsx` 跑通，@RESULT 可被 JsonConverter 解析。

---

## 5. 文件列表（相对 F:/cutting_stock_dev）

**新增**：

| 路径 | 说明 |
|---|---|
| `solve_progress.py` | 步进求解脚手架（StopFlag/stepwise/预计算总量） |
| `entry_exe.py` | PyInstaller 入口薄壳（信号→停止标志，行缓冲 stdout） |
| `tests/test_progress_stepwise.py` | stepwise 等价性 + 停止/早停 + 预计算总量测试 |
| `tests/test_json_contract.py` | JSON schema 契约测试（含无「新增」、失败组字段） |
| `vba/modConfig.bas` `vba/modRunner.bas` `vba/modData.bas` `vba/modLayout.bas` | VBA 壳四模块 |
| `vba/JsonConverter.bas` | VBA-JSON（MIT，原样引入） |
| `vba/导入说明.md` | 安装/使用说明 + 手工验收清单 |
| `tools/build_exe.bat` | PyInstaller 打包脚本 |
| `bench/端到端演示.xlsx` | B 联调输入工作簿（含规格库/米重表示例） |
| `docs/架构设计_A内核收口_BExcel壳.md`（本文） | 设计文档 |
| `docs/sequence-diagram.mermaid` `docs/class-diagram.mermaid` | 图（同文档内嵌） |

**修改**：

| 路径 | 改动 |
|---|---|
| `multi_profile.py` | M1–M6（§3.6）：main 拆分、JSON 增强、协议模式、stepwise 接入、`--progress-file` |
| `二创任务规划与交接.md` | §5.1 回填载体决策一节（A 会话实施时执行，非本设计会话） |

**冻结不动**：`cutting_stock.py`、`spec_library.py`、`tests/` 既有 3 文件、`reference/`。

---

## 6. 任务列表（依赖有序，A/B 两路并行）

| ID | 任务 | Source Files | 依赖 | 优先级 | 并行性 |
|---|---|---|---|---|---|
| **T01** | A·协议与步进求解基础设施：StopFlag、solve_fixed/variable_stepwise（含预计算干跑）、entry_exe.py、build_exe.bat、stepwise 等价性/停止/早停测试 | `solve_progress.py` `entry_exe.py` `tools/build_exe.bat` `tests/test_progress_stepwise.py` | — | P0 | A 路起点 |
| **T02** | A·CLI 收口与 JSON 契约：multi_profile M1–M6、协议发射、`--progress-file`、JSON 契约测试、契约文档固化 | `multi_profile.py` `tests/test_json_contract.py` | T01 | P0 | 依赖 T01 |
| **T03** | B·VBA 壳核心：modConfig/modRunner（WMI 启动/轮询 DoEvents/taskkill 停止）/modData（临时输入 xlsx + JSON 写回骨架）+ JsonConverter 引入 | `vba/modConfig.bas` `vba/modRunner.bas` `vba/modData.bas` `vba/JsonConverter.bas` | —（契约以本文 §3 为准） | P0 | **与 T01/T02 并行** |
| **T04** | B·三 sheet 排版与提料单：modLayout（优化方案=模块15 移植；提料单=XCTL 口径移植+签名栏目；汇总与告警）+ 导入说明与验收清单 | `vba/modLayout.bas` `vba/导入说明.md` | T03 | P1 | 依赖 T03 |
| **T05** | 打包与端到端联调：exe 打包验收（干净环境）、bench/端到端演示.xlsx、VBA 手工验收清单执行、全量回归（51+新增全绿）、交接文档 §5.1 回填 | `dist/切割优化V2010二创.exe` `bench/端到端演示.xlsx` | T02+T04 | P1 | 汇合点 |

```mermaid
graph TD
    T01[T01 A·协议与步进求解] --> T02[T02 A·CLI收口与JSON契约]
    T03[T03 B·VBA壳核心] --> T04[T04 B·三sheet排版与提料单]
    T02 --> T05[T05 打包与端到端联调]
    T04 --> T05
```

---

## 7. 测试策略

### 7.1 A 通道（单测，进 tests/，全部可自动化）

1. **黄金等价**（最高优先）：随机 + bench 输入上，`solve_fixed_stepwise ≡ solve_fixed`、`solve_variable_stepwise ≡ solve_variable`（patterns/total/used_lengths 逐字段相等）——守护"复刻脚手架不失真"。
2. **预计算总量**：`precompute_*_total` 与 stepwise 实际迭代单元数相等；进度 percent 单调、终值 100。
3. **停止语义**：on_unit_done 在第 k 个单元置 StopFlag → 返回 `(None,"user")`；逐组循环在组边界停止；SIGTERM 优雅路径 → `@DONE stopped` 退出码 3。
4. **自动早停**：构造零浪费用例 → `@EARLY_STOP reason=zero_waste`（忠实 @0x46ECA1）。
5. **协议格式**：行首 `@` 记号白名单、@RESULT 为最后数据行且可 json.loads、@META.total_units>0。
6. **JSON 契约**：schema 必备键齐全（spec/stock_candidates/summary.stock_summary/failed_groups）；全文无「新增」子串（含嵌套）；失败组 error 非空且含分模式提示；utilization 为小数。
7. **向后兼容**：既有 51 项不动全绿；`--out xlsx/txt/无` 行为回归；`--progress-file` 缺省不产生文件。
8. **进度文件**：追加写、UTF-8、VBA 可按行读（尾部无半行）。

### 7.2 B 通道（无法自动化——静态审查 + 手工验收）

**静态审查清单**（代码评审逐条过）：64 位兼容（所有 Declare 带 PtrSafe、LongPtr）；无 Select/Activate 依赖泄漏（ModLayout 例外允许，VBA 排版惯例）；错误处理 On Error 收口；JsonConverter 未改动。

### 7.3 B 手工验收清单（写入 `vba/导入说明.md`，工程师执行并打勾）

1. 干净 Excel 导入 5 个 .bas → 工具栏/按钮触发"一键优化"跑通 `bench/端到端演示.xlsx`。
2. 优化方案 sheet 与模块15 排版逐项比对：列宽/合并/标题行/页脚/分页预览；利用率 = JSON 值（非 +50 虚高）。
3. 提料单：抽 3 行手算 来料长/1000×根数×米重 = 总重；缺米重规格留空且告警出现；合计行正确；签名栏目齐全。
4. 汇总与告警：失败组原因、断货告警、总利用率与 JSON 一致；**全簿搜索「新增」= 0 处**。
5. 停止按钮：大输入运行中点击 → 进程消失、状态栏"已取消"、三 sheet 未被写坏（重跑可恢复）。
6. exe 缺失/路径错 → 友好提示不崩溃；损坏 JSON → 错误提示。
7. 打印预览：提料单横向、优化方案标题行重复出现。

---

## 8. 待明确事项（均给默认决策，不阻塞）

| 事项 | 默认决策 |
|---|---|
| 米重表来源 | 输入工作簿「米重表」sheet（型材规格｜米重 kg/m）；缺省则总重留空+告警 |
| exe 命名/位置 | `切割优化V2010二创.exe`，与工作簿同目录；modConfig.EXE_PATH 常量可改 |
| B 壳暴露哪些模式 | 参数区下拉 spec/fixed/variable，默认 spec（variable 参数填 min/max/step） |
| JSON 是否含时间戳 | 不含（保持确定性，利于测试 diff） |
| VBA 最低版本 | Excel 2010+（64/32 位均支持，JsonConverter 纯 VBA） |
| 提料单是否单列"需求净重" | 暂不单列，`piece_len_total` 入 JSON 备查 |
| 同组多规格冲突 | 沿用现行为：取首现值并告警（multi_profile 已实现） |

---

## 9. 类图与时序图

```mermaid
classDiagram
    class StopFlag {
        -int _v
        +set() void
        +reset() void
        +stopped bool
    }
    class SolveProgress {
        +precompute_fixed_total(pieces, stock) int
        +precompute_variable_total(pieces, min, max, step, slots) int
        +solve_fixed_stepwise(pieces, stock, maxbars, kerf, flag, on_progress, on_unit_done) Tuple~CaseResult,str~
        +solve_variable_stepwise(pieces, min, max, step, kerf, slots, flag) Tuple~CaseResult,List,str~
    }
    class MultiProfile {
        +run_pipeline(args) dict
        +emit_protocol(payload) void
        +read_input(path) Tuple
        +solve_multi(rows, cfg, group_stock) List~GroupResult~
        +write_excel(results, cfg, path) void
    }
    class GroupResult {
        +GroupResult group
        +CaseResult res
        +List~PlanBar~ bars
        +str error
        +total_bars int
        +material_total int
        +utilization float
    }
    class ModRunner_VBA {
        +RunOptimize(input, out, prog) Boolean
        +PollAndPump() void
        +StopOptimize() void
        +WaitFinish(timeout) Long
    }
    class ModData_VBA {
        +ExportInput(tmpDir) String
        +WriteBack(jsonText) String
    }
    class ModLayout_VBA {
        +LayoutPlanSheet(ws) void
        +LayoutPickupSheet(ws) void
        +LayoutSummarySheet(ws) void
    }
    MultiProfile --> SolveProgress : uses
    MultiProfile --> GroupResult : produces
    SolveProgress --> StopFlag : checks each unit
    ModRunner_VBA --> MultiProfile : spawns exe subprocess
    ModData_VBA --> ModRunner_VBA : consumes @RESULT JSON
    ModData_VBA --> ModLayout_VBA : delegates layout
```

```mermaid
sequenceDiagram
    participant V as Excel VBA(型材汇总)
    participant R as modRunner
    participant E as entry_exe.exe(子进程)
    participant M as multi_profile.run_pipeline
    participant S as solve_progress.stepwise
    participant K as cutting_stock(冻结)

    V->>R: 一键优化按钮
    R->>R: ExportInput 临时xlsx(契约格式)
    R->>E: WMI Create(exe input --out r.json --progress-file p.txt)
    E->>M: main()
    M->>M: reset StopFlag(@0x46EF1B语义)
    M->>S: solve_variable_stepwise(组1,...)
    loop 每个元组(case/元组级, 对应@0x46ECB6..)
        S->>K: solve_fixed(case_seen持久)
        K-->>S: CaseResult
        S->>S: if flag.stopped → return (None,"user")
        S-->>E: on_progress → @PROGRESS 行
        E-->>R: stdout + progress-file
        R->>R: 轮询200ms + DoEvents(ProcessMessages等价)
    end
    alt total==需求总长
        S-->>E: @EARLY_STOP zero_waste(忠实@0x46ECA1)
    end
    M-->>E: @GROUP/@RESULT(JSON契约)
    E-->>R: @DONE {"status":"ok"} 退出码0
    R->>V: ParseJson → WriteBack 三sheet
    V->>V: LayoutPlanSheet/LayoutPickupSheet(米重VLOOKUP→总重=长/1000×根数×米重)
    opt 用户点停止按钮(忠实@0x471F34)
        V->>R: StopOptimize
        R->>E: taskkill /PID /F(整棵枚举树瞬时退出)
        R-->>V: "已取消", 不写回
    end
```
