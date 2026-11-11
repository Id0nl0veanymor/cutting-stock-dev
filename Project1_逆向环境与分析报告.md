# Project1.exe 逆向环境与初步分析报告

生成时间：2026-11-08
目标：`F:\desk\Project1.exe`
SHA-256：`776cb7620d870d71fb0cc718210ddb97154698d700970f2ce17ebfa83c6e12b7`
大小：549,376 字节（536 KB）  文件时间：2011-06-04

---

## 一、环境补足清单（已完成）

| 组件 | 版本 | 安装路径 | 状态 |
|---|---|---|---|
| Node.js（REA 运行时） | 24.22.2 | `C:\Users\18424\tools\node24` | 已完成，独立便携，不影响 WorkBuddy 内置 Node |
| rea-agents CLI | 6.8.0 | 同上（npm prefix） | 已全局安装，自包含启动器 `rea.cmd` |
| JDK | Temurin 21.0.13 LTS | `C:\Users\18424\tools\jdk21` | 已完成 |
| Ghidra | 12.1.4 PUBLIC | `C:\Users\18424\tools\ghidra_12.1.4_PUBLIC` | 已完成，含 32 位 native decompiler |
| REA MCP 注册 | — | `C:\Users\18424\.workbuddy\mcp.json` | 已写入，含 `GHIDRA_INSTALL_DIR` / `JAVA_HOME` |
| 环境变量 | — | 用户级 | `GHIDRA_INSTALL_DIR`、`JAVA_HOME` 已持久化 |
| Python 侧工具 | — | — | `pefile` 2024.8.26、`capstone` 5.0.7 |

`rea doctor --client workbuddy` 结果：`healthy: true`，Ghidra provider `available: true`。

---

## 二、目标程序画像

### 2.1 编译产物特征

| 项目 | 结论 | 依据 |
|---|---|---|
| 格式 | PE32 / i386（32 位） | `Magic=0x10b`、`Machine=0x14c` |
| 语言/框架 | **Delphi（VCL）** | 节名 `CODE/DATA/BSS/.idata`；`Delphi`×5、`Borland`×3；无 MSVC Rich header |
| Delphi 版本代际 | Delphi 7 前后 | `PACKAGEINFO` 含 `Themes`、`Variants`、`TypInfo`、`ComCtrls` |
| 加壳 | **未加壳** | `CODE` 段熵 6.50（加壳通常 >7.9）；无 UPX/VMProtect/Themida 特征 |
| 时间戳 | 1992-06-19（伪） | `0x2A425E19` 是 Delphi 2~7 固定假时间戳，真实编译时间以文件 mtime 2011-06-04 为准 |
| 导入 | kernel32 / user32(174) / gdi32(72) / comctl32 / oleaut32 / version / advapi32 | 典型 VCL GUI 程序 |
| 自定义单元 | **仅 1 个**（`Project1`），其余全是 VCL/RTL | `PACKAGEINFO` 单元清单 |

> 注：`PACKAGEINFO` 中每个单元名前有一个标志字节，所以原文会出现 `XGrids`/`KWindows` 这种"多一个字母"的假象——实为 `Grids`、`Windows`。

### 2.2 程序用途：一维下料优化（1D Cutting Stock）

从 `TFORM1` 窗体资源解出的控件语义：

| 控件 | 标题 / 语义 |
|---|---|
| `Button1` | `计算(&C)` → `Button1Click`（算法入口） |
| `Buttonstop` | `停止(&X)` → 中止标志位 |
| `Buttonspeichern` | `保存内容(&S)` |
| `LabelSchnittbreite` | `切割宽度:`（锯缝/kerf，`EditSchnittbreite` 默认 `5`） |
| `LabelRohstablaenge` | `原料长`（stock length） |
| `Labelstueck` / `Labelstuecklaenge` | `根数` / `长`（需求件的数量与长度） |
| `Labelmaxstueck` / `Label1` | `需要根数` / `已有根数` |
| `Feld` | TStringGrid 3 列 × 16 行（输入表） |
| `RohFeld` | TStringGrid 3 行（原料规格表） |
| `Stabmatrix` | TStringGrid（**切割模式矩阵**） |
| `RadioButtonFixLaengen` | `指定原料规格` |
| `RadioButtonVariableLaengen` | `原料长度可变` |
| `PanelVar` | 最小长 / 最大长 / 单位长 / 可变个数（一个~四个长度） |
| `Ergeb` | TPageControl，30 个结果页签 |
| `ProgressBarL1~L4` | 4 条垂直进度条（对应 4 种可变长度） |
| `Memo1` | 结果文本输出 |
| `Beispiel` / `Beispiel2` | `例子 1` / `例子 2`——**内置示例数据集** |

命名是德语（*Schnitt* 切割、*Rohstab* 原料棒、*Stueck* 件、*Laenge* 长度、*Zuschnitt* 下料、*Ergebnis* 结果），界面被翻译成中文。二进制内含字符串 `Optimierung.txt`（德语"优化"），说明程序会把优化过程写入日志文件。

**结论：这是一维棒材下料优化（cutting stock / bin packing）求解器，支持固定或最多 4 种可变原料长度，计入锯缝宽度，输出切割方案。**

---

## 三、已建立的分析资产

### 3.1 窗体定义（完整还原）

`TFORM1` RCDATA（6190 字节）已完整解析，**字节精确对齐 6190/6190**，输出 `TFORM1.dfm`。
解析器：`decode_dfm.py`（自实现 Delphi 二进制 DFM 解析器，支持全部 vaXxx 值类型）。

### 3.2 函数名 → 地址映射（关键成果）

自实现 Delphi VMT 扫描器（`delphi_vmt.py`）：全盘找到 210 个 VMT，确认 204 个类，其中**只有 TForm1 有 published 方法**——这与"仅 1 个自定义单元"吻合。

| 处理函数 | 地址 | 文件偏移 |
|---|---|---|
| `Button1Click`（计算） | `0x0046eed4` | `0x06e2d4` |
| `BeispielClick`（例子1） | `0x00471f3c` | `0x07133c` |
| `Beispiel2Click`（例子2） | `0x004727b8` | `0x071bb8` |
| `FormCreate` | `0x0046b4bc` | `0x06a8bc` |
| `FormShow` | `0x00471e30` | `0x071230` |
| `ButtonspeichernClick` | `0x004733c0` | `0x0727c0` |
| `ButtonstopClick` | `0x00471f34` | `0x071334` |
| `ButtonExitClick` | `0x004734ec` | `0x0728ec` |
| `ButtonRohstabStueckzahlenLoeschenClick` | `0x00473088` | `0x072488` |
| `ButtonZuschnitteloeschenClick` | `0x00472fc0` | `0x0723c0` |
| `ComboBoxVariablenChange` | `0x00473248` | `0x072648` |
| `ErgebChange` | `0x00470d30` | `0x070130` |
| `RadioButtonFixLaengenClick` | `0x004731cc` | `0x0725cc` |
| `RadioButtonVariableLaengenClick` | `0x00473130` | `0x072530` |

明细见 `TForm1_methods.csv`。

### 3.3 定点反编译（已产出伪代码）

Ghidra 的自动分析在作者代码区（`0x46b000`–`0x474000`）只识别出 16 个函数边界，**漏掉了 `Button1Click` 在内的大段代码**。已用自写 Ghidra 脚本 `ghidra_scripts/ForceDecomp.java` 在 26 个已知入口强制建立函数并反编译，产出 `Project1_decompiled.c`（5191 行）。

按伪代码规模排序：

| 行数 | 函数 | 推测职责 |
|---|---|---|
| **1134** | `sub_46f0c4` | **算法主干** |
| 724 | `sub_46de70` | 计算前预处理 / 校验通过后的分支 |
| 690 | `sub_470e74` | 结果组装与输出 |
| 597 | `sub_46b55c` | 通用辅助（被反复调用） |
| 372 / 365 | `BeispielClick` / `Beispiel2Click` | 内置示例数据装载 |
| 260 | `sub_46d734` | 输入合法性校验（返回布尔） |
| 148 / 120 / 103 / 62 / 52 / 52 | `sub_46d4c4`/`46ce60`/`46d004`/`46d1f4`/`46d3a4`/`46d308` | 初始化与表格读取 |

`Button1Click` 的调用顺序（已还原）：

```
禁用控件 → DAT_00476c18 = 0（中止标志清零）
→ sub_46ce60(1)            // 初始化
→ sub_46d4c4, 46d1f4, 46d308, 46d004, 46d3a4   // 依次读表/预处理
→ sub_46d734()             // 校验，返回布尔
   ├─ 有效 → sub_46de70()  // 预处理
   │        → sub_46f0c4(form)          // 算法主干
   │        → sub_470e74(form, glob, 1) // 输出
   └─ 无效 → 递归调用 Button1Click 处理多组长度
```

`DAT_00476c18` 是全局中止标志，由"停止"按钮置位，主干内多处检查 → 长时计算可中断。

### 3.4 算法性质判断

对 `sub_46f0c4` 统计：**47 个 while 循环、65 个条件分支、85 处子调用、0 处浮点除法/乘法**。

⇒ 纯整数运算的**组合搜索 / 分支定界**实现，不是线性规划单纯形法（后者必用浮点与除法）。这与"可变原料长度最多 4 种"的整数下料问题一致。

---

## 四、仍缺的能力（按需补）

| 能力 | 缺什么 | 建议 |
|---|---|---|
| Delphi 专属结构还原 | IDR（Interactive Delphi Reconstructor，MIT，支持 Delphi 2~XE4） | 能还原类层次、published 属性、以及内置知识库匹配的 RTL 函数名，比 Ghidra 裸反编译可读性高一个档 |
| 动态验证 | 需在隔离环境运行 | 本机有 VMware（`F:\点滴虚拟机\VMware`），建议快照后运行；程序会写 `Optimierung.txt`，等于自带迭代日志 |
| 运行时可观测 | x32dbg / API Monitor | 可选，静态已足够 |
| 格式化输出美化 | 无 | 伪代码中 `TForm1` 字段偏移（如 `+0x304`）需对照 VCL 类布局人工命名 |

---

## 五、下一步建议路线

1. **先跑例子**：在 VMware 快照里用 `例子 1` / `例子 2` 各跑一次，收集 `Optimierung.txt` 输入输出对——有了实测数据，二创实现才能对拍验证。
2. **精读 `sub_46f0c4`**：结合 `TStringGrid` 字段偏移（`+0x304`/`+0x300`/`+0x30c` 等对应 `Feld`/`RohFeld`/`Stabmatrix`）重命名变量，还原搜索的剪枝条件与目标函数。
3. **确认目标函数**：下料问题通常是"最小化原料总长"或"最小化余料"，需要从比较运算与累加变量反推。
4. **可选**：装 IDR 交叉验证 Delphi 类结构，减少人工猜测。

---

## 六、合规提示

该程序为论坛下载的第三方软件（原始作者疑为德语区开发者），非用户自有或已获授权。本分析定位为**静态、被动、本地**的代码结构研究，用于理解算法思想以便独立实现。不涉及破解授权、绕过保护、去除版权信息或未授权分发。若原程序 EULA 明确禁止反向工程，请以协议为准；产出请勿用于商业侵权用途。
