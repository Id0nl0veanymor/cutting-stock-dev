# 配置中心关闭 Bug 排查与修复记录（2026-11-13）

> 状态：**已修复；自动化回归及原始问题人工验收均通过（2026-11-13）**。
> 第 1～7 节保留暂停时的历史记录；第 8 节记录代码修复与自动化验证，第 9 节记录正确 G1 产物补建及人工验收结论。
> 本文记录已完成改动、已确认的两层根因、当前未解问题与下一步建议。
> 相关背景文档：`二创任务规划与交接.md`（§0.2 G1 Ribbon 设计）、`vba/导入说明.md`。

---

## 1. 用户报告的问题

**现象**：配置中心（`frmConfig`）有未保存修改时点「关闭」，弹出三选一确认框
（是：保存到全局配置 / 否：放弃修改 / 取消：返回面板）；选择「否」后**面板不关闭**。

- 截图证据：`.screenshots/diag_hang.png`（排查时全屏）
- 关联代码：[modConfigUI.bas](../vba/modConfigUI.bas) `QueryClose` / `CloseForm`

---

## 2. 已完成改动（工作区当前状态）

### 2.1 主修复：关闭重入（`vba/modConfigUI.bas`）

**根因 A（已确定）**：`QueryClose` 里 `Cancel = 1` 后调用 `CloseForm`；`CloseForm` 选「否」
走到 `Unload frm` 时，Unload 会**再次触发 `UserForm_QueryClose`（`CloseMode = 1 = vbFormCode`）**。
而「否」分支从未清除 `mDirty`，于是再次 `Cancel = 1` 拦截卸载并重弹确认框 ——
弹窗无限重复，面板永远关不掉。

改动内容：

```vba
Private Const CLOSEMODE_CODE As Long = 1    ' vbFormCode：Unload 语句触发的 QueryClose

Public Sub QueryClose(frm As Object, ByRef Cancel As Integer, ByVal CloseMode As Integer)
    gLastCloseMode = CloseMode
    ' CloseForm 在用户确认后发起的 Unload 会再次进入本事件：放行，否则弹窗死循环
    If CloseMode = CLOSEMODE_CODE Then Exit Sub
    If Not mDirty Then Exit Sub
    Cancel = 1
    CloseForm frm
End Sub

Public Sub CloseForm(frm As Object)
    Dim r As Long
    If mDirty Then
        r = MsgBox("配置有未保存的修改。" & vbCrLf & vbCrLf & _
                   "是：保存到全局配置" & vbCrLf & _
                   "否：放弃修改" & vbCrLf & _
                   "取消：返回面板", vbQuestion + vbYesNoCancel, TITLE)
        If r = vbCancel Then Exit Sub
        If r = vbYes Then
            SaveGlobal frm
            If mDirty Then Exit Sub
        Else
            DiscardEdits        ' 否：放弃修改，清脏标记后 Unload 才不会被再次拦截
        End If
    End If
    Unload frm
End Sub

' 放弃全部未保存修改（清脏标记；自动化测试亦可调用）
Public Sub DiscardEdits()
    mDirty = False
    mParamsDirty = False
    mSpecsDirty = False
    mWeightsDirty = False
End Sub
```

### 2.2 窗体钩子（`build/tmp/frmConfig.code.txt`，UTF-8）

新增 Terminate 钩子，供自动化断言「面板真正卸载」：

```vba
Private Sub UserForm_Terminate()
    modConfigUI.NoteFormGone
End Sub
```

### 2.3 自动化回归断言（`tools/test_addin.ps1`）

在原有「配置中心面板可打开」之后追加：

```powershell
Assert ([bool]$excel.Run("'$xlam'!modConfigUI.TestArmDirty")) "构造未保存修改状态"
Assert ([bool]$excel.Run("'$xlam'!modConfigUI.TestUnloadWhenDirty")) "脏状态下 Unload 可完成（否→放弃后能关闭面板）"
```

（原 `TestHide` 调用已被这两条替换。）

### 2.4 新增诊断接口（临时，`vba/modConfigUI.bas` 尾部）

| 成员 | 用途 |
|---|---|
| `Public gLastCloseMode As Long` | 记录最近一次 QueryClose 的 CloseMode |
| `NoteFormGone` | Terminate 钩子写入 `mFormGone = True` |
| `TestArmDirty` | 复位 `mFormGone` 并置 `mDirty = True` |
| `TestUnloadWhenDirty` | 脏状态下 `Unload frmConfig`，返回 `mFormGone` |
| `TestUnloadDiag` | 捕获 Unload 的 `Err.Number/Description` + `mFormGone` |
| `TestFormGone` / `TestLastCloseMode` | 读取上述状态 |

> 这些都是**临时探针**，定案后应删除，只保留 `DiscardEdits`（真实业务需要）。

---

## 3. 关键环境坑（必须遵守，否则必然出错）

### ⚠️ `.bas` 文件必须是 GBK/ANSI 编码

`tools/build_addin.ps1` 用 `$proj.VBComponents.Import($path)` **裸导入**，VBA 按系统
ANSI 代码页（936/GBK）解码。**`Edit`/`Write` 工具会把文件改写成 UTF-8**，一旦发生：

1. 中文注释全部变成乱码；
2. 乱码**吃掉行尾字节**，把长的语句拆成两行 —— 本次直接导致
   `If CloseMode = CLOSEMODE_CODE Then Exit Sub` 被拆断；
3. 首次执行到该过程时报 **「编译错误：变量未定义」** 模态框，
   `Application.Run` 永久挂起（CPU 占用 0，进程 Responding = True）。

实测编码现状（排查时）：

| 文件 | 编码 |
|---|---|
| `vba/modConfigUI.bas` | ⚠️ 曾被误写为 UTF-8，**已人工转回 GBK** |
| `vba/modPanel.bas`、`modData.bas`、`modConfig.bas`、`modGlobalConfig.bas` | GBK（正常） |
| `build/tmp/frmConfig.code.txt`、`frmOptimize.code.txt` | UTF-8（正常，构建脚本按 `-Encoding UTF8` 读取） |

**每次编辑 `vba/*.bas` 后，必须重新转 GBK**，推荐命令：

```powershell
$p = "f:\cutting_stock_dev\vba\modConfigUI.bas"
$s = [System.IO.File]::ReadAllText($p, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllBytes($p, [System.Text.Encoding]::GetEncoding(936).GetBytes($s))
```

> 另：`vba/modConfigUI.bas` 目前是 **git untracked（`??`）**，没有基线版本可回滚，
> 修改前务必备份。`vba/modPanel.bas`、`modContext.bas`、`modGlobalConfig.bas`、
> `modRibbon.bas` 同样 untracked。

### PowerShell 5 脚本编码

`.ps1` 含中文时必须存为 **UTF-8 with BOM**，否则按 ANSI 解析报语法错误
（`tools/*.ps1` 已符合）。

---

## 4. 第二层问题：Unload 致 Excel 崩溃（未解决）

### 4.1 现象演进

| 阶段 | 代码状态 | `TestUnloadWhenDirty` 表现 |
|---|---|---|
| ① 修复逻辑 + 误存 UTF-8 | QueryClose 已放行 | `0x800A9C68`，VBE 弹出「编译错误：变量未定义」并永久挂起 |
| ② 转回 GBK 后重建 | 同上，编码正确 | `0x800706BE`（RPC_S_CALL_FAILED），随后 `0x800706BA`（RPC server unavailable）→ **Excel 进程已崩溃** |

阶段 ① 的证据链（已实锤）：
- 枚举挂起进程窗口，发现可见 `#32770`「Microsoft Visual Basic for Applications」模态框；
- 读取其子控件文本：**「编译错误 / 变量未定义」**；
- 截图 `.screenshots/vbe_error.png` 显示 VBE 停在 `modConfigUI` 的 `QueryClose` 附近，
  且**整屏中文注释都是乱码**，`If CloseMode = CLOSEMODE_CODE Then Exit Sub` 被拆成两行。

阶段 ② 已完成编码修复并重建，但**卸载仍崩溃**，根因未确认。

### 4.2 待验证的假设（按可能性排序，均未证实）

1. **无模式窗体 + COM 自动化上下文卸载**：`frmConfig` 是 `Show vbModeless` 的窗体，
   通过 `Application.Run` 从外部 COM 进入 VBA 后执行 `Unload`，缺少正常消息泵，
   销毁无模式窗口时可能导致进程崩溃。**对照点**：旧版 `TestHide`（同样 `Unload frmConfig`）
   在 G0 历史上是通过的，差异是本版新增了 `UserForm_Terminate` 钩子与
   `DiscardEdits` 路径 —— 需先单独验证「非脏卸载」是否仍正常。
2. **Terminate 钩子重入**：`UserForm_Terminate` → `NoteFormGone` 写模块级变量，
   理论上安全，但需实测排除。
3. **`On Error Resume Next` 包裹 Unload** 可能吞掉了真实错误并使状态不一致，
   需去掉包裹后观察原生错误。
4. 崩溃与本次修复无关，是 `frmConfig` 在 COM 会话下的既有缺陷（原 G0 未覆盖脏状态路径）。

### 4.3 已准备好的分步诊断脚本（可直接跑）

`build/tmp/diag_unload2.ps1`：按顺序执行并逐步打印，**任一步崩溃即可定位边界**：

1. `ShowConfigCenter` → 2. `IsVisible` → 3. `TestHide`（**非脏**卸载）
   → 4. `TestLastCloseMode` → 5. `TestFormGone`
   → 6. 再次 show → 7. `TestArmDirty` → 8. `TestUnloadWhenDirty`（**脏**卸载）
   → 9. `TestLastCloseMode` → 10. `IsVisible`

运行前需先把该脚本存为 UTF-8 with BOM，并先执行 `tools/build_addin.ps1` 重建。

若第 3 步就崩 → 说明与脏状态无关，是「COM 上下文 Unload 无模式窗体」本身的问题；
若第 3 步通过、第 8 步崩 → 聚焦 `DiscardEdits` / `Terminate` 路径。

---

## 5. 当前产物状态

| 产物 | 状态 |
|---|---|
| `dist/切割优化V2010二创.xlam`（2026-11-13 18:15，约 200 KB） | ⚠️ **含临时诊断探针，且卸载会崩，不可交付** |
| `dist/切割优化V2010二创.exe`（10.6 MB，默认 spec） | ✅ 未改动，可用 |
| `vba/modConfigUI.bas` | 已含主修复 + 临时探针，编码 GBK，untracked |
| `tools/test_addin.ps1` | 已加 2 条回归断言；**该断言当前会 FAIL** |
| Python 测试 89 项 | 本次未触及，预期仍全绿 |

最后一次完整自动化结果（编码错乱版本）：**60+ 项 PASS，仅新增的 1 条断言 FAIL**，
即 `配置中心面板无异常`；其余 Ribbon / 模板归档 / 全局配置断言全通过。

---

## 6. 下一步建议（给主会话）

1. **先隔离崩溃边界**：跑 `build/tmp/diag_unload2.ps1`，确定是第 3 步还是第 8 步崩。
2. **若是 COM 上下文问题**：把回归断言从「`Application.Run` 内 Unload」改为
   **不依赖卸载的方式**——例如只断言 `CloseForm` 在「否」分支执行后 `mDirty = False`
   （新增 `TestIsDirty`），把真实卸载验证交回人工/GUI 自动化。这是最省风险的做法。
3. **若确属 `Terminate` 钩子问题**：去掉 `UserForm_Terminate`，改用卸载后
   `On Error Resume Next : x = frmConfig.Visible` 之类的方式判断（注意对象已销毁）。
4. **回归**：修好后跑
   `powershell -NoProfile -ExecutionPolicy Bypass -File tools\test_addin.ps1`
   （默认会先重建 `.xlam`），确认全绿再重打包产物。
5. **收尾**：删除第 2.4 节全部临时探针与 `build/tmp/diag_*.ps1`，
   保留 `DiscardEdits`；把编码约束写进 `vba/导入说明.md`。
6. **手工人验**：GUI 上真实点一遍「改参数 → 关闭 → 否」与「→ 取消 → 是」三条路径。

---

## 7. 本次新增/修改文件清单

| 文件 | 类型 | 说明 |
|---|---|---|
| `vba/modConfigUI.bas` | 修改 | 主修复 + 临时探针（GBK） |
| `build/tmp/frmConfig.code.txt` | 修改 | 新增 `UserForm_Terminate`（UTF-8） |
| `tools/test_addin.ps1` | 修改 | 新增 2 条回归断言 |
| `build/tmp/diag_unload.ps1` | 新增 | 首轮诊断（捕获 VBA Err） |
| `build/tmp/diag_unload2.ps1` | 新增 | 分步诊断（未运行，待用） |
| `build/tmp/diag_windows.ps1` | 新增 | 枚举进程窗口（定位隐藏模态框） |
| `build/tmp/diag_dialog_text.ps1` | 新增 | 读取对话框正文 |
| `build/tmp/diag_vbe_shot.ps1` | 新增 | 截图 VBE 出错位置 |
| `.screenshots/diag_hang.png` | 新增 | 挂起时全屏截图 |
| `.screenshots/vbe_error.png` | 新增 | **关键证据**：乱码 + 编译错误命中的行 |
| `dist/切割优化V2010二创.xlam` | 重建 | 含探针，不可交付 |

---

## 8. 主会话修复结果（2026-11-13）

### 8.1 崩溃边界已隔离

实际运行暂停时准备好的 `diag_unload2.ps1`：第 1 步显示窗体、第 2 步可见性检查均通过，
第 3 步「非脏状态 `TestHide` → COM `Unload`」即挂起，未执行到脏状态测试。
因此 COM 强制卸载无模式窗体是独立的自动化问题，不能用它判断「关闭 → 否」是否修复。

### 8.2 最终代码调整

- `QueryClose` 删除 `CloseMode = vbFormCode` 一律放行的特殊分支及 `gLastCloseMode`。
  避免其他代码在脏状态下执行 `Unload` 时绕过未保存确认。
- `CloseForm` 的「否」分支保留 `DiscardEdits`。卸载重入 `QueryClose` 时，
  `mDirty` 已为 `False`，会自然放行，不再需要按 `CloseMode` 特判。
- 删除 `mFormGone`、`NoteFormGone`、`TestArmDirty`、`TestUnloadWhenDirty`、
  `TestUnloadDiag`、`TestFormGone`、`TestLastCloseMode` 及 `UserForm_Terminate` 探针。
- 自动化新增 `TestDiscardEdits`，一次构造四类脏标记并验证 `DiscardEdits` 全部清除；
  `TestHide` 改为 `frmConfig.Hide`，只负责测试清理，不再通过 COM 强制卸载窗体。
- `vba/modConfigUI.bas` 全程按 GBK 读取和写回；`tools/test_addin.ps1` 保持 UTF-8 with BOM。
- 暂停时留下的 `build/tmp/diag_*.ps1` 已清理。

### 8.3 自动化验证

执行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tools\test_addin.ps1
```

结果：退出码 `0`，末尾 `G0 PASS`，既有 Ribbon、优化、模板、全局配置断言全部通过。
配置中心相关通过项为：

- `配置中心面板可打开`
- `放弃修改后清除全部未保存标记`
- `配置中心面板可隐藏（测试清理）`
- `配置中心面板无异常`

`dist/切割优化V2010二创.xlam` 已重新构建，大小 `203847` 字节，不再包含临时卸载探针。
上述自动化刻意不执行真实 `Unload`，因此不能替代下面的人工关闭验收。

### 8.4 人工 GUI 验收标准

1. 修改任意参数，点「关闭 → 否」：确认框消失，面板关闭且不再重复弹窗。
2. 再次修改，点「关闭 → 取消」：面板保留，修改内容仍在。
3. 再次修改，点「关闭 → 是」：保存成功后面板关闭；重新打开可看到已保存值。

原始问题路径的最终人工验收结果见第 9.3 节。

---

## 9. G1 人工测试文件补建与最终验收

### 9.1 首轮验证产物偏差

第一轮修复后只重建了默认产物 `dist/切割优化V2010二创.xlam`，但用户实际用于人工验收的是
`build/manual_test/切割优化G1测试.xlam`。当时 G1 文件时间仍为 `2026-11-13 17:45:41`，
尚未包含修复代码，因此人工运行时遇到了旧代码的 VBA 编译错误。
该偏差属于构建目标遗漏，不是修复源码的新问题；后续验收统一以 G1 人工测试文件为准。

### 9.2 正确 G1 产物重建

用户关闭 Excel、G1 文件锁解除后，执行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tools\build_addin.ps1 `
    -OutPath "f:\cutting_stock_dev\build\manual_test\切割优化G1测试.xlam"
```

重建结果：

- 产物：`build/manual_test/切割优化G1测试.xlam`
- 构建时间：`2026-11-13 18:52:42`
- 文件大小：`203794` 字节
- `G1 配置中心可打开`：PASS
- `G1 放弃修改状态清理`：PASS
- `G1 测试窗体清理`：PASS

### 9.3 最终人工验收结论

用户重新打开上述 G1 文件，对原始问题路径「未保存修改 → 关闭 → 否（放弃修改）」
进行人工验证，并反馈：**已修复**。

至此，配置中心关闭按钮的原始 Bug 完成代码修复、自动化回归、正确 G1 产物重建和人工验收，
本记录归档关闭。
