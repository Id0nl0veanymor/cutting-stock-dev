﻿﻿﻿param(
    [switch]$SkipBuild,
    [string]$XlamPath = ""
)

$ErrorActionPreference = "Stop"
$root = "f:\cutting_stock_dev"
$xlam = Join-Path $root "dist\切割优化V2010二创.xlam"
if ($XlamPath) { $xlam = $XlamPath }
$exe = Join-Path $root "dist\切割优化V2010二创.exe"
$demo = Join-Path $root "bench\端到端演示.xlsx"
$dir = Join-Path $root "build\test_run"
$script:failures = New-Object System.Collections.Generic.List[string]

function Assert($cond, [string]$msg) {
    if ($cond) {
        Write-Host "PASS: $msg"
    } else {
        Write-Host "FAIL: $msg"
        $script:failures.Add($msg)
    }
}

function Get-Sheet($wb, [string]$name) {
    foreach ($s in $wb.Worksheets) {
        if ($s.Name -eq $name) { return $s }
    }
    return $null
}

function Get-AddinEntry($excel, $path) {
    foreach ($a in $excel.AddIns) {
        if ($a.FullName -eq $path) { return $a }
    }
    return $excel.AddIns.Add($path)
}

if (-not $SkipBuild) {
    & (Join-Path $root "tools\build_addin.ps1")
}
if (-not (Test-Path $xlam)) { throw "缺少加载项: $xlam" }
if (-not (Test-Path $exe)) { throw "缺少求解器: $exe" }

# 0) Ribbon 部件（静态检查 .xlam OPC 包）
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($xlam)
try {
    $part = $zip.GetEntry("customUI/customUI.xml")
    Assert ($null -ne $part) "加载项包含 customUI/customUI.xml"
    if ($part) {
        $reader = New-Object System.IO.StreamReader($part.Open())
        $xml = $reader.ReadToEnd()
        $reader.Close()
        Assert ($xml -match 'id="tabCutOpt"') "Ribbon 含「切割优化」选项卡"
        Assert ($xml -match 'onAction="OnNewTemplate"') "Ribbon 含新建模板回调"
        Assert ($xml -match 'onAction="OnOptimize"') "Ribbon 含一键优化回调"
        Assert ($xml -match 'onAction="OnStop"') "Ribbon 含中断回调"
        Assert ($xml -notmatch 'onAction="OnShowPanel"') "Ribbon 无参数设置入口（参数统一配置中心）"
    }
    $relsPart = $zip.GetEntry("_rels/.rels")
    Assert ($null -ne $relsPart) "加载项包含 _rels/.rels"
    if ($relsPart) {
        $relsReader = New-Object System.IO.StreamReader($relsPart.Open())
        $rels = $relsReader.ReadToEnd()
        $relsReader.Close()
        Assert ($rels.Contains("customUI/customUI.xml")) "customUI 关系已注册"
    }
} finally {
    $zip.Dispose()
}

New-Item -ItemType Directory -Force -Path $dir | Out-Null
Copy-Item $demo (Join-Path $dir "g0_demo.xlsx") -Force
Copy-Item $exe (Join-Path $dir "切割优化V2010二创.exe") -Force
Remove-Item "$env:TEMP\切割优化二创\*" -Force -Recurse -ErrorAction SilentlyContinue

$excel = $null
$wb = $null
$ai = $null
$wbT = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Open((Join-Path $dir "g0_demo.xlsx"))
    $ai = Get-AddinEntry $excel $xlam
    $ai.Installed = $true
    Start-Sleep -Milliseconds 600

    # 1) 面板与工具栏
    $visible = [bool]$excel.Run("'$xlam'!modPanel.PanelVisible")
    Assert (-not $visible) "启动未自动弹出面板"
    $toolbarOk = $false
    foreach ($cb in $excel.CommandBars) {
        if ($cb.Name -eq "切割优化面板") { $toolbarOk = $true; break }
    }
    Assert $toolbarOk "「切割优化面板」工具栏已创建"

    # 2) 中断链路（真实 taskkill 哑进程）
    $stopOk = [bool]$excel.Run("'$xlam'!modPanel.TestStopDummy")
    Assert $stopOk "中断按钮的 taskkill 链路可强杀进程"

    # 3) 一键优化
    $rc = [int]$excel.Run("'$xlam'!modPanel.TestRun")
    $msg = [string]$excel.Run("'$xlam'!modPanel.TestLastMessage")
    Assert ($rc -eq 0) "一键优化返回 0（实际 $rc）"
    Assert ([string]::IsNullOrWhiteSpace($msg)) "一键优化无错误消息（实际: $msg）"

    foreach ($n in @("优化方案", "提料单", "汇总与告警")) {
        $ok = $false
        try { $null = $wb.Worksheets.Item($n); $ok = $true } catch {}
        Assert $ok "输出 sheet 存在: $n"
    }

    # 4) 输出中不得出现「新增」
    $bad = @()
    foreach ($ws in $wb.Worksheets) {
        $hit = $ws.Cells.Find("新增", $ws.Cells(1, 1), -4163, 2)
        if ($hit) { $bad += "$($ws.Name)!$($hit.Address())" }
    }
    Assert ($bad.Count -eq 0) ("输出工作簿无「新增」标记" + $(if ($bad.Count) { "，命中: $($bad -join ',')" } else { "" }))

    # 5) 汇总口径
    $summary = $wb.Worksheets.Item("汇总与告警")
    $noFail = $summary.Cells.Find("（无失败组）", $summary.Cells(1, 1), -4163, 2)
    Assert ($null -ne $noFail) "汇总表显示「无失败组」"

    $beam = $summary.Cells.Find("横梁", $summary.Cells(1, 1), -4163, 2)
    Assert ($null -ne $beam) "汇总表包含横梁组"
    if ($beam) {
        $total = [double]$summary.Cells($beam.Row, 5).Value2
        Assert ($total -le 30000) "横梁总原料未出现 7000,6000 被误读为 70006000（实际 $total）"
    }

    # 6) 重新优化（同一工作簿再跑一次，验证全量重建覆盖）
    $rc2 = [int]$excel.Run("'$xlam'!modPanel.TestRun")
    Assert ($rc2 -eq 0) "重新优化返回 0（实际 $rc2）"
    $plan = $wb.Worksheets.Item("优化方案")
    Assert ($plan.UsedRange.Rows.Count -gt 2) "重新优化后优化方案仍有数据"

    # 6.1) 2026-11-28 版式：无项目信息行、需求明细 4 空格分隔
    $projHit = $plan.Cells.Find("项目名称", $plan.Cells(1, 1), -4163, 2)
    Assert ($null -eq $projHit) "优化方案无项目名称行"
    $dm = $plan.Cells.Find("需求明细:", $plan.Cells(1, 1), -4163, 2)
    Assert ($null -ne $dm) "优化方案含需求明细行"
    if ($dm) {
        $dmText = [string]$plan.Cells($dm.Row, 2).Value2
        Assert ($dmText.Contains("]    [")) "需求明细含 4 空格分隔（实际: $($dmText.Substring(0, [Math]::Min(40, $dmText.Length)))）"
        Assert ([double]$plan.rows($dm.Row).RowHeight -eq 55) "需求明细行高 55（实际 $($plan.rows($dm.Row).RowHeight)）"
    }
    $gname = $plan.Cells.Find("型材名称:", $plan.Cells(1, 1), -4163, 2)
    Assert ($null -ne $gname) "优化方案含型材名称行"
    if ($gname) {
        Assert ([double]$plan.rows($gname.Row).RowHeight -eq 45) "型材名称行高 45（实际 $($plan.rows($gname.Row).RowHeight)）"
        $bh = $false
        try { $bh = [bool]$plan.Range("B$($gname.Row):D$($gname.Row)").MergeCells } catch {}
        Assert $bh "型材名称行 B:D 已合并"
    }
    # 组间分界行（第二个组头上一行）：行高 5、A:H 合并、上下 xlMedium、左右无线
    $gname2 = $null
    if ($gname) { try { $gname2 = $plan.Cells.FindNext($gname) } catch {} }
    if ($gname2) {
        $sep = $gname2.Row - 1
        $sepMerged = $false
        try { $sepMerged = [bool]$plan.Range("A${sep}:H${sep}").MergeCells } catch {}
        Assert $sepMerged "组间分界行 A:H 已合并"
        Assert ([double]$plan.rows($sep).RowHeight -eq 5) "组间分界行行高 5（实际 $($plan.rows($sep).RowHeight)）"
        $bTop = 0; $bBot = 0; $bLeft = 0
        try { $bTop = $plan.Range("A${sep}:H${sep}").Borders(8).Weight } catch {}    # xlEdgeTop
        try { $bBot = $plan.Range("A${sep}:H${sep}").Borders(9).Weight } catch {}    # xlEdgeBottom
        try { $bLeft = $plan.Range("A${sep}:H${sep}").Borders(7).LineStyle } catch {} # xlEdgeLeft
        Assert ([int]$bTop -eq -4138) "分界行上框线 xlMedium（实际 $bTop）"
        Assert ([int]$bBot -eq -4138) "分界行下框线 xlMedium（实际 $bBot）"
        Assert ([int]$bLeft -eq -4142) "分界行左右无竖线（实际 $bLeft）"
    }

    # 保存一份结果供人工查看
    $outCopy = Join-Path $dir "g0_result.xlsx"
    if (Test-Path $outCopy) { Remove-Item $outCopy -Force }
    $wb.SaveCopyAs($outCopy)
    Write-Host "RESULT_COPY: $outCopy"

    # 7) Ribbon 回调宏可调用（自动化实例不构建 Ribbon 界面，视觉验收见真机指南）
    $cbOk = $true
    try { $excel.Run("'$xlam'!modRibbon.OnStop") } catch { $cbOk = $false }
    Assert $cbOk "Ribbon 回调宏可调用（OnStop）"

    # 8) 新建模板 / 旧表归档 / 输入表优先级 / 只优化新模板
    # 先关闭 G0 工作簿，确保模板测试只有一个业务工作簿（TargetWb 无歧义）
    $wb.Close($false)
    $wb = $null

    $wbT = $excel.Workbooks.Add()
    $tplPath = Join-Path $dir "g1_template.xlsx"
    if (Test-Path $tplPath) { Remove-Item $tplPath -Force }
    $wbT.SaveAs($tplPath)
    Assert ($excel.Workbooks.Count -eq 1) "模板测试前仅保留一个业务工作簿"
    $excel.Run("'$xlam'!modPanel.NewTemplate")

    $wsT = Get-Sheet $wbT "型材汇总"
    Assert ($null -ne $wsT) "新建模板生成「型材汇总」表"
    if ($wsT) {
        $hdr = @()
        for ($c = 1; $c -le 7; $c++) { $hdr += [string]$wsT.Cells(1, $c).Value2 }
        $hdrText = $hdr -join "|"
        Assert ($hdrText -eq "型材编号|型材名称|切割长度|型材数量|切割角度|型材颜色|优化模式") ("模板七列表头正确（实际: $hdrText）")
        Assert ([bool]$wsT.AutoFilterMode) "模板已启用表头筛选"
        Assert ([string]::IsNullOrWhiteSpace([string]$wsT.Cells(2, 1).Value2)) "新模板无数据行"

        $wsT.Cells(2, 1).Value2 = "O01"
        $wsT.Cells(2, 2).Value2 = "旧件"
        $wsT.Cells(2, 3).Value2 = 5000
        $wsT.Cells(2, 4).Value2 = 1
        $wsT.Cells(2, 5).Value2 = "90/90"
        $wsT.Cells(2, 6).Value2 = "白"
        Assert ([string]$wsT.Cells(2, 1).Value2 -eq "O01") "旧模板测试数据写入成功"
        Assert ([bool]$excel.Run("'$xlam'!modPanel.TestTemplateHasData")) "旧模板数据可被识别"
    }

    $wsTail = $wbT.Worksheets.Add()
    $wsTail.Name = "尾表"
    $excel.Run("'$xlam'!modPanel.NewTemplate")

    $arch = $null
    foreach ($s in $wbT.Worksheets) {
        if ($s.Name -like "型材汇总_备份_*") { $arch = $s }
    }
    Assert ($null -ne $arch) "旧模板已按时间戳归档"
    $wsT2 = Get-Sheet $wbT "型材汇总"
    if ($arch -and $wsT2) {
        Assert (($arch.Index -eq ($wsT2.Index - 1)) -and ($wsTail.Index -lt $arch.Index)) "归档表已移到队尾（新模板之前）"
        Assert ([string]$arch.Cells(2, 1).Value2 -eq "O01") "归档表内容保持不变"
    }
    Assert (($null -ne $wsT2) -and [string]::IsNullOrWhiteSpace([string]$wsT2.Cells(2, 1).Value2)) "新模板已重建且为空"

    $wsReq = $wbT.Worksheets.Add()
    $wsReq.Name = "型材需求"
    $wsReq.Cells(1, 1).Value2 = "型材编号"
    $wsReq.Cells(1, 2).Value2 = "型材名称"
    $wsReq.Cells(1, 3).Value2 = "切割长度"
    $wsReq.Cells(1, 4).Value2 = "型材数量"
    $wsT2.Activate()
    $selActive = [string]$excel.Run("'$xlam'!modData.TestInputSheetName")
    Assert ($selActive -eq "型材汇总") "活动表为「型材汇总」时优先读取活动表"
    $wsReq.Activate()
    $selReq = [string]$excel.Run("'$xlam'!modData.TestInputSheetName")
    Assert ($selReq -eq "型材需求") "活动表为「型材需求」时优先读取活动表"
    $wsOther = $wbT.Worksheets.Add()
    $wsOther.Name = "说明"
    $wsOther.Activate()
    $selOther = [string]$excel.Run("'$xlam'!modData.TestInputSheetName")
    Assert ($selOther -eq "型材需求") "活动表非标准输入表时回退「型材需求」优先"

    if ($wsT2) {
        $wsT2.Cells(2, 1).Value2 = "T01"
        $wsT2.Cells(2, 2).Value2 = "测试件"
        $wsT2.Cells(2, 3).Value2 = 4500
        $wsT2.Cells(2, 4).Value2 = 2
        $wsT2.Cells(2, 5).Value2 = "90/90"
        $wsT2.Cells(2, 6).Value2 = "白"
        $wsT2.Activate()
    }
    $rcT = [int]$excel.Run("'$xlam'!modPanel.TestRun")
    Assert ($rcT -eq 0) "新模板数据求解成功（实际 $rcT）"
    $planT = Get-Sheet $wbT "优化方案"
    $hitNew = $null
    $hitOld = $null
    if ($planT) {
        $hitNew = $planT.Cells.Find("测试件", $planT.Cells(1, 1), -4163, 2)
        $hitOld = $planT.Cells.Find("旧件", $planT.Cells(1, 1), -4163, 2)
    }
    Assert ($null -ne $hitNew) "优化方案包含新模板数据（测试件）"
    Assert ($null -eq $hitOld) "优化方案不包含归档表旧数据（旧件）"
    if ($arch) {
        Assert ([string]$arch.Cells(2, 2).Value2 -eq "旧件") "优化后归档表内容仍不变"
    }
    $wbT.SaveCopyAs((Join-Path $dir "g1_template_result.xlsx"))
    Write-Host "G1_RESULT_COPY: $(Join-Path $dir 'g1_template_result.xlsx')"

    # 9) 全局配置：首次创建 / 双写同步 / 优先级 / 配置中心面板
    $cfgDir = Join-Path $dir "cfg"
    if (Test-Path $cfgDir) { Remove-Item $cfgDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $cfgDir | Out-Null
    $prim = Join-Path $cfgDir "全局配置.xlsx"
    $mir = Join-Path $cfgDir "镜像配置.xlsx"

    $excel.Run("'$xlam'!modGlobalConfig.SetPathsForTest", $prim, $mir) | Out-Null
    $cfgInfo = [string]$excel.Run("'$xlam'!modGlobalConfig.TestInfo")
    Assert (Test-Path $prim) "首次运行自动创建全局配置主文件"
    Assert (Test-Path $mir) "全局配置已镜像到加载项目录"
    Assert ($cfgInfo -match "params=True") "全局配置含「参数」表"
    Assert ($cfgInfo -match "spec=True") "全局配置含「规格库」表"
    Assert ($cfgInfo -match "weight=True") "全局配置含「米重表」表"

    $wErr = [string]$excel.Run("'$xlam'!modGlobalConfig.TestWriteParam", "锯缝", "7")
    Assert ([string]::IsNullOrWhiteSpace($wErr)) "写入全局参数无错误（实际: $wErr）"
    [void]$excel.Run("'$xlam'!modGlobalConfig.TestWriteParam", "余料阈值", "800")
    $gotKerf = [string]$excel.Run("'$xlam'!modGlobalConfig.TestReadParam", "锯缝")
    Assert ($gotKerf -eq "7") "全局参数写后可读回（实际: $gotKerf）"

    $mirWb = $excel.Workbooks.Open($mir)
    $wsPMir = Get-Sheet $mirWb "参数"
    $mirKerf = ""
    if ($wsPMir) {
        for ($r = 1; $r -le 30; $r++) {
            if ([string]$wsPMir.Cells($r, 1).Value2 -eq "锯缝") { $mirKerf = [string]$wsPMir.Cells($r, 2).Value2; break }
        }
    }
    $mirWb.Close($false)
    Assert ($mirKerf -eq "7") "全局配置写入后镜像已同步（实际: $mirKerf）"

    # 工作簿参数优先；缺失项回退全局
    $wbT.Activate()
    $wsParamT = $wbT.Worksheets.Add()
    $wsParamT.Name = "参数"
    $wsParamT.Cells(1, 1).Value2 = "锯缝"
    $wsParamT.Cells(1, 2).Value2 = 9
    $p1 = [string]$excel.Run("'$xlam'!modConfigUI.TestLoadParams")
    Assert ($p1 -match "^spec\|9\|800\|") "工作簿参数优先、缺失项回退全局（实际: $p1）"

    $wbT.Worksheets.Item("参数").Name = "参数_停用"
    $namesT = @()
    foreach ($s in $wbT.Worksheets) { $namesT += $s.Name }
    Assert ($null -eq (Get-Sheet $wbT "参数")) ("测试用参数表已停用（剩余: " + ($namesT -join ",") + "）")
    $p2 = [string]$excel.Run("'$xlam'!modConfigUI.TestLoadParams")
    Assert ($p2 -match "^spec\|7\|800\|") "工作簿缺参数表时全部取全局配置（实际: $p2）"

    # 空「规格库」视为未设置，回退全局配置
    $wsEmptySpec = $wbT.Worksheets.Add()
    $wsEmptySpec.Name = "规格库"
    $wsEmptySpec.Cells(1, 1).Value2 = "型材规格"
    $srcEmpty = [string]$excel.Run("'$xlam'!modGlobalConfig.SheetSource", "规格库")
    Assert ($srcEmpty -eq "全局配置") "空规格库视为未设置、回退全局（实际: $srcEmpty）"

    # 外部编辑全局「规格库」后，只保存参数不得清空规格库
    $gw = $excel.Workbooks.Open($prim)
    $gw.Worksheets.Item("规格库").Cells(2, 1).Value2 = "T100"
    $gw.Worksheets.Item("规格库").Cells(2, 2).Value2 = 6000
    $gw.Save()
    $gw.Close($false)
    $before = [int]$excel.Run("'$xlam'!modGlobalConfig.TestRowCount", "规格库")
    [void]$excel.Run("'$xlam'!modGlobalConfig.TestWriteParam", "锯缝", "6")
    $after = [int]$excel.Run("'$xlam'!modGlobalConfig.TestRowCount", "规格库")
    Assert (($before -ge 1) -and ($after -eq $before)) "只写参数不会清空外部编辑的规格库（$before->$after）"

    # 打开全局配置表后，优化目标仍是业务工作簿
    $cfgWb = $excel.Workbooks.Open($prim)
    $cfgWb.Activate()
    $selCfg = [string]$excel.Run("'$xlam'!modData.TestInputSheetName")
    Assert ($selCfg -eq "型材需求") "打开全局配置表后仍以业务工作簿为目标（实际: $selCfg）"
    $cfgWb.Close($false)

    # 配置中心面板可打开；「否→放弃修改」必须清除所有分类脏标记。
    # COM 自动化中 Unload 无模式窗体会挂起，因此仅用 Hide 清理，真实关闭由人工验证。
    # 先验模式下拉候选运行时填充（2026-11-28 真机反馈候选为空的回归）
    $combo = ""
    try { $combo = [string]$excel.Run("'$xlam'!modConfigUI.TestModeComboInfo") } catch { $combo = "ERR" }
    Assert ($combo -eq "3|规格选型|固定|可变") ("模式下拉候选 3 项中文（实际: $combo）")
    $formOk = $true
    try {
        $excel.Run("'$xlam'!modConfigUI.ShowConfigCenter") | Out-Null
        Assert ([bool]$excel.Run("'$xlam'!modConfigUI.IsVisible")) "配置中心面板可打开"
        Assert ([bool]$excel.Run("'$xlam'!modConfigUI.TestDiscardEdits")) "放弃修改后清除全部未保存标记"
        $excel.Run("'$xlam'!modConfigUI.TestHide") | Out-Null
        Assert (-not [bool]$excel.Run("'$xlam'!modConfigUI.IsVisible")) "配置中心面板可隐藏（测试清理）"
    } catch {
        $formOk = $false
        Write-Host "配置中心异常: $($_.Exception.Message)"
    }
    Assert $formOk "配置中心面板无异常"
}
catch {
    Write-Host "FAIL: 运行异常: $($_.Exception.Message)"
    $script:failures.Add($_.Exception.Message)
}
finally {
    try { $excel.Run("'$xlam'!modPanel.AddinClose") } catch {}
    try { if ($ai) { $ai.Installed = $false } } catch {}
    if ($wbT) { try { $wbT.Close($false) } catch {} }
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($excel) {
        try { $excel.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}

if ($script:failures.Count -eq 0) {
    Write-Host "G0 PASS"
    exit 0
} else {
    Write-Host "G0 FAIL: $($script:failures.Count) 项"
    exit 1
}
