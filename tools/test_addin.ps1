param(
    [switch]$SkipBuild,
    [string]$XlamPath = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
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

function Find-AllNewMarkers($ws) {
    # 返回该表所有含「新增」的单元格地址（sheet!addr 形式）
    $res = @()
    $first = $ws.Cells.Find("新增", $ws.Cells(1, 1), -4163, 2)
    if (-not $first) { return $res }
    $cur = $first
    do {
        $res += "$($ws.Name)!$($cur.Address())"
        $cur = $ws.Cells.FindNext($cur)
    } while ($cur -and $cur.Address() -ne $first.Address())
    return $res
}
function Get-AddinEntry($excel, $path) {
    foreach ($a in $excel.AddIns) {
        if ($a.FullName -eq $path) { return $a }
    }
    return $excel.AddIns.Add($path)
}

if (-not $SkipBuild) {
    & (Join-Path $root "tools\build_addin.ps1")
    & (Join-Path $root "tools\build_core.ps1")
}
if (-not (Test-Path $xlam)) { throw "缺少加载项: $xlam" }
if (-not (Test-Path $exe)) { throw "缺少求解器: $exe" }
$coreDir = Join-Path $root "dist\py"
$coreEntry = Join-Path $coreDir "core\entry_exe.py"
if (-not (Test-Path $coreEntry)) { throw "缺少 core 内核: $coreEntry（跑 tools\build_core.ps1）" }
if (-not (Test-Path (Join-Path $coreDir "manifest.json"))) { throw "缺少 core 清单: $coreDir\manifest.json" }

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
        Assert ($xml -match 'onAction="OnMergeRows"') "Ribbon 含归并数据回调"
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

# T28：core 内核版本门禁（pythonw --version 必须 1.1，且无控制台）
$verFileCore = Join-Path $dir "core_version.txt"
$pVerCore = Start-Process -FilePath (Join-Path $coreDir "pythonw.exe") `
    -ArgumentList @("`"$coreEntry`"", "--version") -Wait -PassThru `
    -RedirectStandardOutput $verFileCore
$verCore = (Get-Content $verFileCore -ErrorAction SilentlyContinue | Select-Object -First 1)
Assert ($pVerCore.ExitCode -eq 0) "core --version 退出码 0（实际 $($pVerCore.ExitCode)）"
Assert ("$verCore" -eq "1.1") "core --version 输出 1.1（实际 $verCore）"

$excel = $null
$wb = $null
$ai = $null
$wbAddin = $null
$wbT = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Open((Join-Path $dir "g0_demo.xlsx"))
    $wb.Styles.Item("Normal").Font.Name = "等线"   # T23 口径统一：Normal=等线 11（与用户簿/引擎渲染簿一致，列宽零换算）
    # 快照输入簿自带的「新增」位置：演示文件可能被另一台机器同步污染（规格库
    # E1 表头）。护栏只拦【程序写入】的标记，输入继承的位置不算命中。
    $script:inheritedNew = @()
    foreach ($ws0 in $wb.Worksheets) { $script:inheritedNew += Find-AllNewMarkers $ws0 }
    # T24 配套（2026-12-04）：正式安装的 AddIns 同名加载项会随 Excel 启动自动加载，
    # 与本套件使用的 $xlam（dist 产物）同名冲突（「无法同时打开两个同名的工作簿」）。
    # 会话内先卸载它们，finally 中恢复原状态，保证正式安装不被测试污染。
    $script:savedAddins = @()
    foreach ($a in $excel.AddIns) {
        if ($a.Name -eq (Split-Path $xlam -Leaf) -and $a.FullName -ne $xlam) {
            try {
                $script:savedAddins += ,@($a.FullName, [bool]$a.Installed)
                $a.Installed = $false
            } catch {}
        }
    }
    # T24 配套（2026-12-04）：不走 AddIns 注册——同名已注册条目（如正式安装的 AddIns 副本）会让 AddIns.Add 永久 COMException，改为直接按工作簿加载 dist 产物（Workbook_Open 照常触发 AddinOpen，行为等价）
    $wbAddin = $excel.Workbooks.Open($xlam)
    Start-Sleep -Milliseconds 600

    # T28：VBA 侧 core 路径解析（dist 产物同目录 py\）
    $coreDirRun = [string]$excel.Run("'$xlam'!modConfig.CoreDir")
    Assert ($coreDirRun -eq $coreDir) "core 目录解析为 dist\py（实际: $coreDirRun）"

    # 1) 面板与历史工具栏清除（2026-12-06：Ribbon 唯一主界面，CommandBar 全部清除）
    $visible = [bool]$excel.Run("'$xlam'!modPanel.PanelVisible")
    Assert (-not $visible) "启动未自动弹出面板"
    $toolbarOk = $false
    foreach ($cb in $excel.CommandBars) {
        if ($cb.Name -eq "切割优化面板" -or $cb.Name -eq "切割优化工具栏") { $toolbarOk = $true; break }
    }
    Assert (-not $toolbarOk) "历史工具栏已清除（加载项选项卡无残留）"

    # 2) 中断链路（真实 taskkill 哑进程）
    $stopOk = [bool]$excel.Run("'$xlam'!modPanel.TestStopDummy")
    Assert $stopOk "中断按钮的 taskkill 链路可强杀进程"

    # T26：补丁主路径全程零新窗口 —— 记录优化前窗口数
    $winBefore = [int]$excel.Windows.Count

    # 3) 一键优化（T28：记录整链耗时，含 core/hidden 冷启动）
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $rc = [int]$excel.Run("'$xlam'!modPanel.TestRun")
    $sw.Stop()
    Write-Host ("INFO: 首次一键优化耗时 {0:N2}s（含冷启动）" -f $sw.Elapsed.TotalSeconds)
    $msg = [string]$excel.Run("'$xlam'!modPanel.TestLastMessage")
    Assert ($rc -eq 0) "一键优化返回 0（实际 $rc）"
    Assert ([string]::IsNullOrWhiteSpace($msg)) "一键优化无错误消息（实际: $msg）"
    # T30：契约簿/全局配置只读通路走常驻隐藏实例（BgAlive=True 才证明未回退主实例）
    $bgErr = [string]$excel.Run("'$xlam'!modBgApp.LastError")
    Assert ([bool]$excel.Run("'$xlam'!modBgApp.BgAlive")) "T30 隐藏实例已创建（后台簿未回退主实例；err=$bgErr）"

    foreach ($n in @("优化方案", "提料单", "汇总与告警")) {
        $ok = $false
        try { $null = $wb.Worksheets.Item($n); $ok = $true } catch {}
        Assert $ok "输出 sheet 存在: $n"
    }

    # 4) 输出中不得出现「新增」（程序写入口径：输入继承位置除外，见上方快照）
    $bad = @()
    foreach ($ws in $wb.Worksheets) {
        foreach ($addr in (Find-AllNewMarkers $ws)) {
            if ($script:inheritedNew -notcontains $addr) { $bad += $addr }
        }
    }
    Assert ($bad.Count -eq 0) ("输出工作簿无程序写入的「新增」标记" + $(if ($bad.Count) { "，命中: $($bad -join ',')" } else { "" }))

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

    # 6) 重新优化（同一工作簿再跑一次，验证全量重建覆盖 + 暖机耗时）
    $sw2 = [System.Diagnostics.Stopwatch]::StartNew()
    $rc2 = [int]$excel.Run("'$xlam'!modPanel.TestRun")
    $sw2.Stop()
    Write-Host ("INFO: 二次一键优化耗时 {0:N2}s（暖机）" -f $sw2.Elapsed.TotalSeconds)
    Assert ($rc2 -eq 0) "重新优化返回 0（实际 $rc2）"
    $plan = $wb.Worksheets.Item("优化方案")
    Assert ($plan.UsedRange.Rows.Count -gt 2) "重新优化后优化方案仍有数据"

    # 6.1) T23 版式引擎 A4 横版规范（版式规范唯一真相源 = cutter_layout.py）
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
        Assert ([string]$plan.Cells(1, 1).Font.Name -eq "微软雅黑") "全表微软雅黑（实际 $($plan.Cells(1, 1).Font.Name)）"
        # 数据一律按文本：型材名称行 H 列（锯缝）应为字符串
        Assert ($plan.Cells($gname.Row, 8).Value2 -is [string]) "锯缝值按文本写（实际类型 $($plan.Cells($gname.Row, 8).Value2.GetType().Name)）"
    }
    # 引擎行高常量：标题 46 / 表头 26 / 合计 30
    Assert ([double]$plan.rows(1).RowHeight -eq 46) "标题行高 46（实际 $($plan.rows(1).RowHeight)）"
    $hdr = $plan.Cells.Find("下料方案", $plan.Cells(1, 1), -4163, 2)
    if ($hdr) {
        Assert ([double]$plan.rows($hdr.Row).RowHeight -eq 26) "表头行高 26（实际 $($plan.rows($hdr.Row).RowHeight)）"
        $hbd = $false
        try { $hbd = [bool]$plan.Range("B$($hdr.Row):D$($hdr.Row)").MergeCells } catch {}
        Assert $hbd "表头行 B:D 已合并"
    }
    $sumR = $plan.Cells.Find("支数合计:", $plan.Cells(1, 1), -4163, 2)
    if ($sumR) {
        Assert ([double]$plan.rows($sumR.Row).RowHeight -eq 30) "合计行高 30（实际 $($plan.rows($sumR.Row).RowHeight)）"
        # 2026-11-30 定稿：A:E 合并标签、支数在 F、无「总原料」
        $sumMerged = $false
        try { $sumMerged = [bool]$plan.Range("A$($sumR.Row):E$($sumR.Row)").MergeCells } catch {}
        Assert $sumMerged "支数合计行 A:E 已合并"
        Assert ($null -eq ($plan.Cells.Find("总原料"))) "优化方案无「总原料」"
        Assert ([string]$plan.Cells($sumR.Row, 6).Value2 -ne "") "支数数据在 F 列（实际 $($plan.Cells($sumR.Row, 6).Value2)）"
        # T23 真机回归：利用率必须为文本整数百分比（数值+NumberFormat 会被引擎读成裸小数；小数口径用户不要）
        $uSum = [string]$plan.Cells($sumR.Row, 8).Value2
        Assert (($plan.Cells($sumR.Row, 8).Value2 -is [string]) -and ($uSum -match '^\d+%$')) "组利用率按文本整数百分比（实际 $uSum）"
        $bar1 = $plan.Cells.Find("1#", $plan.Cells(1, 1), -4163, 2)
        if ($bar1) {
            $uBar = [string]$plan.Cells($bar1.Row, 8).Value2
            Assert (($plan.Cells($bar1.Row, 8).Value2 -is [string]) -and ($uBar -match '^\d+%$')) "明细行利用率按文本整数百分比（实际 $uBar）"
            $gCell = $plan.Cells($bar1.Row, 7)
            Assert (([string]$gCell.HorizontalAlignment -eq -4152) -or ($gCell.HorizontalAlignment -eq "Right")) "余料列右对齐（实际 $($gCell.HorizontalAlignment)）"
        }
    }
    # 组间空白行（第二个组头上一行）：行高 10、A:H 合并、无边框无底纹。
    # 注意：不用 FindNext（它复用最近一次 Find 的条件，中间插入的 Find 会带偏），
    # 改用 Find 的 After 参数定位下一个组头；合并区边框查询在空边框时返回值
    # 不可靠（COM 对合并空边框返回 xlContinuous），边框正确性由 Python 引擎测试覆盖。
    $gname2 = $null
    if ($gname) { try { $gname2 = $plan.Cells.Find("型材名称:", $gname, -4163, 2) } catch {} }
    if ($gname2) {
        $sep = $gname2.Row - 1
        $sepMerged = $false
        try { $sepMerged = [bool]$plan.Range("A${sep}:H${sep}").MergeCells } catch {}
        Assert $sepMerged "组间空白行 A:H 已合并"
        Assert ([double]$plan.rows($sep).RowHeight -eq 10) "组间空白行行高 10（实际 $($plan.rows($sep).RowHeight)）"
    }
    # 零填充：全表 Interior 均为无填充（COM 无填充 = -4142，用线代替底色）
    $fillBad = 0
    foreach ($cell in $plan.UsedRange.Cells) {
        if ($cell.Interior.ColorIndex -ne -4142) { $fillBad++ }
    }
    Assert ($fillBad -eq 0) "全表零填充（非空填充单元格 $fillBad 个）"
    # 打印设置：A4 横版、fitToWidth=1、水平居中、标题行 1:1、右页脚页码
    Assert ($plan.PageSetup.PaperSize -eq 9) "A4 纸型 paperSize=9（实际 $($plan.PageSetup.PaperSize)）"
    # 2026-11-30 口径统一：列宽=Excel 界面列宽值（VBA 按 LAYOUT_COLW 在用户簿内落点）
    Assert ([math]::Round([double]$plan.Columns("E").ColumnWidth, 2) -eq 8) "E 列宽 8（实际 $($plan.Columns('E').ColumnWidth)）"
    Assert ([math]::Round([double]$plan.Columns("F").ColumnWidth, 2) -eq 6) "F 列宽 6（实际 $($plan.Columns('F').ColumnWidth)）"
    Assert ([math]::Round([double]$plan.Columns("H").ColumnWidth, 2) -eq 8) "H 列宽 8（实际 $($plan.Columns('H').ColumnWidth)）"
    $bcW = [double]$plan.Columns("B").ColumnWidth + [double]$plan.Columns("C").ColumnWidth
    Assert (($bcW -ge 80) -and ($bcW -le 90)) "B:C 总宽 80~90（实际 $bcW）"
    Assert ($plan.PageSetup.Orientation -eq 2) "横向打印（实际 $($plan.PageSetup.Orientation)）"
    Assert (-not [bool]$plan.PageSetup.Zoom) "缩放关闭（fitToPage 生效）"
    Assert ($plan.PageSetup.FitToPagesWide -eq 1) "fitToWidth=1（实际 $($plan.PageSetup.FitToPagesWide)）"
    Assert ([bool]$plan.PageSetup.CenterHorizontally) "水平居中"
    Assert ([string]$plan.PageSetup.PrintTitleRows -eq "`$1:`$1") "打印标题行 1:1（实际 $($plan.PageSetup.PrintTitleRows)）"
    Assert ([string]$plan.PageSetup.PrintArea -match '\$A\$1:\$H\$') "打印区域 A1:H（实际 $($plan.PageSetup.PrintArea)）"
    Assert ([string]$plan.PageSetup.RightFooter -match "第 &P 页") "右页脚页码（实际 $($plan.PageSetup.RightFooter)）"

    # T26 断言：补丁主路径（零窗口 / 无 LAYOUT_COLW / TEMP 无 layout_* / 协议版本）
    Assert ([int]$excel.Windows.Count -eq $winBefore) "优化全程 Windows.Count 不变（前 $winBefore 后 $($excel.Windows.Count)）"
    $hasColw = $false
    foreach ($nm in $plan.Names) { if ($nm.Name -like "*LAYOUT_COLW") { $hasColw = $true } }
    Assert (-not $hasColw) "补丁路径无 LAYOUT_COLW 定义名"
    $tempLayout = @(Get-ChildItem "$env:TEMP\切割优化二创\layout_*" -ErrorAction SilentlyContinue)
    Assert ($tempLayout.Count -eq 0) "TEMP 无 layout_* 残留（实际 $($tempLayout.Count) 项）"
    $verFile = Join-Path $dir "version.txt"
    $pVer = Start-Process -FilePath $exe -ArgumentList "--version" -Wait -PassThru `
        -RedirectStandardOutput $verFile
    $verOut = (Get-Content $verFile -ErrorAction SilentlyContinue | Select-Object -First 1)
    Assert ($pVer.ExitCode -eq 0) "exe --version 退出码 0（实际 $($pVer.ExitCode)）"
    Assert ("$verOut" -eq "1.1") "exe --version 输出 1.1（实际 $verOut）"
    $wsAlerts = $plan.Parent.Worksheets.Item("汇总与告警")
    $fbAlert = ""
    foreach ($c in $wsAlerts.UsedRange.Cells) { if ([string]$c.Value2 -match "退回旧版式") { $fbAlert += [string]$c.Value2 } }
    Assert ($fbAlert -eq "") "无版式回退告警（实际 $fbAlert）"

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

    # 8.5) 归并数据：重复行数量累加、空行清除、角度归一、自动备份（2026-11-29 新功能）
    if ($wsT2) {
        $wsT2.Activate()
        # 模拟粘贴数据：11 行（含 1 空行、角度 90.0-90.0 与 90-90 混写），期望 7190x2 8860x4 11140x4
        $mrows = @(
            @("950 大板", "950 大板", 7190, 1, "90.0-90.0", "A000油漆/灰"),
            @("950 大板", "950 大板", 8860, 1, "90-90", "A000油漆/灰"),
            @("", "", "", "", "", ""),
            @("950 大板", "950 大板", 7190, 1, "90.0-90.0", "A000油漆/灰"),
            @("950 大板", "950 大板", 8860, 1, "90.0-90.0", "A000油漆/灰"),
            @("950 大板", "950 大板", 8860, 1, "90-90", "A000油漆/灰"),
            @("950 大板", "950 大板", 11140, 1, "90.0-90.0", "A000油漆/灰"),
            @("950 大板", "950 大板", 8860, 1, "90-90", "A000油漆/灰"),
            @("950 大板", "950 大板", 11140, 1, "90.0-90.0", "A000油漆/灰"),
            @("950 大板", "950 大板", 11140, 1, "90-90", "A000油漆/灰"),
            @("950 大板", "950 大板", 11140, 1, "90.0-90.0", "A000油漆/灰")
        )
        $mvals = New-Object 'object[,]' $mrows.Count, 6
        for ($i = 0; $i -lt $mrows.Count; $i++) {
            for ($c = 0; $c -lt 6; $c++) {
                $mv = $mrows[$i][$c]
                if ($mv -is [int]) { $mv = [double]$mv }
                $mvals[$i, $c] = $mv
            }
        }
        $wsT2.Range("A2").Resize($mrows.Count, 6).Value2 = $mvals
        $mergeMsg = ""
        try { $mergeMsg = [string]$excel.Run("'$xlam'!modData.MergeInputRows", $true) } catch { $mergeMsg = "ERR: $($_.Exception.Message)" }
        Assert ($mergeMsg -match "归并完成") "归并数据执行成功（实际: $mergeMsg）"
        # 归并后保留 3 行：数量 2/4/4，按首次出现顺序
        $mgot = @()
        for ($r = 2; $r -le 6; $r++) {
            $mgot += ("{0}|{1}" -f [string]$wsT2.Cells($r, 3).Value2, [string]$wsT2.Cells($r, 4).Value2)
        }
        Assert (($mgot[0] -eq "7190|2") -and ($mgot[1] -eq "8860|4") -and ($mgot[2] -eq "11140|4")) "归并结果 7190x2/8860x4/11140x4（实际: $($mgot[0..2] -join ' ')）"
        Assert ([string]::IsNullOrWhiteSpace([string]$wsT2.Cells(5, 1).Value2)) "归并后多余行已删除（第 5 行为空）"
        $mBk = $null
        foreach ($s in $wbT.Worksheets) {
            if ($s.Name -like "型材汇总_*归并前_*") { $mBk = $s; break }
        }
        Assert ($null -ne $mBk) "归并前备份表已生成"
        if ($mBk) {
            Assert ([string]$mBk.Cells(2, 1).Value2 -eq "950 大板") "备份表内容原样保留"
        }

        # 8.6) 归并数据 2：角度杂散前缀剥离 + 去 .0 + 同长度不同角度不误并（2026-11-29 真机反馈）
        $mrows2 = @(
            @("轮廓", "轮廓", 849.14, 35, "180.0_135.0-180.0_45.0", ""),
            @("轮廓", "轮廓", 861.14, 45, "180.0_135.0-180.0_45.0", ""),
            @("轮廓", "轮廓", 964.14, 71, "180.0_135.0-180.0_45.0", ""),
            @("轮廓", "轮廓", 964.14, 29, "135.0-135.0", ""),
            @("轮廓", "轮廓", 849.14, 17, "135.0-135.0", ""),
            @("轮廓", "轮廓", 861.14, 5, "135.0-135.0", ""),
            @("轮廓", "轮廓", 748.14, 3, "180.0_135.0-180.0_45.0", ""),
            @("轮廓", "轮廓", 407.14, 2, "180.0_135.0-180.0_45.0", "")
        )
        $mvals2 = New-Object 'object[,]' $mrows2.Count, 6
        for ($i = 0; $i -lt $mrows2.Count; $i++) {
            for ($c = 0; $c -lt 6; $c++) {
                $mv = $mrows2[$i][$c]
                if ($mv -is [int]) { $mv = [double]$mv }
                $mvals2[$i, $c] = $mv
            }
        }
        $wsT2.Range("A2").Resize($mrows2.Count, 6).Value2 = $mvals2
        $mergeMsg2 = ""
        try { $mergeMsg2 = [string]$excel.Run("'$xlam'!modData.MergeInputRows", $true) } catch { $mergeMsg2 = "ERR: $($_.Exception.Message)" }
        Assert ($mergeMsg2 -match "归并完成") "归并 2 执行成功（实际: $mergeMsg2）"
        $mexp = @("849.14|35|135-45", "861.14|45|135-45", "964.14|71|135-45", "964.14|29|135-135", "849.14|17|135-135", "861.14|5|135-135", "748.14|3|135-45", "407.14|2|135-45")
        $mgot2 = @()
        for ($r = 2; $r -le 10; $r++) {
            $mgot2 += ("{0}|{1}|{2}" -f [string]$wsT2.Cells($r, 3).Value2, [string]$wsT2.Cells($r, 4).Value2, [string]$wsT2.Cells($r, 5).Value2)
        }
        $seqOk = $true
        for ($i = 0; $i -lt $mexp.Count; $i++) {
            if ($mgot2[$i] -ne $mexp[$i]) { $seqOk = $false; break }
        }
        Assert $seqOk "归并 2 结果与角度清洗正确（实际: $($mgot2[0..7] -join ' ')）"
        Assert ([string]::IsNullOrWhiteSpace([string]$wsT2.Cells(10, 1).Value2)) "归并 2 多余行已删除（第 10 行为空）"
        $angleBad = $false
        foreach ($txt in $mgot2) {
            if ($txt -match "_" -or $txt -match "\.0") { $angleBad = $true }
        }
        Assert (-not $angleBad) "角度列无杂散前缀与 .0 尾巴"
    }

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

    # 收口批次：保存前自动备份（预置 12 份假备份，验证保留最近 10 份）
    for ($i = 0; $i -lt 12; $i++) {
        $fake = Join-Path $cfgDir ("全局配置_备份_20200101_0000{0:D2}.xlsx" -f $i)
        Copy-Item $prim $fake -Force
    }

    $wErr = [string]$excel.Run("'$xlam'!modGlobalConfig.TestWriteParam", "锯缝", "7")
    Assert ([string]::IsNullOrWhiteSpace($wErr)) "写入全局参数无错误（实际: $wErr）"
    [void]$excel.Run("'$xlam'!modGlobalConfig.TestWriteParam", "余料阈值", "800")
    $gotKerf = [string]$excel.Run("'$xlam'!modGlobalConfig.TestReadParam", "锯缝")
    Assert ($gotKerf -eq "7") "全局参数写后可读回（实际: $gotKerf）"

    # 收口批次：备份保留 10 份；最新备份是第二次保存前的快照（锯缝=7）
    $baks = @(Get-ChildItem $cfgDir -Filter "全局配置_备份_*.xlsx" | Sort-Object Name)
    Assert ($baks.Count -eq 10) "配置备份保留最近 10 份（实际 $($baks.Count)）"
    $newestBak = $baks[$baks.Count - 1]
    $bakWb = $excel.Workbooks.Open($newestBak.FullName)
    $wsBak = Get-Sheet $bakWb "参数"
    $bakKerf = ""
    if ($wsBak) {
        for ($r = 1; $r -le 30; $r++) {
            if ([string]$wsBak.Cells($r, 1).Value2 -eq "锯缝") { $bakKerf = [string]$wsBak.Cells($r, 2).Value2; break }
        }
    }
    $bakWb.Close($false)
    Assert ($bakKerf -eq "7") "最新备份保留保存前的值（期望 7，实际 $bakKerf）"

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

    # T27 长尾：整规格断货/恢复（独立测试簿，不污染演示数据）
    $bulkWb = $excel.Workbooks.Add()
    $wsSpec = $bulkWb.Worksheets.Add()
    $wsSpec.Name = "规格库"
    $wsSpec.Cells(1, 1).Value2 = "规格"
    $wsSpec.Cells(1, 2).Value2 = "来料长度"
    $wsSpec.Cells(1, 3).Value2 = "状态"
    $wsSpec.Cells(1, 4).Value2 = "备注"
    $wsSpec.Cells(2, 1).Value2 = "TEST-SPEC"; $wsSpec.Cells(2, 2).Value2 = "6000"; $wsSpec.Cells(2, 3).Value2 = "在售"
    $wsSpec.Cells(3, 1).Value2 = "TEST-SPEC"; $wsSpec.Cells(3, 2).Value2 = "6500"; $wsSpec.Cells(3, 3).Value2 = "在售"
    $wsSpec.Cells(4, 1).Value2 = "OTHER"; $wsSpec.Cells(4, 2).Value2 = "6000"; $wsSpec.Cells(4, 3).Value2 = "在售"
    $bulkWb.Activate()
    $out = [string]$excel.Run("'$xlam'!modConfigUI.TestBulkSetSpec", "TEST-SPEC", "断货", $true)
    Assert ($out -eq "2|断货|断货|在售") "整规格断货：命中2行、状态正确、不影响其他规格（实际: $out）"
    $back = [string]$excel.Run("'$xlam'!modConfigUI.TestBulkSetSpec", "TEST-SPEC", "在售", $false)
    Assert ($back -eq "2|在售|在售|在售") "整规格恢复：命中2行且状态回到在售（实际: $back）"
    $bulkWb.Close($false)

    # T30：加载项关闭必须释放隐藏实例（防 EXCEL 进程残留）
    $excel.Run("'$xlam'!modPanel.AddinClose") | Out-Null
    Assert (-not [bool]$excel.Run("'$xlam'!modBgApp.BgAlive")) "AddinClose 后隐藏实例已释放"
}
catch {
    Write-Host "FAIL: 运行异常: $($_.Exception.Message)"
    $script:failures.Add($_.Exception.Message)
}
finally {
    try { $excel.Run("'$xlam'!modPanel.AddinClose") } catch {}
    if ($wbAddin) { try { $wbAddin.Close($false) } catch {} }
    foreach ($saved in $script:savedAddins) {
        try {
            foreach ($a in $excel.AddIns) {
                if ($a.FullName -eq $saved[0]) { $a.Installed = $saved[1]; break }
            }
        } catch {}
    }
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
