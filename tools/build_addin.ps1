param(
    [string]$OutPath = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if (-not $OutPath) { $OutPath = Join-Path $root "dist\切割优化V2010二创.xlam" }
$vba = Join-Path $root "vba"
$tmp = Join-Path $root "build\tmp"
$forms = Join-Path $vba "forms"   # 窗体事件源码（受 git 跟踪；build/tmp 仅作临时目录）

# 收口批次：构建前编码守卫（阻断）
$encCheck = Join-Path $PSScriptRoot "check_encoding.ps1"
if (-not (Test-Path $encCheck)) { throw "缺少编码守卫: $encCheck" }
& $encCheck
if ($LASTEXITCODE -ne 0) { throw "编码校验未通过，构建中止" }

function New-Ctl($container, [string]$progId, [string]$name, $l, $t, $w, $h) {
    $c = $container.Controls.Add($progId)
    $c.Name = $name
    $c.Left = $l
    $c.Top = $t
    $c.Width = $w
    $c.Height = $h
    return $c
}

function Add-CustomUI([string]$xlamPath, [string]$xmlPath) {
    if (-not (Test-Path $xmlPath)) { throw "缺少 Ribbon 定义文件: $xmlPath" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    Add-Type -AssemblyName System.IO.Compression
    $zip = [System.IO.Compression.ZipFile]::Open($xlamPath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $partName = "customUI/customUI.xml"
        $old = $zip.GetEntry($partName)
        if ($old) { $old.Delete() }
        $entry = $zip.CreateEntry($partName)
        $out = $entry.Open()
        try {
            $bytes = [System.IO.File]::ReadAllBytes($xmlPath)
            $out.Write($bytes, 0, $bytes.Length)
        } finally { $out.Close() }

        $relsEntry = $zip.GetEntry("_rels/.rels")
        if (-not $relsEntry) { throw "加载项包缺少 _rels/.rels" }
        $sr = New-Object System.IO.StreamReader($relsEntry.Open())
        try { $rels = $sr.ReadToEnd() } finally { $sr.Close() }
        if (-not $rels.Contains($partName)) {
            $rels = $rels -replace "</Relationships>", ('<Relationship Id="rIdCustomUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="' + $partName + '"/></Relationships>')
            $relsEntry.Delete()
            $newRels = $zip.CreateEntry("_rels/.rels")
            $sw = New-Object System.IO.StreamWriter($newRels.Open(), (New-Object System.Text.UTF8Encoding($false)))
            try { $sw.Write($rels) } finally { $sw.Close() }
        }
        Write-Host "customUI injected: $partName"
    } finally {
        $zip.Dispose()
    }
}


$excel = $null
$wb = $null
try {
    New-Item -ItemType Directory -Force -Path (Split-Path $OutPath) | Out-Null

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $wb = $excel.Workbooks.Add()
    $proj = $wb.VBProject

    # ---------- UserForm ----------
    for ($i = $proj.VBComponents.Count; $i -ge 1; $i--) {
        $comp = $proj.VBComponents.Item($i)
        if ($comp.Name -eq "frmOptimize") { $proj.VBComponents.Remove($comp) }
    }
    $form = $proj.VBComponents.Add(3)   # vbext_ct_MSForm
    $form.Name = "frmOptimize"
    try { $form.Properties.Item("Caption").Value = "切割优化 V2010 二创" } catch {}
    try { $form.Properties.Item("Width").Value = 430 } catch {}
    try { $form.Properties.Item("Height").Value = 420 } catch {}
    try { $form.Properties.Item("StartUpPosition").Value = 1 } catch {}

    $lblTitle = New-Ctl $form.Designer "Forms.Label.1" "lblTitle" 12 8 400 24
    $lblTitle.Caption = "切割优化 V2010 二创"

    $lblHint = New-Ctl $form.Designer "Forms.Label.1" "lblHint" 12 34 400 16
    $lblHint.Caption = "当前工作簿：读取「型材需求」→ 优化 → 写回「优化方案 / 提料单 / 汇总与告警」"

    # 参数区已移除（用户 2026-11-28）：参数统一在配置中心维护，面板仅作运行监视
    $btnOptimize = New-Ctl $form.Designer "Forms.CommandButton.1" "btnOptimize" 12 58 110 32
    $btnOptimize.Caption = "一键优化"

    $btnStop = New-Ctl $form.Designer "Forms.CommandButton.1" "btnStop" 128 58 80 32
    $btnStop.Caption = "中断"
    $btnStop.Enabled = $false

    $btnResult = New-Ctl $form.Designer "Forms.CommandButton.1" "btnResult" 214 58 90 32
    $btnResult.Caption = "查看结果"
    $btnParams = New-Ctl $form.Designer "Forms.CommandButton.1" "btnParams" 310 58 100 32
    $btnParams.Caption = "参数表"

    $btnHelp = New-Ctl $form.Designer "Forms.CommandButton.1" "btnHelp" 12 96 80 24
    $btnHelp.Caption = "使用说明"
    $btnClose = New-Ctl $form.Designer "Forms.CommandButton.1" "btnClose" 320 96 90 24
    $btnClose.Caption = "关闭"

    $lblProgressBg = New-Ctl $form.Designer "Forms.Label.1" "lblProgressBg" 12 128 400 18
    $lblProgressBg.Caption = ""
    $lblProgressBg.BackColor = 15132390
    $lblProgressBg.BorderStyle = 1

    $lblProgress = New-Ctl $form.Designer "Forms.Label.1" "lblProgress" 12 128 0 18
    $lblProgress.Caption = ""
    $lblProgress.BackColor = 13924352
    $lblProgress.BorderStyle = 0

    $lblStatus = New-Ctl $form.Designer "Forms.Label.1" "lblStatus" 12 152 400 18
    $lblStatus.Caption = "就绪"

    $txtLog = New-Ctl $form.Designer "Forms.TextBox.1" "txtLog" 12 174 400 210
    $txtLog.MultiLine = $true
    $txtLog.WordWrap = $true
    $txtLog.ScrollBars = 2
    $txtLog.Locked = $true
    $txtLog.BackColor = 16777215

    $form.CodeModule.AddFromString((Get-Content -Raw -Encoding UTF8 (Join-Path $forms "frmOptimize.code.txt")))

    # ---------- 配置中心 UserForm ----------
    for ($i = $proj.VBComponents.Count; $i -ge 1; $i--) {
        $comp = $proj.VBComponents.Item($i)
        if ($comp.Name -eq "frmConfig") { $proj.VBComponents.Remove($comp) }
    }
    $form2 = $proj.VBComponents.Add(3)   # vbext_ct_MSForm
    $form2.Name = "frmConfig"
    try { $form2.Properties.Item("Caption").Value = "配置中心" } catch {}
    try { $form2.Properties.Item("Width").Value = 470 } catch {}
    try { $form2.Properties.Item("Height").Value = 500 } catch {}
    try { $form2.Properties.Item("StartUpPosition").Value = 1 } catch {}

    $lblTitle2 = New-Ctl $form2.Designer "Forms.Label.1" "lblTitle" 12 8 300 20
    $lblTitle2.Caption = "配置中心"

    $lblSource = New-Ctl $form2.Designer "Forms.Label.1" "lblSource" 12 30 440 14
    $lblSource.Caption = "来源："

    $btnTabParam = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnTabParam" 12 50 88 22
    $btnTabParam.Caption = "参数"
    $btnTabSpec = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnTabSpec" 104 50 88 22
    $btnTabSpec.Caption = "规格库"
    $btnTabWeight = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnTabWeight" 196 50 88 22
    $btnTabWeight.Caption = "米重表"

    $fraBody = New-Ctl $form2.Designer "Forms.Frame.1" "fraBody" 12 78 442 300
    $fraBody.Caption = "参数（全局默认值）"

    $lblP_Mode = New-Ctl $fraBody "Forms.Label.1" "lblP_Mode" 14 24 54 14
    $lblP_Mode.Caption = "模式"
    $cboP_Mode = New-Ctl $fraBody "Forms.ComboBox.1" "cboP_Mode" 72 22 120 18
    $cboP_Mode.Style = 2
    # 候选在 modConfigUI.InitForm 运行时填充（设计期 AddItem 不随 .frx 持久化，2026-11-28 真机反馈候选为空）
    # 显示中文标签，存储值仍为 spec/fixed/variable（modConfigUI.NormalizeMode 映射）

    $lblP_Kerf = New-Ctl $fraBody "Forms.Label.1" "lblP_Kerf" 14 50 54 14
    $lblP_Kerf.Caption = "锯缝"
    $txtP_Kerf = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Kerf" 72 48 70 18

    $lblP_Remnant = New-Ctl $fraBody "Forms.Label.1" "lblP_Remnant" 14 76 54 14
    $lblP_Remnant.Caption = "余料阈值"
    $txtP_Remnant = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Remnant" 72 74 70 18

    $lblP_Stock = New-Ctl $fraBody "Forms.Label.1" "lblP_Stock" 14 102 54 14
    $lblP_Stock.Caption = "来料长度"
    $txtP_Stock = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Stock" 72 100 330 18

    $lblP_Min = New-Ctl $fraBody "Forms.Label.1" "lblP_Min" 14 128 54 14
    $lblP_Min.Caption = "最小长"
    $txtP_Min = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Min" 72 126 70 18

    $lblP_Max = New-Ctl $fraBody "Forms.Label.1" "lblP_Max" 14 154 54 14
    $lblP_Max.Caption = "最大长"
    $txtP_Max = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Max" 72 152 70 18

    $lblP_Step = New-Ctl $fraBody "Forms.Label.1" "lblP_Step" 14 180 54 14
    $lblP_Step.Caption = "步长"
    $txtP_Step = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Step" 72 178 70 18

    $lblP_Slots = New-Ctl $fraBody "Forms.Label.1" "lblP_Slots" 14 206 54 14
    $lblP_Slots.Caption = "槽位数"
    $txtP_Slots = New-Ctl $fraBody "Forms.TextBox.1" "txtP_Slots" 72 204 70 18

    # 项目名称/编号参数已移除（用户 2026-11-28：从来不用）

    $lblPHint = New-Ctl $fraBody "Forms.Label.1" "lblPHint" 14 262 410 14
    $lblPHint.Caption = "* 留空 = 使用内置默认（规格选型 / 锯缝 5 / 余料 500）；参数项随模式显隐"

    $lstSpec = New-Ctl $fraBody "Forms.ListBox.1" "lstSpec" 14 22 412 132
    $lstSpec.ColumnCount = 4

    $lblS_Spec = New-Ctl $fraBody "Forms.Label.1" "lblS_Spec" 14 160 32 14
    $lblS_Spec.Caption = "规格"
    $txtS_Spec = New-Ctl $fraBody "Forms.TextBox.1" "txtS_Spec" 50 158 110 18

    $lblS_StockLen = New-Ctl $fraBody "Forms.Label.1" "lblS_StockLen" 168 160 56 14
    $lblS_StockLen.Caption = "来料长度"
    $txtS_StockLen = New-Ctl $fraBody "Forms.TextBox.1" "txtS_StockLen" 228 158 64 18

    $lblS_Status = New-Ctl $fraBody "Forms.Label.1" "lblS_Status" 300 160 32 14
    $lblS_Status.Caption = "状态"
    $txtS_Status = New-Ctl $fraBody "Forms.TextBox.1" "txtS_Status" 336 158 90 18

    $lblS_Remark = New-Ctl $fraBody "Forms.Label.1" "lblS_Remark" 14 186 32 14
    $lblS_Remark.Caption = "备注"
    $txtS_Remark = New-Ctl $fraBody "Forms.TextBox.1" "txtS_Remark" 50 184 230 18

    $btnS_Add = New-Ctl $fraBody "Forms.CommandButton.1" "btnS_Add" 14 212 70 22
    $btnS_Add.Caption = "新增"
    $btnS_Update = New-Ctl $fraBody "Forms.CommandButton.1" "btnS_Update" 90 212 70 22
    $btnS_Update.Caption = "修改"
    $btnS_Delete = New-Ctl $fraBody "Forms.CommandButton.1" "btnS_Delete" 166 212 70 22
    $btnS_Delete.Caption = "删除"
    $btnS_ToggleSpec = New-Ctl $fraBody "Forms.CommandButton.1" "btnS_ToggleSpec" 242 212 90 22
    $btnS_ToggleSpec.Caption = "整规格切换"

    $lblSHint = New-Ctl $fraBody "Forms.Label.1" "lblSHint" 14 242 410 14
    $lblSHint.Caption = "先选中一行；右键或按钮把该规格所有长度一起切换在售/断货"

    $lstWeight = New-Ctl $fraBody "Forms.ListBox.1" "lstWeight" 14 22 412 150
    $lstWeight.ColumnCount = 2

    $lblW_Spec = New-Ctl $fraBody "Forms.Label.1" "lblW_Spec" 14 180 32 14
    $lblW_Spec.Caption = "规格"
    $txtW_Spec = New-Ctl $fraBody "Forms.TextBox.1" "txtW_Spec" 50 178 140 18

    $lblW_Weight = New-Ctl $fraBody "Forms.Label.1" "lblW_Weight" 198 180 32 14
    $lblW_Weight.Caption = "米重"
    $txtW_Weight = New-Ctl $fraBody "Forms.TextBox.1" "txtW_Weight" 234 178 70 18

    $btnW_Add = New-Ctl $fraBody "Forms.CommandButton.1" "btnW_Add" 14 208 70 22
    $btnW_Add.Caption = "新增"
    $btnW_Update = New-Ctl $fraBody "Forms.CommandButton.1" "btnW_Update" 90 208 70 22
    $btnW_Update.Caption = "修改"
    $btnW_Delete = New-Ctl $fraBody "Forms.CommandButton.1" "btnW_Delete" 166 208 70 22
    $btnW_Delete.Caption = "删除"

    $lblWHint = New-Ctl $fraBody "Forms.Label.1" "lblWHint" 242 212 180 14
    $lblWHint.Caption = "kg/m；缺米重则总重留空"

    $lblTip = New-Ctl $form2.Designer "Forms.Label.1" "lblTip" 12 384 442 30
    $lblTip.Caption = ""
    $lblTip.AutoSize = $false
    $lblTip.WordWrap = $true

    $btnSaveGlobal = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnSaveGlobal" 12 420 120 30
    $btnSaveGlobal.Caption = "保存全局配置"
    $btnApplyBook = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnApplyBook" 138 420 130 30
    $btnApplyBook.Caption = "应用到当前工作簿"
    $btnOpenFile = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnOpenFile" 274 420 110 30
    $btnOpenFile.Caption = "打开配置表"
    $btnClose2 = New-Ctl $form2.Designer "Forms.CommandButton.1" "btnClose" 390 420 64 30
    $btnClose2.Caption = "关闭"

    $form2.CodeModule.AddFromString((Get-Content -Raw -Encoding UTF8 (Join-Path $forms "frmConfig.code.txt")))

    # ---------- 模块导入 ----------
    $modules = @("modConfig", "modContext", "modRunner", "modData", "modApply", "modLayout", "JsonConverter", "modGlobalConfig", "modBgApp", "modPanel", "modConfigUI", "modRibbon", "modNotify")
    foreach ($m in $modules) {
        $path = Join-Path $vba "$m.bas"
        if (-not (Test-Path $path)) { throw "缺少模块文件: $path" }
        for ($i = $proj.VBComponents.Count; $i -ge 1; $i--) {
            $comp = $proj.VBComponents.Item($i)
            if ($comp.Name -eq $m) { $proj.VBComponents.Remove($comp) }
        }
        [void]$proj.VBComponents.Import($path)
        Write-Host "imported: $m"
    }

    # ---------- ThisWorkbook ----------
    $this = $proj.VBComponents.Item("ThisWorkbook")
    if ($this.CodeModule.CountOfLines -gt 0) {
        $this.CodeModule.DeleteLines(1, $this.CodeModule.CountOfLines)
    }
    $this.CodeModule.AddFromString((Get-Content -Raw -Encoding UTF8 (Join-Path $forms "ThisWorkbook.code.txt")))

    # ---------- 保存为加载项 ----------
    if (Test-Path $OutPath) { Remove-Item $OutPath -Force }
    $wb.SaveAs($OutPath, 55)   # xlAddIn
    $wb.Close($false)
    $wb = $null

    # 注入 Ribbon customUI（OPC 包部件 + 关系）；须在 Excel 关闭工作簿后写包
    Add-CustomUI $OutPath (Join-Path $vba "customUI.xml")
    Write-Host "SAVED: $OutPath  size=$((Get-Item $OutPath).Length)"
}
finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
}
