param()

# 收口批次：exe 回退演练（T28 core 缺失时自动走 GUI exe）
# 仅测试用：临时改名 py 目录 → 隐藏 Excel 跑一键优化 → 断言 CoreDir 为空且求解成功 → 无条件恢复。
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$distPy = Join-Path $root "dist\py"
$addinPy = Join-Path $env:APPDATA "Microsoft\AddIns\py"
$distXlam = Join-Path $root "dist\切割优化V2010二创.xlam"
$demo = Join-Path $root "bench\端到端演示.xlsx"
$runDir = Join-Path $root "build\fallback_run"

if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw "回退演练需要先关闭所有 Excel（包括本机正在使用的会话）"
}
if (-not (Test-Path $distXlam)) { throw "缺少 dist xlam: $distXlam" }
if (-not (Test-Path (Join-Path $distPy "core\entry_exe.py"))) { throw "缺少 dist\py 内核，先跑 build_core.ps1" }
if (-not (Test-Path $demo)) { throw "缺少演示工作簿: $demo" }

New-Item -ItemType Directory -Force -Path $runDir | Out-Null
Copy-Item $demo (Join-Path $runDir "g0_demo.xlsx") -Force

$excel = $null
$wb = $null
$wbAddin = $null
$restore = @()          # @{ from; to } 逆序恢复
$savedAddins = @()      # 同名已安装加载项的原状态
$ok = $false

try {
    # 1) 移走两处 py，强制走 exe 通道
    Rename-Item $distPy "$distPy.off"
    $restore += @{ from = "$distPy.off"; to = $distPy }
    if (Test-Path $addinPy) {
        Rename-Item $addinPy "$addinPy.off"
        $restore += @{ from = "$addinPy.off"; to = $addinPy }
    }

    # 2) 隐藏 Excel 会话（复用 test_addin 的同名加载项处理）
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $xlamName = Split-Path $distXlam -Leaf
    foreach ($a in $excel.AddIns) {
        if ($a.Name -eq $xlamName -and $a.FullName -ne $distXlam -and $a.Installed) {
            $savedAddins += @{ full = $a.FullName; installed = $true }
            $a.Installed = $false
        }
    }

    $wb = $excel.Workbooks.Open((Join-Path $runDir "g0_demo.xlsx"))
    $wbAddin = $excel.Workbooks.Open($distXlam)
    Start-Sleep -Milliseconds 600

    $coreDir = [string]$excel.Run("'$distXlam'!modConfig.CoreDir")
    if ($coreDir -ne "") { throw "回退演练失败：CoreDir 应为空，实际 '$coreDir'" }

    $rc = [int]$excel.Run("'$distXlam'!modPanel.TestRun")
    if ($rc -ne 0) { throw "回退演练失败：TestRun 返回 $rc" }
    $msg = [string]$excel.Run("'$distXlam'!modPanel.TestLastMessage")
    if (-not [string]::IsNullOrWhiteSpace($msg)) { throw "回退演练失败：$msg" }

    foreach ($name in @("优化方案", "提料单", "汇总与告警")) {
        $found = $false
        foreach ($ws in $wb.Worksheets) { if ($ws.Name -eq $name) { $found = $true; break } }
        if (-not $found) { throw "回退演练失败：缺少输出表 '$name'" }
    }

    $ok = $true
    Write-Host "FALLBACK DRILL PASS：py 目录缺失时 CoreDir 为空，exe 通道求解成功"
}
catch {
    Write-Host "FALLBACK DRILL FAIL：$($_.Exception.Message)"
}
finally {
    # 3) 关簿、还原已安装状态、退出 Excel
    try { if ($excel -ne $null) { $excel.Run("'$distXlam'!modPanel.AddinClose") | Out-Null } } catch { }
    try { if ($wbAddin -ne $null) { $wbAddin.Close($false) } } catch { }
    try { if ($wb -ne $null) { $wb.Close($false) } } catch { }
    if ($excel -ne $null) {
        foreach ($s in $savedAddins) {
            foreach ($a in $excel.AddIns) {
                if ($a.FullName -eq $s.full -and $s.installed) {
                    try { $a.Installed = $true } catch { }
                }
            }
        }
        try { $excel.Quit() } catch { }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # 4) 无条件恢复 py 目录（逆序）
    for ($i = $restore.Count - 1; $i -ge 0; $i--) {
        $m = $restore[$i]
        if (Test-Path $m.from) {
            Rename-Item $m.from $m.to -ErrorAction Stop
        }
    }
}

if ($ok) { exit 0 } else { exit 1 }
