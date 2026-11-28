param(
    [string]$SourceXlam = "f:\cutting_stock_dev\dist\切割优化V2010二创.xlam",
    [string]$SourceExe = "f:\cutting_stock_dev\dist\切割优化V2010二创.exe"
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path $SourceXlam)) { throw "缺少加载项: $SourceXlam" }
if (-not (Test-Path $SourceExe)) { throw "缺少求解器: $SourceExe" }

$addins = Join-Path $env:APPDATA "Microsoft\AddIns"
New-Item -ItemType Directory -Force -Path $addins | Out-Null
$dstXlam = Join-Path $addins (Split-Path $SourceXlam -Leaf)
$dstExe = Join-Path $addins (Split-Path $SourceExe -Leaf)

Copy-Item $SourceXlam $dstXlam -Force
Copy-Item $SourceExe $dstExe -Force
Write-Host "copied: $dstXlam"
Write-Host "copied: $dstExe"

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $ai = $null
    foreach ($a in $excel.AddIns) {
        if ($a.FullName -eq $dstXlam) { $ai = $a; break }
    }
    if (-not $ai) {
        # 同名但路径不同的旧条目先卸载，避免 Excel 继续加载旧文件
        foreach ($a in $excel.AddIns) {
            if ($a.Name -eq (Split-Path $dstXlam -Leaf)) {
                try { $a.Installed = $false } catch {}
            }
        }
        $ai = $excel.AddIns.Add($dstXlam)
    }
    $ai.Installed = $true
    Write-Host "INSTALLED: $($ai.Name) -> $($ai.FullName)"
    Write-Host "在 Excel「文件 -> 选项 -> 加载项」中可确认；重启 Excel 后生效。"
}
finally {
    if ($excel) {
        try { $excel.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
