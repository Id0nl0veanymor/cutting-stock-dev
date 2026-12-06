# 回退脚本：把加载项还原到备份版本（T28/T27 改动前的成品锚点）
# 用法：
#   powershell -ExecutionPolicy Bypass -File tools\restore_addin.ps1 -DryRun     # 只看会做什么
#   powershell -ExecutionPolicy Bypass -File tools\restore_addin.ps1             # 用最新备份还原
#   powershell -ExecutionPolicy Bypass -File tools\restore_addin.ps1 -BackupDir "build\backup\2026-12-04_pre-speedup"
#   powershell -ExecutionPolicy Bypass -File tools\restore_addin.ps1 -RemovePy   # 同时移除 py\ 内核目录（回退 T28）
param(
    [string]$BackupDir = "",
    [switch]$DryRun,
    [switch]$RemovePy
)

$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$addins = Join-Path $env:APPDATA "Microsoft\AddIns"

if ([string]::IsNullOrWhiteSpace($BackupDir)) {
    $latest = Get-ChildItem (Join-Path $root "build\backup") -Directory -ErrorAction SilentlyContinue |
              Sort-Object Name -Descending | Select-Object -First 1
    if (-not $latest) { throw "找不到任何备份目录：build\backup" }
    $BackupDir = $latest.FullName
}
if (-not (Test-Path $BackupDir)) { throw "备份目录不存在：$BackupDir" }

Write-Host "备份源：$BackupDir"
$manifest = Join-Path $BackupDir "manifest.txt"
if (Test-Path $manifest) {
    Get-Content $manifest -Encoding UTF8 | ForEach-Object { Write-Host "  $_" }
}

$pairs = @(
    @{ bk = "installed_xlam.xlam"; dst = (Join-Path $addins "切割优化V2010二创.xlam") },
    @{ bk = "installed_exe.exe";  dst = (Join-Path $addins "切割优化V2010二创.exe") }
)

foreach ($p in $pairs) {
    $src = Join-Path $BackupDir $p.bk
    if (-not (Test-Path $src)) { Write-Warning "跳过（备份缺失）：$($p.bk)"; continue }
    $expect = ""
    if (Test-Path $manifest) {
        $line = Get-Content $manifest -Encoding UTF8 | Where-Object { $_ -like "$($p.bk)*" } | Select-Object -First 1
        if ($line) { $expect = ($line -split '\s+')[1] }
    }
    $actual = (Get-FileHash $src -Algorithm MD5).Hash
    if ($expect -and $actual -ne $expect) { throw "备份文件校验失败：$($p.bk)（期望 $expect 实际 $actual）" }

    if ($DryRun) {
        Write-Host "[DryRun] 将复制 $($p.bk) -> $($p.dst)  ($actual)"
    } else {
        Copy-Item $src $p.dst -Force
        Write-Host "已还原：$($p.dst)  ($actual)"
    }
}

if ($RemovePy) {
    $py = Join-Path $addins "py"
    if (Test-Path $py) {
        if ($DryRun) { Write-Host "[DryRun] 将移除目录：$py" }
        else { Remove-Item $py -Recurse -Force; Write-Host "已移除：$py" }
    } else { Write-Host "py\ 不存在，无需移除" }
}

Write-Host ""
Write-Host "完成。请完全退出并重启 Excel 后生效。"
if (-not $DryRun) { Write-Host "提示：如需回退源码，执行 git checkout v20261204-pre-speedup" }
