param(
    [string]$SourceDir = "",
    [switch]$DryRun,
    [switch]$NoRegister
)

# 一键部署：把 xlam / exe / py 内核安装到 %APPDATA%\Microsoft\AddIns 并注册加载项。
# 仓库内运行：默认取 ..\dist；发布包内运行：默认取本目录（install.ps1 与载荷同目录）。
# 安全：安装前自动备份旧版本；复制/校验失败自动还原；不触碰用户配置（全局配置.xlsx）。

$ErrorActionPreference = "Stop"

$XlamName = "切割优化V2010二创.xlam"
$ExeName  = "切割优化V2010二创.exe"
$CoreName = "py"
$CoreVersion = "1.1"

$appData = $env:APPDATA
if ([string]::IsNullOrWhiteSpace($appData)) { throw "环境变量 APPDATA 为空，无法定位加载项目录" }
$addins = Join-Path $appData "Microsoft\AddIns"
$dstXlam = Join-Path $addins $XlamName
$dstExe  = Join-Path $addins $ExeName
$dstCore = Join-Path $addins $CoreName

function Resolve-PayloadDir {
    param([string]$Explicit)
    if (-not [string]::IsNullOrWhiteSpace($Explicit)) {
        if (-not (Test-Path $Explicit)) { throw "指定的载荷目录不存在：$Explicit" }
        return (Resolve-Path $Explicit).Path
    }
    $candidates = @($PSScriptRoot, (Join-Path (Split-Path $PSScriptRoot -Parent) "dist"))
    foreach ($c in $candidates) {
        if ([string]::IsNullOrWhiteSpace($c)) { continue }
        $okXlam = Test-Path (Join-Path $c $XlamName)
        $okExe  = Test-Path (Join-Path $c $ExeName)
        $okCore = Test-Path (Join-Path $c "$CoreName\core\entry_exe.py")
        if ($okXlam -and $okExe -and $okCore) { return (Resolve-Path $c).Path }
    }
    throw "找不到部署载荷（$XlamName、$ExeName、$CoreName\core\entry_exe.py）。请把 install.ps1 与这些文件放在同一目录，或先运行 tools\build_package.ps1。"
}

function Get-CoreVersion {
    param([string]$CoreDir)
    $pythonw = Join-Path $CoreDir "pythonw.exe"
    $entry   = Join-Path $CoreDir "core\entry_exe.py"
    if (-not (Test-Path $pythonw)) { throw "内核不完整：缺少 pythonw.exe（$CoreDir）" }
    if (-not (Test-Path $entry))   { throw "内核不完整：缺少 core\entry_exe.py（$CoreDir）" }
    $outFile = Join-Path $env:TEMP ("core_version_" + [Guid]::NewGuid().ToString("N") + ".txt")
    try {
        $proc = Start-Process -FilePath $pythonw -ArgumentList @("`"$entry`"", "--version") `
            -Wait -PassThru -RedirectStandardOutput $outFile
        $out = (Get-Content $outFile -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($proc.ExitCode -ne 0) { throw "内核 --version 退出码 $($proc.ExitCode)" }
        $ver = "$out".Trim()
        if ($ver -ne $CoreVersion) { throw "内核版本不符：期望 $CoreVersion，实际 '$ver'" }
        return $ver
    }
    finally {
        Remove-Item $outFile -Force -ErrorAction SilentlyContinue
    }
}

function Register-AddIn {
    param([string]$XlamPath)
    $excel = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $target = $null
        foreach ($a in $excel.AddIns) {
            if ($a.FullName -eq $XlamPath) { $target = $a; break }
        }
        if (-not $target) {
            foreach ($a in $excel.AddIns) {
                if ($a.Name -eq (Split-Path $XlamPath -Leaf)) {
                    try { $a.Installed = $false } catch {}
                }
            }
            $target = $excel.AddIns.Add($XlamPath)
        }
        $target.Installed = $true
        return $target.FullName
    }
    finally {
        if ($excel) {
            try { $excel.Quit() } catch {}
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    }
}

function New-AddInBackup {
    param([string]$SourceTag)
    $stamp = Get-Date -Format "yyyyMMdd_HHmmss_fff"
    $dir = Join-Path (Join-Path $addins "_backup") $stamp
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $state = @()
    if (Test-Path $dstXlam) { Copy-Item $dstXlam (Join-Path $dir "xlam.old") -Force; $state += "xlam=1" } else { $state += "xlam=0" }
    if (Test-Path $dstExe)  { Copy-Item $dstExe  (Join-Path $dir "exe.old")  -Force; $state += "exe=1" }  else { $state += "exe=0" }
    if (Test-Path $dstCore) {
        New-Item -ItemType Directory -Force -Path (Join-Path $dir "py") | Out-Null
        robocopy $dstCore (Join-Path $dir "py") /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "备份旧内核失败（robocopy $LASTEXITCODE）" }
        $state += "py=1"
    } else { $state += "py=0" }
    $lines = @("time=$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')", "source=$SourceTag") + $state
    [System.IO.File]::WriteAllLines((Join-Path $dir "state.txt"), $lines, (New-Object System.Text.UTF8Encoding($true)))
    return $dir
}

function Restore-AddInBackup {
    param([string]$Dir)
    if (-not (Test-Path $Dir)) { throw "备份目录不存在：$Dir" }
    $statePath = Join-Path $Dir "state.txt"
    if (-not (Test-Path $statePath)) { throw "备份缺少 state.txt，拒绝自动还原：$Dir" }
    $state = @{}
    foreach ($line in Get-Content $statePath -Encoding UTF8) {
        $kv = $line -split "=", 2
        if ($kv.Count -eq 2) { $state[$kv[0]] = $kv[1] }
    }
    if ($state["xlam"] -eq "1") {
        Copy-Item (Join-Path $Dir "xlam.old") $dstXlam -Force
    } elseif ($state["xlam"] -eq "0") {
        if (Test-Path $dstXlam) { Remove-Item $dstXlam -Force }
    }
    if ($state["exe"] -eq "1") {
        Copy-Item (Join-Path $Dir "exe.old") $dstExe -Force
    } elseif ($state["exe"] -eq "0") {
        if (Test-Path $dstExe) { Remove-Item $dstExe -Force }
    }
    if ($state["py"] -eq "1") {
        if (-not (Test-Path $dstCore)) { New-Item -ItemType Directory -Force -Path $dstCore | Out-Null }
        robocopy (Join-Path $Dir "py") $dstCore /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "还原内核失败（robocopy $LASTEXITCODE）" }
    } elseif ($state["py"] -eq "0") {
        if (Test-Path $dstCore) { Remove-Item $dstCore -Recurse -Force }
    }
    Write-Host "已还原旧版本：$Dir"
}

$src = Resolve-PayloadDir $SourceDir
$srcXlam = Join-Path $src $XlamName
$srcExe  = Join-Path $src $ExeName
$srcCore = Join-Path $src $CoreName

Write-Host "载荷目录：$src"
Write-Host "安装目标：$addins"
$srcVer = Get-CoreVersion $srcCore
Write-Host "内核版本：$srcVer"

$srcXlamHash = (Get-FileHash $srcXlam -Algorithm SHA256).Hash
$srcExeHash  = (Get-FileHash $srcExe  -Algorithm SHA256).Hash
Write-Host "加载项 SHA256：$srcXlamHash"
Write-Host "求解器 SHA256：$srcExeHash"

if ($DryRun) {
    Write-Host ""
    Write-Host "[DryRun] 将备份现有版本到：$addins\_backup\<时间戳>"
    Write-Host "[DryRun] 将复制：$XlamName / $ExeName / $CoreName\"
    if ($NoRegister) {
        Write-Host "[DryRun] 跳过加载项注册（-NoRegister）"
    } else {
        Write-Host "[DryRun] 将注册 Excel 加载项"
    }
    Write-Host "[DryRun] 未做任何修改。"
    exit 0
}

if (-not (Test-Path $addins)) { New-Item -ItemType Directory -Force -Path $addins | Out-Null }
$backupDir = New-AddInBackup $src
Write-Host "已备份旧版本：$backupDir"

try {
    Copy-Item $srcXlam $dstXlam -Force
    Copy-Item $srcExe  $dstExe  -Force
    if (-not (Test-Path $dstCore)) { New-Item -ItemType Directory -Force -Path $dstCore | Out-Null }
    robocopy $srcCore $dstCore /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "内核复制失败（robocopy $LASTEXITCODE）" }

    $dstXlamHash = (Get-FileHash $dstXlam -Algorithm SHA256).Hash
    $dstExeHash  = (Get-FileHash $dstExe  -Algorithm SHA256).Hash
    if ($dstXlamHash -ne $srcXlamHash) { throw "加载项复制校验失败" }
    if ($dstExeHash  -ne $srcExeHash)  { throw "求解器复制校验失败" }
    $dstVer = Get-CoreVersion $dstCore
    Write-Host "已安装内核版本：$dstVer"
}
catch {
    $msg = $_.Exception.Message
    Write-Host "安装失败：$msg" -ForegroundColor Red
    Write-Host "正在还原旧版本..."
    try { Restore-AddInBackup $backupDir } catch { Write-Host "还原失败：$($_.Exception.Message)" -ForegroundColor Red }
    throw
}

if ($NoRegister) {
    Write-Host "已跳过加载项注册（-NoRegister）。"
} else {
    try {
        $reg = Register-AddIn $dstXlam
        Write-Host "已注册加载项：$reg"
    }
    catch {
        Write-Host "文件已安装，但加载项注册失败：$($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host "请完全退出 Excel 后重试；或在 Excel「文件 -> 选项 -> 加载项」手动勾选：$dstXlam"
        exit 4
    }
}

# 只保留最近 3 份安装备份
$backupRoot = Join-Path $addins "_backup"
Get-ChildItem $backupRoot -Directory -ErrorAction SilentlyContinue |
    Sort-Object Name -Descending | Select-Object -Skip 3 |
    ForEach-Object { Remove-Item $_.FullName -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host ""
Write-Host "安装完成。请完全退出并重启 Excel，Ribbon 将出现「切割优化」。"
Write-Host "旧版本备份：$backupDir"
exit 0
