param(
    [string]$Version = "v20261205",
    [string]$DistDir = "",
    [string]$OutDir = "",
    [switch]$NoZip
)

# 组装开源式一键部署包：解压后双击 install.bat 即可安装，无外部依赖。
# 输入固定为 dist\（已验收产物），不重新构建，避免打包动作引入新变量。
# 在系统临时目录组装并压缩，最后只把成品复制到 dist\release，规避同步盘对新增文件的瞬时占用。

$ErrorActionPreference = "Stop"

$root = Split-Path $PSScriptRoot -Parent
if (-not $DistDir) { $DistDir = Join-Path $root "dist" }
if (-not $OutDir) { $OutDir = Join-Path $root "dist\release" }

$XlamName = "切割优化V2010二创.xlam"
$ExeName  = "切割优化V2010二创.exe"
$CoreName = "py"

$srcXlam = Join-Path $DistDir $XlamName
$srcExe  = Join-Path $DistDir $ExeName
$srcCore = Join-Path $DistDir $CoreName
$installPs1 = Join-Path $PSScriptRoot "install_addin.ps1"
$deployDir = Join-Path $PSScriptRoot "deploy"
$license = Join-Path $root "LICENSE"
$batSrc = Join-Path $deployDir "install.bat"
$readmeSrc = Join-Path $deployDir "README.md"
$manifestPath = Join-Path $srcCore "manifest.json"

foreach ($p in @($srcXlam, $srcExe, (Join-Path $srcCore "core\entry_exe.py"), $installPs1, $batSrc, $readmeSrc, $license, $manifestPath)) {
    if (-not (Test-Path $p)) { throw "缺少打包输入：$p" }
}

$manifest = Get-Content $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ("$($manifest.json_version)" -ne "1.1") {
    throw "内核 manifest.json 版本不是 1.1：$($manifest.json_version)"
}

function Invoke-WithRetry {
    param([scriptblock]$Action, [string]$Label, [int]$Attempts = 3)
    for ($i = 1; $i -le $Attempts; $i++) {
        try {
            & $Action
            return
        } catch {
            if ($i -eq $Attempts) { throw "${Label}失败：$($_.Exception.Message)" }
            Start-Sleep -Seconds 2
        }
    }
}

function New-ZipFromDirectory {
    param([string]$SourceDir, [string]$ZipPath)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
    $base = (Resolve-Path $SourceDir).Path.TrimEnd('\')
    $rootName = Split-Path $base -Leaf
    $zip = [System.IO.Compression.ZipFile]::Open($ZipPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($f in Get-ChildItem $SourceDir -Recurse -File) {
            $rel = $f.FullName.Substring($base.Length + 1).Replace('\', '/')
            $entry = "$rootName/$rel"
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $zip, $f.FullName, $entry, [System.IO.Compression.CompressionLevel]::Optimal)
        }
    }
    finally {
        $zip.Dispose()
    }
}

$pkgName = "cutting-stock-addin-$Version"
$stageRoot = Join-Path $env:TEMP ("cutting_stock_pkg_" + [Guid]::NewGuid().ToString("N"))
$pkgDir = Join-Path $stageRoot $pkgName
$stageZip = Join-Path $stageRoot "$pkgName.zip"
$zipPath = Join-Path $OutDir "$pkgName.zip"

try {
    New-Item -ItemType Directory -Force -Path $pkgDir | Out-Null

    Write-Host "组装：$pkgDir"
    Copy-Item $srcXlam (Join-Path $pkgDir $XlamName) -Force
    Copy-Item $srcExe  (Join-Path $pkgDir $ExeName)  -Force
    New-Item -ItemType Directory -Force -Path (Join-Path $pkgDir $CoreName) | Out-Null
    robocopy $srcCore (Join-Path $pkgDir $CoreName) /MIR /XD __pycache__ /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "内核复制失败（robocopy $LASTEXITCODE）" }

    Copy-Item $installPs1 (Join-Path $pkgDir "install.ps1") -Force
    Copy-Item $batSrc (Join-Path $pkgDir "install.bat") -Force
    Copy-Item $readmeSrc (Join-Path $pkgDir "README.md") -Force
    Copy-Item $license (Join-Path $pkgDir "LICENSE") -Force

    # install.ps1 必须带 UTF-8 BOM（PowerShell 5 读中文）
    $bytes = [System.IO.File]::ReadAllBytes((Join-Path $pkgDir "install.ps1"))
    if (-not ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)) {
        throw "install.ps1 缺少 UTF-8 BOM，请先通过 tools\check_encoding.ps1"
    }

    $commit = "unknown"
    try {
        $c = (& git -C $root rev-parse --short HEAD 2>$null)
        if ($LASTEXITCODE -eq 0 -and $c) { $commit = "$c".Trim() }
    } catch {}

    $versionText = @(
        "name=切割优化 V2010 二创 Excel 加载项",
        "version=$Version",
        "built_at=$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
        "git_commit=$commit",
        "core_version=1.1"
    ) -join "`r`n"
    [System.IO.File]::WriteAllText((Join-Path $pkgDir "VERSION.txt"), $versionText + "`r`n", (New-Object System.Text.UTF8Encoding($true)))

    $sums = @()
    foreach ($f in @($XlamName, $ExeName)) {
        $h = (Get-FileHash (Join-Path $pkgDir $f) -Algorithm SHA256).Hash.ToLower()
        $sums += ("{0}  {1}" -f $h, $f)
    }
    [System.IO.File]::WriteAllText((Join-Path $pkgDir "SHA256SUMS.txt"), ($sums -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding($false)))

    $files = Get-ChildItem $pkgDir -Recurse -File
    $sizeMB = [math]::Round((($files | Measure-Object Length -Sum).Sum / 1MB), 1)

    New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

    if ($NoZip) {
        $outDirPkg = Join-Path $OutDir $pkgName
        if (Test-Path $outDirPkg) { Remove-Item $outDirPkg -Recurse -Force }
        robocopy $pkgDir $outDirPkg /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "输出目录复制失败（robocopy $LASTEXITCODE）" }
        Write-Host "PACKAGE: $outDirPkg"
    } else {
        # 只保留 zip；清掉早前版本可能留下的同名解压目录
        $legacyDir = Join-Path $OutDir $pkgName
        if (Test-Path $legacyDir) { Remove-Item $legacyDir -Recurse -Force -ErrorAction SilentlyContinue }
        Invoke-WithRetry { New-ZipFromDirectory $pkgDir $stageZip } "压缩"
        Invoke-WithRetry { Copy-Item $stageZip $zipPath -Force } "输出"
        $zipMB = [math]::Round((Get-Item $zipPath).Length / 1MB, 1)
        Write-Host "ZIP: $zipPath ($zipMB MB)"
    }

    Write-Host "files=$($files.Count) size=$sizeMB MB version=$Version commit=$commit"
}
finally {
    if (Test-Path $stageRoot) { Remove-Item $stageRoot -Recurse -Force -ErrorAction SilentlyContinue }
}
