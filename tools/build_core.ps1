param(
    [string]$OutDir = "",
    [string]$EmbedZip = "",
    [switch]$SkipSmoke
)

# T28 阶段一（2026-12-05）：拼装统一 core 文件夹（嵌入式 Python + 源码 + openpyxl）。
# 产物：dist\py\（Excel 壳与独立版共用同一份内核；PyInstaller exe 仅作应急回退）。
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if (-not $OutDir) { $OutDir = Join-Path $root "dist\py" }
$tmp = Join-Path $root "build\tmp\core_build"

# 1) 定位系统 Python（版本必须与 openpyxl 所在解释器一致）
$cmdPy = Get-Command python -ErrorAction SilentlyContinue
if (-not $cmdPy) { throw "找不到系统 Python（PATH 中无 python）" }
$pyExe = (& python -c "import sys; print(sys.executable)").Trim()
if (-not (Test-Path $pyExe)) { throw "解析系统 Python 失败: $pyExe" }
$pyVer = (& $pyExe -c "import sys; print('%d.%d.%d' % sys.version_info[:3])").Trim()
Write-Host "Python: $pyExe ($pyVer)"

$sysSp = (& $pyExe -c "import openpyxl, et_xmlfile, os; print(os.path.dirname(os.path.dirname(openpyxl.__file__)))").Trim()
if (-not (Test-Path (Join-Path $sysSp "openpyxl"))) { throw "系统 Python 缺 openpyxl: $sysSp" }
if (-not (Test-Path (Join-Path $sysSp "et_xmlfile"))) { throw "系统 Python 缺 et_xmlfile: $sysSp" }

# 2) 官方 embed 包（本地缓存；缺失则按固定 URL 下载）
if (-not $EmbedZip) {
    $EmbedZip = Join-Path $root "build\tmp\python-$pyVer-embed-amd64.zip"
}
if (-not (Test-Path $EmbedZip)) {
    $url = "https://www.python.org/ftp/python/$pyVer/python-$pyVer-embed-amd64.zip"
    Write-Host "下载 embed 包: $url"
    Invoke-WebRequest -Uri $url -OutFile $EmbedZip -UseBasicParsing
}
if (-not (Test-Path $EmbedZip)) { throw "缺少 embed 包: $EmbedZip" }

# 3) 解包并组装 dist\py
if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
Expand-Archive -Path $EmbedZip -DestinationPath $tmp -Force

if (Test-Path $OutDir) { Remove-Item $OutDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Copy-Item (Join-Path $tmp "*") $OutDir -Recurse -Force

$pth = Get-ChildItem $OutDir -Filter "*._pth" | Select-Object -First 1
if (-not $pth) { throw "embed 包中未找到 ._pth: $OutDir" }
$stdZip = Get-ChildItem $OutDir -Filter "python*.zip" | Select-Object -First 1
if (-not $stdZip) { throw "embed 包中未找到 stdlib zip: $OutDir" }
# ._pth 必须无 BOM；显式加入 core 与 site-packages，并启用 import site
$pthLines = @($stdZip.Name, ".", "core", "Lib\site-packages", "import site")
Set-Content -Path $pth.FullName -Value $pthLines -Encoding ASCII

# 4) 源码（core\）与 openpyxl 依赖（Lib\site-packages\）
$coreDir = Join-Path $OutDir "core"
New-Item -ItemType Directory -Force -Path $coreDir | Out-Null
$coreFiles = @(
    "entry_exe.py", "multi_profile.py", "cutting_stock.py",
    "cutter_layout.py", "solve_progress.py", "spec_library.py"
)
foreach ($f in $coreFiles) {
    $src = Join-Path $root $f
    if (-not (Test-Path $src)) { throw "缺少内核源码: $src" }
    Copy-Item $src (Join-Path $coreDir $f) -Force
}

$spDst = Join-Path $OutDir "Lib\site-packages"
New-Item -ItemType Directory -Force -Path $spDst | Out-Null
Copy-Item (Join-Path $sysSp "openpyxl") $spDst -Recurse -Force
Copy-Item (Join-Path $sysSp "et_xmlfile") $spDst -Recurse -Force

# 5) 清理 __pycache__，生成清单
Get-ChildItem $OutDir -Recurse -Directory -Filter "__pycache__" -ErrorAction SilentlyContinue |
    Remove-Item -Recurse -Force
$files = Get-ChildItem $OutDir -Recurse -File |
    Where-Object { $_.Name -ne "manifest.json" } |
    Sort-Object FullName |
    ForEach-Object {
        [pscustomobject]@{
            path   = $_.FullName.Substring($OutDir.Length + 1).Replace("\", "/")
            size   = $_.Length
            sha256 = (Get-FileHash $_.FullName -Algorithm SHA256).Hash.ToLower()
        }
    }
$manifest = [ordered]@{
    version    = "1.0"
    json_version = "1.1"
    python     = $pyVer
    built_at   = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    files      = $files
}
$manifest | ConvertTo-Json -Depth 4 | Set-Content (Join-Path $OutDir "manifest.json") -Encoding UTF8

# 6) 冒烟：pythonw 必须 GUI 子系统 + --version=1.1 + 依赖可导入
function Test-GuiExe([string]$Path) {
    $b = [System.IO.File]::ReadAllBytes($Path)
    if ($b.Length -lt 512) { return $false }
    $pe = [BitConverter]::ToInt32($b, 0x3C)
    $sub = [BitConverter]::ToUInt16($b, $pe + 0x5C)
    return ($sub -eq 2)
}
$pythonw = Join-Path $OutDir "pythonw.exe"
if (-not (Test-Path $pythonw)) { throw "缺少 pythonw.exe: $pythonw" }
if (-not (Test-GuiExe $pythonw)) { throw "pythonw.exe 不是 GUI 子系统（会弹黑窗）: $pythonw" }

if (-not $SkipSmoke) {
    $entry = Join-Path $coreDir "entry_exe.py"
    $verFile = Join-Path $tmp "version.txt"
    # 2026-12-06 稳健性：构建刚完成大规模文件替换时（沙箱/杀软场景），
    # -PassThru 的 ExitCode 偶发读空（输出本身正确），重试一次消除误报。
    $ok = $false
    $code = -1
    $verOut = ""
    for ($attempt = 1; $attempt -le 2 -and -not $ok; $attempt++) {
        if ($attempt -gt 1) { Start-Sleep -Milliseconds 400 }
        $p = Start-Process -FilePath $pythonw -ArgumentList @("`"$entry`"", "--version") -Wait -PassThru `
            -RedirectStandardOutput $verFile
        $verOut = (Get-Content $verFile -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($p.ExitCode -is [int]) { $code = $p.ExitCode } else { $code = -1 }
        $ok = ($code -eq 0 -and "$verOut" -eq "1.1")
        if (-not $ok) { Write-Host "冒烟第 ${attempt} 次未过（exit=$code, out=$verOut）" }
    }
    if (-not $ok) { throw "core --version 冒烟失败（exit=$code, out=$verOut）" }
    $importOut = & (Join-Path $OutDir "python.exe") -c "import openpyxl, multi_profile, cutter_layout; print('IMPORT_OK')"
    if ("$importOut".Trim() -ne "IMPORT_OK") { throw "core 依赖导入冒烟失败: $importOut" }
}

$sizeMB = [math]::Round(((Get-ChildItem $OutDir -Recurse -File | Measure-Object Length -Sum).Sum / 1MB), 1)
$count = (Get-ChildItem $OutDir -Recurse -File).Count
Write-Host "BUILT: $OutDir ($count files, $sizeMB MB, python $pyVer, json 1.1)"

# 清理解包暂存（保留 build\tmp 下的 embed 包缓存，供下次离线重建）
if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }

