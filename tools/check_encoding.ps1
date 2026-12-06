param(
    [string]$Root = (Split-Path -Parent $PSScriptRoot)
)

# 收口批次：构建期编码守卫（阻断）
# 规则：vba/*.bas = 无 BOM 的 GBK；tools/*.ps1 = UTF-8 BOM；vba/customUI.xml = GBK 且声明 gbk。
# 任一违规 → 列出文件与原因，exit 1；不自动改写文件。
$ErrorActionPreference = "Stop"
$errors = New-Object System.Collections.ArrayList
$checked = 0

function Add-Error([string]$msg) {
    [void]$errors.Add($msg)
}

function Test-Utf8Bom([byte[]]$b) {
    return ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
}

function Test-ReplacementBytes([byte[]]$b) {
    for ($i = 0; $i -le $b.Length - 3; $i++) {
        if ($b[$i] -eq 0xEF -and $b[$i + 1] -eq 0xBF -and $b[$i + 2] -eq 0xBD) { return $true }
    }
    return $false
}

function Test-GbkRoundTrip([string]$path) {
    $b = [System.IO.File]::ReadAllBytes($path)
    $enc = [System.Text.Encoding]::GetEncoding(936)
    $text = $enc.GetString($b)
    $b2 = $enc.GetBytes($text)
    if ($b.Length -ne $b2.Length) { return $false }
    for ($i = 0; $i -lt $b.Length; $i++) {
        if ($b[$i] -ne $b2[$i]) { return $false }
    }
    return $true
}

function Test-Utf8Valid([string]$path) {
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        [void]$strict.GetString([System.IO.File]::ReadAllBytes($path))
        return $true
    } catch {
        return $false
    }
}

# 1) VBA 模块：无 BOM 的 GBK
$vbaDir = Join-Path $Root "vba"
foreach ($f in Get-ChildItem $vbaDir -Filter "*.bas" -File) {
    if ($f.Name -match "冲突副本") { continue }
    $checked++
    $b = [System.IO.File]::ReadAllBytes($f.FullName)
    if (Test-Utf8Bom $b) { Add-Error "$($f.Name): 含 UTF-8 BOM，应为无 BOM 的 GBK" }
    if (Test-ReplacementBytes $b) { Add-Error "$($f.Name): 含替换字符 EF BF BD" }
    if (-not (Test-GbkRoundTrip $f.FullName)) { Add-Error "$($f.Name): GBK 解码/编码往返不一致" }
}

# 1b) 窗体事件源码：合法 UTF-8（build_addin 以 -Encoding UTF8 读取）
$formsDir = Join-Path $Root "vba\forms"
if (Test-Path $formsDir) {
    foreach ($f in Get-ChildItem $formsDir -Filter "*.txt" -File) {
        $checked++
        $b = [System.IO.File]::ReadAllBytes($f.FullName)
        if (-not (Test-Utf8Valid $f.FullName)) { Add-Error "vba/forms/$($f.Name): 不是合法 UTF-8" }
        if (Test-ReplacementBytes $b) { Add-Error "vba/forms/$($f.Name): 含替换字符 EF BF BD" }
    }
} else {
    Add-Error "缺少 vba/forms（窗体事件源码）"
}

# 2) Ribbon XML：GBK 且声明 gbk
$xml = Join-Path $vbaDir "customUI.xml"
if (Test-Path $xml) {
    $checked++
    $b = [System.IO.File]::ReadAllBytes($xml)
    if (Test-ReplacementBytes $b) { Add-Error "customUI.xml: 含替换字符 EF BF BD" }
    if (-not (Test-GbkRoundTrip $xml)) { Add-Error "customUI.xml: GBK 解码/编码往返不一致" }
    $head = (Get-Content $xml -Encoding Default -TotalCount 3) -join "`n"
    if ($head -notmatch 'encoding\s*=\s*["'']gbk["'']') {
        Add-Error "customUI.xml: XML 声明不是 encoding=`"gbk`""
    }
} else {
    Add-Error "缺少 vba/customUI.xml"
}

# 3) 工具脚本：UTF-8 BOM
$toolsDir = Join-Path $Root "tools"
foreach ($f in Get-ChildItem $toolsDir -Filter "*.ps1" -File) {
    $checked++
    $b = [System.IO.File]::ReadAllBytes($f.FullName)
    if (-not (Test-Utf8Bom $b)) { Add-Error "tools/$($f.Name): 缺少 UTF-8 BOM（PowerShell 5 会误读中文）" }
    if (-not (Test-Utf8Valid $f.FullName)) { Add-Error "tools/$($f.Name): 不是合法 UTF-8" }
    if (Test-ReplacementBytes $b) { Add-Error "tools/$($f.Name): 含替换字符 EF BF BD" }
}

if ($errors.Count -gt 0) {
    Write-Host "编码校验失败（$($errors.Count) 项）："
    foreach ($e in $errors) { Write-Host "  - $e" }
    exit 1
}
Write-Host "编码校验通过：$checked 个文件（.bas=GBK 无 BOM / customUI=GBK / .ps1=UTF-8 BOM）"
exit 0
