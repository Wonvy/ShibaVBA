<#
.SYNOPSIS
    ShibaVBA 仓库合规性检查脚本
.DESCRIPTION
    检查所有 .vba 脚本的语言目录与分类目录位置（zh-CN / en-US）、编码(UTF-8 BOM)、
    换行符(CRLF)、元数据头、Option Explicit、Win32 API 64位兼容(PtrSafe)及常见拼写错误。
#>
[CmdletBinding()]
param(
    [string]$RootPath = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path,
    [string[]]$AllowedLocales = @('zh-CN', 'en-US')
)

$ErrorActionPreference = 'Stop'

$errors = [System.Collections.Generic.List[string]]::new()
$warnings = [System.Collections.Generic.List[string]]::new()

# 1. 检查根目录是否散落 .vba 文件
Get-ChildItem -LiteralPath $RootPath -File -Filter '*.vba' | ForEach-Object {
    $errors.Add("[目录] 根目录不允许散放脚本: $($_.Name)")
}

$files = Get-ChildItem -LiteralPath $RootPath -Recurse -File -Filter '*.vba' |
    Where-Object { $_.FullName -notlike '*\.git\*' }

foreach ($f in $files) {
    $rel = $f.FullName.Substring($RootPath.Length + 1).Replace('\', '/')
    $segs = $rel.Split('/')

    if ($segs.Length -lt 3 -or ($AllowedLocales -notcontains $segs[0])) {
        $errors.Add("[目录] 脚本必须位于 <locale>/<两位编号_分类>/ 目录下 (允许的 locale: $($AllowedLocales -join ', ')): $rel")
    }
    elseif ($segs[1] -notmatch '^\d{2}_') {
        $errors.Add("[目录] 分类目录必须以两位编号开头 (如 01_对齐与分布): $rel")
    }

    $bytes = [System.IO.File]::ReadAllBytes($f.FullName)
    if (-not ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)) {
        $errors.Add("[编码] 缺少 UTF-8 BOM: $rel")
    }

    $raw = [System.IO.File]::ReadAllText($f.FullName)

    # 换行符检查：不能有孤立 LF，且文件末尾需换行
    $withoutCrlf = $raw -replace "`r`n", ''
    if ($withoutCrlf.Contains("`n") -or $withoutCrlf.Contains("`r")) {
        $errors.Add("[换行] 存在非 CRLF 换行符: $rel")
    }
    if (-not $raw.EndsWith("`r`n")) {
        $errors.Add("[换行] 文件末尾缺少换行符: $rel")
    }

    # 顶部元数据检查（前 12 行）
    $head = ($raw -split "`r`n" | Select-Object -First 12) -join "`n"
    foreach ($tag in @('@name', '@desc', '@author', '@icon')) {
        if ($head -notmatch "(?m)^'$tag\s+\S") {
            $errors.Add("[元数据] 顶部缺少 '$tag : $rel")
        }
    }

    # Option Explicit 检查
    if ($raw -notmatch '(?m)^Option Explicit\b') {
        $errors.Add("[VBA] 缺少 Option Explicit: $rel")
    }

    # Win32 Declare 64位兼容检查
    if ($raw -match '(?im)^\s*(Public\s+|Private\s+)?Declare\s+(Sub|Function)\b' -and $raw -notmatch '(?i)\bPtrSafe\b') {
        $errors.Add("[兼容] Declare 未使用 PtrSafe 条件编译: $rel")
    }

    # 已知常见拼写错误检查
    if ($raw -match 'Err\.Descriptio\b') {
        $errors.Add("[拼写] 检测到 Err.Descriptio 拼写错误: $rel")
    }

    # 软性告警（不阻断）
    if ($raw -match '(?i)On Error Resume Next' -and $raw -notmatch '(?i)On Error GoTo 0') {
        $warnings.Add("[容错] 使用了 On Error Resume Next 但未配对 On Error GoTo 0: $rel")
    }
}

Write-Host "已扫描 $($files.Count) 个 .vba 脚本。" -ForegroundColor Cyan

if ($warnings.Count -gt 0) {
    Write-Host "`n告警 ($($warnings.Count) 项，建议逐步优化):" -ForegroundColor Yellow
    $warnings | ForEach-Object { Write-Host "  WARN  $_" -ForegroundColor Yellow }
}

if ($errors.Count -gt 0) {
    Write-Host "`n错误 ($($errors.Count) 项):" -ForegroundColor Red
    $errors | ForEach-Object { Write-Host "  ERROR $_" -ForegroundColor Red }
    exit 1
}

Write-Host "`n全部强制规范检查通过！(0 errors, $($warnings.Count) warnings)" -ForegroundColor Green
exit 0
