<#
.SYNOPSIS
    按 links.txt 用 curl 逐个下载（完全不依赖 aria2）
.DESCRIPTION
    quark-dl.ps1 -LinkOnly 生成的 links.txt（每行：直链<TAB>相对路径），
    用 curl 逐个拉下来。直链需要夸克 cookie，从 cookie.txt 读取。

    为什么不用 aria2：这个版本的 aria2c 在部分机器上会去下 manifest 里根本没有的任务
    并卡死（实测独立目录、6 个小文件、带完整 cookie 也能复现），curl 一切正常。
.EXAMPLE
    .\下载直链.ps1 -LinksFile "F:\下载\_links\links.txt" -OutDir "F:\下载"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$LinksFile,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [string]$CookieFile = '',
    [string]$UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36'
)

$ErrorActionPreference = 'Stop'

function Say($m, $c = 'Cyan') { Write-Host "[*] $m" -ForegroundColor $c }
function Ok($m) { Write-Host "[+] $m" -ForegroundColor Green }
function Warn($m) { Write-Host "[!] $m" -ForegroundColor Yellow }
function Fail($m) { Write-Host "[x] $m" -ForegroundColor Red }

if (-not (Test-Path -LiteralPath $LinksFile)) { Fail "找不到 $LinksFile"; exit 1 }

if (-not $CookieFile) {
    $cands = @(
        (Join-Path (Split-Path $LinksFile -Parent) 'cookie.txt'),
        (Join-Path $PSScriptRoot 'cookie.txt'),
        (Join-Path $env:USERPROFILE 'Desktop\quark-dl\cookie.txt')
    )
    foreach ($c in $cands) { if (Test-Path -LiteralPath $c) { $CookieFile = $c; break } }
}
if (-not $CookieFile -or -not (Test-Path -LiteralPath $CookieFile)) {
    Fail '找不到 cookie.txt（直链不带 cookie 会被 CDN 回 412）'
    exit 1
}
$cookie = ([IO.File]::ReadAllText($CookieFile, [Text.Encoding]::UTF8)).Trim()
Say ("cookie: " + $CookieFile)

$curl = Join-Path $env:SystemRoot 'System32\curl.exe'
if (-not (Test-Path $curl)) { $curl = 'curl.exe' }

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$lines = @(Get-Content -LiteralPath $LinksFile | Where-Object { $_.Trim() -ne '' })
Say ("待下载 " + $lines.Count + " 个文件 -> " + $OutDir)
Write-Host ''

$failed = @()
$done = 0
$idx = 0
$swAll = [Diagnostics.Stopwatch]::StartNew()

foreach ($line in $lines) {
    $idx++
    $cols = $line -split "`t"
    $url = $cols[0].Trim()
    $rel = if ($cols.Count -gt 1) { $cols[1].Trim() } else { ('file_' + $idx) }
    $rel = $rel -replace '/', '\'
    $dest = Join-Path $OutDir $rel
    $destDir = Split-Path -Parent $dest
    if ($destDir) { New-Item -ItemType Directory -Force -Path $destDir | Out-Null }

    Write-Host ("[$idx/$($lines.Count)] $rel") -ForegroundColor Cyan
    if ((Test-Path -LiteralPath $dest) -and (Get-Item -LiteralPath $dest).Length -gt 0) {
        Warn '  已存在，跳过'
        $done++
        continue
    }

    $sw = [Diagnostics.Stopwatch]::StartNew()
    $curlArgs = @(
        '--location', '--retry', '3', '--retry-delay', '2', '--progress-bar',
        '--user-agent', $UserAgent,
        '--header', 'Referer: https://pan.quark.cn/',
        '--header', ('Cookie: ' + $cookie),
        '--output', $dest,
        $url
    )
    & $curl @curlArgs
    $code = $LASTEXITCODE
    $sw.Stop()

    if ($code -eq 0 -and (Test-Path -LiteralPath $dest)) {
        $mb = [math]::Round((Get-Item $dest).Length / 1MB, 2)
        $sec = [Math]::Max(0.1, $sw.Elapsed.TotalSeconds)
        Ok ("  ok  $mb MB  " + [math]::Round($sw.Elapsed.TotalSeconds,1) + 's  ' + [math]::Round($mb / $sec, 2) + ' MB/s')
        $done++
    }
    else {
        Fail ("  失败 curl exit=$code")
        $failed += $rel
        if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue }
    }
    Write-Host ''
}

$swAll.Stop()
Write-Host ''
if ($failed.Count -eq 0) {
    Ok ("全部完成：$done / $($lines.Count)  总耗时 " + [int]$swAll.Elapsed.TotalSeconds + 's')
}
else {
    Warn ("完成 $done / $($lines.Count)，失败 " + $failed.Count + ' 个：')
    $failed | ForEach-Object { Warn ('  ' + $_) }
    Warn '失败的通常是因为直链过期（有效期 30-120 分钟），重跑 quark-dl.ps1 -LinkOnly 重新取链'
}
Write-Host ''
Write-Host '按回车关闭 ...' -ForegroundColor DarkGray
try { [void](Read-Host) } catch { }
