<#
.SYNOPSIS
    夸克网盘 一键下载（自动处理登录态 + 自动下载）
.DESCRIPTION
    给朋友用的版本：双击「开始下载.cmd」即可。
      1) 检查 cookie.txt；没有或已失效 -> 自动弹一个浏览器让你扫码登录，抓到 __pus/__puus 后写回 cookie.txt
      2) 问你要分享链接、提取码、保存目录
      3) 调同目录的 quark-dl.ps1 完成 转存 -> 直链 -> aria2 下载
    首次需要登录一次（约 1 分钟），之后 cookie 会存下来，登录态有效期内的下载都不用再登。
.EXAMPLE
    .\quark-one.ps1
.EXAMPLE
    .\quark-one.ps1 -ShareUrl 'https://pan.quark.cn/s/abc123def' -Passcode 'x7k2' -OutDir 'D:\下载'
.EXAMPLE
    .\quark-one.ps1 -ForceLogin -ShareUrl 'https://pan.quark.cn/s/abc123def'
#>
[CmdletBinding()]
param(
    [string]$ShareUrl = '',
    [string]$Passcode = '',
    [string]$OutDir = '',
    [int]$Threads = 16,
    [int]$Jobs = 3,
    [int]$MaxFiles = 0,
    [int]$MaxFileSizeMB = 0,
    [switch]$UseCurl,
    [switch]$ForceLogin,
    [switch]$KeepTemp
)

$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

$script:Root         = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:CookieFile   = Join-Path $script:Root 'cookie.txt'
$script:LoginProfile = Join-Path $script:Root '.login-profile'
$script:MainScript   = Join-Path $script:Root 'quark-dl.ps1'
$script:UA           = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36'

function Write-Info  { param($m) Write-Host "[*] $m" -ForegroundColor Cyan }
function Write-Ok    { param($m) Write-Host "[+] $m" -ForegroundColor Green }
function Write-Warn2 { param($m) Write-Host "[!] $m" -ForegroundColor Yellow }
function Write-Err2  { param($m) Write-Host "[x] $m" -ForegroundColor Red }

function Get-CurlExe {
    $c = Join-Path $env:SystemRoot 'System32\curl.exe'
    if (Test-Path -LiteralPath $c) { return $c }
    $cmd = Get-Command curl.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    throw 'curl.exe 缺失（Windows 10 1803+ 自带）'
}

function Find-BrowserExe {
    $pf86 = ${env:ProgramFiles(x86)}
    $cands = @()
    if ($pf86) { $cands += (Join-Path $pf86 'Microsoft\Edge\Application\msedge.exe') }
    if ($env:ProgramFiles) { $cands += (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe') }
    if ($env:ProgramFiles) { $cands += (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe') }
    if ($pf86) { $cands += (Join-Path $pf86 'Google\Chrome\Application\chrome.exe') }
    if ($env:LOCALAPPDATA) { $cands += (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe') }
    foreach ($c in $cands) { if ($c -and (Test-Path -LiteralPath $c)) { return $c } }
    return $null
}

function Get-FreePort {
    $l = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 0)
    $l.Start()
    $p = $l.LocalEndpoint.Port
    $l.Stop()
    return $p
}

# ------------------------------------------------------------------ 登录态
function Test-Cookie {
    # 走 quark-dl.ps1 -Check：和真正下载同一条通道（headless 浏览器，跟随系统代理）。
    # 不用 curl —— curl 会读 HTTP(S)_PROXY 环境变量，朋友开着代理软件时 127.0.0.1/外网都会走代理，
    # 一失败就会被误判成「登录态失效」，然后反复要求扫码。
    $psArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $script:MainScript, '-Check')
    $out = & powershell @psArgs 2>&1
    $rc = $LASTEXITCODE
    $line = $out | Where-Object { $_ -match '^COOKIE_' } | Select-Object -First 1
    if ($line) { Write-Host ('    ' + $line) -ForegroundColor DarkGray }
    return ($rc -eq 0)
}

function Get-QuarkCookieMap {
    param([int]$Port)
    $raw = $null
    try {
        $wc = New-Object System.Net.WebClient
        $wc.Proxy = $null
        $wc.Encoding = [Text.Encoding]::UTF8
        try { $raw = $wc.DownloadString("http://127.0.0.1:$Port/json/list") }
        finally { $wc.Dispose() }
    }
    catch { return $null }
    if (-not $raw) { return $null }

    $parsed = $null
    try { $parsed = $raw | ConvertFrom-Json } catch { return $null }
    $targets = if ($parsed -is [System.Array]) { $parsed } else { @($parsed) }
    $page = $targets | Where-Object { $_.type -eq 'page' -and $_.webSocketDebuggerUrl } | Select-Object -First 1
    if (-not $page) { return $null }

    $ws = $null
    try {
        $ws = New-Object System.Net.WebSockets.ClientWebSocket
        $cts = New-Object System.Threading.CancellationTokenSource
        $cts.CancelAfter(15000)
        $ws.ConnectAsync([Uri]$page.webSocketDebuggerUrl, $cts.Token).GetAwaiter().GetResult() | Out-Null

        $json = '{"id":2,"method":"Network.getAllCookies"}'
        $bytes = [Text.Encoding]::UTF8.GetBytes($json)
        $seg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(, $bytes)
        $ws.SendAsync($seg, [Net.WebSockets.WebSocketMessageType]::Text, $true, [Threading.CancellationToken]::None).GetAwaiter().GetResult() | Out-Null

        $buf = New-Object byte[] 1048576
        for ($i = 0; $i -lt 8; $i++) {
            $sb = New-Object Text.StringBuilder
            try {
                do {
                    $c2 = New-Object System.Threading.CancellationTokenSource
                    $c2.CancelAfter(8000)
                    $rseg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(, $buf)
                    $r = $ws.ReceiveAsync($rseg, $c2.Token).GetAwaiter().GetResult()
                    if ($r.MessageType -eq [Net.WebSockets.WebSocketMessageType]::Close) { return $null }
                    [void]$sb.Append([Text.Encoding]::UTF8.GetString($buf, 0, $r.Count))
                } while (-not $r.EndOfMessage)
            }
            catch { return $null }
            $txt = $sb.ToString()
            if (-not $txt) { continue }
            $o = $null
            try { $o = $txt | ConvertFrom-Json } catch { continue }
            if ($o.id -eq 2 -and $o.result -and $o.result.cookies) {
                $map = @{}
                foreach ($c in @($o.result.cookies)) {
                    if ($c.domain -match 'quark\.cn' -and $c.name -in @('__pus', '__puus')) { $map[$c.name] = [string]$c.value }
                }
                return $map
            }
        }
        return $null
    }
    catch { return $null }
    finally { if ($ws) { try { $ws.Dispose() } catch { } } }
}

function Get-CookieByLogin {
    param([string]$ProfileDir, [int]$TimeoutSec = 300)

    $exe = Find-BrowserExe
    if (-not $exe) { throw '没找到 Edge / Chrome —— 登录这一步需要浏览器' }

    New-Item -ItemType Directory -Force -Path $ProfileDir | Out-Null
    $port = Get-FreePort
    $argList = @(
        "--remote-debugging-port=$port",
        "--user-data-dir=`"$ProfileDir`"",
        '--remote-allow-origins=*',
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-sync',
        'https://pan.quark.cn/'
    )
    Write-Info ('打开浏览器窗口 (CDP:' + $port + ')，请在窗口里登录夸克')
    $proc = Start-Process -FilePath $exe -ArgumentList $argList -PassThru
    try {
        $deadline = (Get-Date).AddSeconds($TimeoutSec)
        $tick = 0
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Milliseconds 1500
            $tick++
            $map = Get-QuarkCookieMap -Port $port
            if ($map -and $map.ContainsKey('__pus') -and $map.ContainsKey('__puus')) {
                Write-Ok '已拿到登录态'
                return ('__pus=' + $map['__pus'] + '; __puus=' + $map['__puus'])
            }
            if ($tick % 20 -eq 0) {
                $elapsed = [int]($tick * 1.5)
                Write-Host ('    ... 还在等登录（' + $elapsed + 's / ' + $TimeoutSec + 's），窗口里扫码即可') -ForegroundColor DarkGray
            }
        }
        throw ('等待登录超时（' + $TimeoutSec + ' 秒）')
    }
    finally {
        try { & taskkill.exe /PID $proc.Id /T /F 2>$null | Out-Null } catch { }
    }
}

function Assert-Environment {
    $problems = New-Object System.Collections.ArrayList
    if ($PSVersionTable.PSVersion.Major -lt 5) {
        [void]$problems.Add('PowerShell 版本过低（需要 5.1+，当前 ' + $PSVersionTable.PSVersion + '）')
    }
    if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
        [void]$problems.Add('PowerShell 处于受限语言模式 ' + $ExecutionContext.SessionState.LanguageMode + '，可能是组策略/杀软限制，脚本需要 FullLanguage')
    }
    if (-not [Environment]::Is64BitOperatingSystem) {
        [void]$problems.Add('32 位 Windows：自带的 aria2c 是 64 位版本，无法运行')
    }
    if (-not (Find-BrowserExe)) {
        [void]$problems.Add('没找到 Edge / Chrome：夸克的接口只认浏览器上下文，必须有其中之一')
    }
    try {
        $probe = Join-Path $script:Root ('.w_' + [guid]::NewGuid().ToString('N'))
        [IO.File]::WriteAllText($probe, 'x')
        Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
    }
    catch {
        [void]$problems.Add('脚本所在文件夹不可写（' + $script:Root + '）：登录后存不了 cookie.txt。把整个文件夹复制到桌面或「文档」再运行')
    }
    if ($problems.Count -gt 0) {
        foreach ($p in $problems) { Write-Err2 ('环境检查: ' + $p) }
        throw '环境不满足，先按上面的提示处理'
    }
    Write-Ok '环境检查通过'
}

function Initialize-Cookie {
    if ($ForceLogin) { Write-Info '按 -ForceLogin 强制重新登录' }
    elseif (Test-Path -LiteralPath $script:CookieFile) {
        $line = ''
        try { $line = ([IO.File]::ReadAllText($script:CookieFile, [Text.Encoding]::UTF8)).Trim() } catch { }
        if ($line -match '__pus=' -and $line -match '__puus=') {
            Write-Info '检查已有登录态 ...'
            if (Test-Cookie) {
                Write-Ok '登录态有效，跳过登录'
                return $line
            }
            Write-Warn2 '登录态已失效，需要重新登录'
        }
    }

    $ck = Get-CookieByLogin -ProfileDir $script:LoginProfile
    [IO.File]::WriteAllText($script:CookieFile, $ck, (New-Object Text.UTF8Encoding($false)))
    Write-Ok ('已写入 ' + $script:CookieFile)
    if (Test-Cookie) { Write-Ok '登录态校验通过' }
    else { Write-Warn2 '刚拿到的登录态没通过校验，可能是账号风控，重跑一次通常就好' }
    return $ck
}

# ------------------------------------------------------------------ 主流程
Write-Host ''
Write-Host '==================================================' -ForegroundColor Cyan
Write-Host '            夸克网盘 一键下载' -ForegroundColor Cyan
Write-Host '==================================================' -ForegroundColor Cyan
Write-Host ''

$exitCode = 0
try {
    if (-not (Test-Path -LiteralPath $script:MainScript)) {
        throw ('缺少主脚本: ' + $script:MainScript + '（分发时整个文件夹要一起拷）')
    }

    $defaultOut = Join-Path ([Environment]::GetFolderPath('MyDocuments')) '夸克下载'

    [void](Assert-Environment)
    [void](Initialize-Cookie)

    if (-not $ShareUrl) {
        Write-Host ''
        $ShareUrl = (Read-Host '粘贴分享链接').Trim()
    }
    if (-not $ShareUrl) { throw '没有输入分享链接' }

    if (-not $Passcode) {
        $Passcode = (Read-Host '提取码（没有就直接回车）').Trim()
    }

    if (-not $OutDir) {
        $OutDir = (Read-Host ('保存到（回车默认 ' + $defaultOut + '）')).Trim()
        if (-not $OutDir) { $OutDir = $defaultOut }
    }

    Write-Host ''
    Write-Host '--------------------------------------------------' -ForegroundColor DarkGray
    Write-Host ('  链接   : ' + $ShareUrl)
    Write-Host ('  提取码 : ' + $Passcode)
    Write-Host ('  保存到 : ' + $OutDir)
    Write-Host '--------------------------------------------------' -ForegroundColor DarkGray
    Write-Host ''

    $psArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $script:MainScript,
                '-ShareUrl', $ShareUrl, '-OutDir', $OutDir,
                '-Threads', $Threads, '-Jobs', $Jobs)
    if ($Passcode) { $psArgs += @('-Passcode', $Passcode) }
    if ($MaxFiles -gt 0) { $psArgs += @('-MaxFiles', $MaxFiles) }
    if ($MaxFileSizeMB -gt 0) { $psArgs += @('-MaxFileSizeMB', $MaxFileSizeMB) }
    if ($UseCurl) { $psArgs += @('-UseCurl') }
    if ($KeepTemp) { $psArgs += @('-KeepTemp') }

    & powershell @psArgs
    $exitCode = $LASTEXITCODE

    Write-Host ''
    if ($exitCode -eq 0) {
        Write-Ok '全部完成'
        try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $OutDir + '"') | Out-Null } catch { }
    } else {
        Write-Warn2 ('有文件没拿到，退出码 ' + $exitCode)
    }
}
catch {
    Write-Err2 $_.Exception.Message
    $exitCode = 1
}

Write-Host ''
Write-Host '按回车关闭窗口 ...' -ForegroundColor DarkGray
try { [void](Read-Host) } catch { }
exit $exitCode
