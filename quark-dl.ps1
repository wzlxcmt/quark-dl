<#

.SYNOPSIS

    夸克网盘：分享链接 / 自己网盘  ->  CDN 直链  ->  aria2 多线程下载

.DESCRIPTION

    Windows PowerShell 5.1+。HTTP 层用系统自带 curl.exe，下载层用便携 aria2c（quark\tools\ 内）。

    token 接口只认浏览器上下文（curl 直连恒返回 code=15000），所以取 stoken 这一步会拉起一个

    headless Edge/Chrome，用 DevTools 协议在页面里 fetch；其余接口仍走 curl。

    aria2 需要带 Cookie 才不会被 CDN 回 412，且本机 IPv6 到阿里 CDN 不通，固定 --disable-ipv6。

    Cookie 放 quark\cookie.txt（一行：__pus=...; __puus=...），或用 -Cookie 传入。

.EXAMPLE

    .\quark-dl.ps1 -SelfCheck

.EXAMPLE

    .\quark-dl.ps1 -ShareUrl 'https://pan.quark.cn/s/abc123def' -Passcode 'x7k2'

.EXAMPLE

    .\quark-dl.ps1 -ShareUrl 'https://pan.quark.cn/s/abc123def' -ListOnly

.EXAMPLE

    .\quark-dl.ps1 -ShareUrl 'https://pan.quark.cn/s/abc123def' -LinkOnly

.EXAMPLE

    .\quark-dl.ps1 -PdirFid 0 -Flat

#>

[CmdletBinding(DefaultParameterSetName='Share')]

param(

    [Parameter(ParameterSetName='Share', Position=0)]

    [string]$ShareUrl,

    [Parameter(ParameterSetName='Share')]

    [string]$Passcode = '',

    [Parameter(ParameterSetName='Mine')]

    [string]$PdirFid = '0',

    [string]$Cookie,

    [string]$CookieFile,

    [string]$OutDir,

    [string]$Aria2Path,

    [int]$Threads = 16,

    [int]$Jobs = 3,

    [int]$ChunkSizeMB = 1,

    [int]$MaxFiles = 0,

    [int]$MaxFileSizeMB = 0,

    [switch]$Flat,

    [switch]$ListOnly,

    [switch]$LinkOnly,

    [switch]$SelfCheck,

    [switch]$Check,

    [switch]$UseCurl,

    [switch]$KeepTemp

)

$ErrorActionPreference = 'Stop'

try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

$script:ApiBase = 'https://drive-h.quark.cn/1/clouddrive'

$script:UA      = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36'

# drive-h 的 /file/download 会按 UA 判客户端：网页 UA 单文件超 1GB 一律 23018，

# 换成夸克客户端 UA 就正常返回直链。直链本身两种 UA 都能下（实测都是 206）。

$script:ClientUA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) quark-cloud-drive/2.5.20 Chrome/100.0.4896.160 Electron/18.3.5.4 Safari/537.36'

$script:Root    = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }

$script:RunDir  = Join-Path $script:Root ('.run_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))

$script:OutDir  = if ($OutDir) { $OutDir } else { Join-Path $script:Root 'downloads' }

$script:DlDir   = Join-Path $script:Root '.dl_tmp'

$script:Cookie  = $null

$script:Curl    = $null

$script:CdpWs       = $null

$script:CdpId       = 100

$script:CdpBuf      = $null

$script:BrowserProc = $null

# ------------------------------------------------------------------ 输出

function Write-Info  { param($m) Write-Host "[*] $m" -ForegroundColor Cyan }

function Write-Ok    { param($m) Write-Host "[+] $m" -ForegroundColor Green }

function Write-Warn2 { param($m) Write-Host "[!] $m" -ForegroundColor Yellow }

function Write-Err2  { param($m) Write-Host "[x] $m" -ForegroundColor Red }

function Get-CurlExe {

    if ($script:Curl) { return $script:Curl }

    $c = Join-Path $env:SystemRoot 'System32\curl.exe'

    if (Test-Path $c) { $script:Curl = $c; return $c }

    $cmd = Get-Command curl.exe -ErrorAction SilentlyContinue

    if ($cmd) { $script:Curl = $cmd.Source; return $script:Curl }

    throw 'curl.exe 缺失（Windows 10 1803+ 自带）'

}

function Format-Size {

    param([double]$b)

    if ($b -ge 1GB) { return ('{0:N2} GB' -f ($b / 1GB)) }

    if ($b -ge 1MB) { return ('{0:N2} MB' -f ($b / 1MB)) }

    if ($b -ge 1KB) { return ('{0:N1} KB' -f ($b / 1KB)) }

    return ('{0:N0} B' -f $b)

}

function Get-SafeName {

    param([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) { return 'unnamed' }

    $bad = @([IO.Path]::GetInvalidFileNameChars()) + @([char[]]'<>:"/\|?*')

    $sb = New-Object Text.StringBuilder

    foreach ($ch in $Name.ToCharArray()) {

        if ($bad -contains $ch) { [void]$sb.Append('_') } else { [void]$sb.Append($ch) }

    }

    $n = $sb.ToString().Trim()

    while ($n.EndsWith('.')) { $n = $n.Substring(0, $n.Length - 1) }

    if ($n.Length -gt 180) {

        $ext = [IO.Path]::GetExtension($n)

        $n = $n.Substring(0, 170) + $ext

    }

    if ($n.Length -eq 0) { $n = 'unnamed' }

    return $n

}

function Get-QuarkHint {

    param($Code, $Message)

    $msg = [string]$Message

    switch ([int]$Code) {

        15000 { return '参数或登录态异常：先跑 -SelfCheck；分享链接确认是 /s/<pwd_id> 形式' }

        31001 { return 'Cookie 失效：重跑一次会自动弹登录，或手动更新 cookie.txt' }

        31002 { return 'Cookie 字段不全：需要 __pus 与 __puus 同时存在' }

        31003 { return '账号凭证过期：重新登录夸克网页版再取 Cookie' }

        41004 { return '直链或分享已失效：重跑一次重新取链' }

        41006 {

            if ($msg -match '不存在') { return '分享不存在或已被删除：检查链接' }

            return '文件被风控：换时段重试，或先用客户端转存'

        }

        41008 { return '分享被屏蔽：无法转存' }

        41009 { return '分享需要提取码：补 -Passcode' }

        23018 {

            if ($msg -match 'size limit') { return '单文件超过账号的下载大小限制（免费账号通常 1GB）：这一个下不了，其余文件会继续' }

            return '网盘空间不足：清理自己网盘后再转存'

        }

        default { return $null }

    }

}

function Resolve-RelPath {

    param([string]$Rel)

    $parts = $Rel -split '[\\/]+' | Where-Object { $_ -ne '' } | ForEach-Object { Get-SafeName $_ }

    return ($parts -join '\')

}

# ------------------------------------------------------------------ Cookie

function Resolve-Cookie {

    if ($script:Cookie) { return $script:Cookie }

    if ($Cookie) { $script:Cookie = $Cookie.Trim(); return $script:Cookie }

    $cands = New-Object System.Collections.ArrayList

    if ($CookieFile) { [void]$cands.Add($CookieFile) }

    [void]$cands.Add((Join-Path $script:Root 'cookie.txt'))

    if ($PSScriptRoot) { [void]$cands.Add((Join-Path $PSScriptRoot 'cookie.txt')) }

    foreach ($f in $cands) {

        if ($f -and (Test-Path -LiteralPath $f)) {

            $line = (Get-Content -LiteralPath $f -Raw -Encoding UTF8)

            if ($line) { $line = $line.Trim() }

            if ($line) {

                Write-Info ('Cookie 来源: ' + $f)

                $script:Cookie = (($line -replace '\r?\n', ' ') -replace '\s{2,}', ' ')

                return $script:Cookie

            }

        }

    }

    throw '缺少 Cookie：先跑 拿Cookie.cmd（或把 __pus=...; __puus=... 存到 quark\cookie.txt）'

}

# ------------------------------------------------------------------ 浏览器 / CDP 会话

# drive-h 的 API 只认浏览器上下文：curl/Invoke-WebRequest 直连要么 15000，要么被判 guest。

# 所以整个 API 层跑在 headless 浏览器里，并且先把 cookie.txt 的 __pus/__puus 注入浏览器，

# 保证 stoken 与 cookie 属于同一个会话（否则 save 会 31001 require login [guest]）。

function Find-BrowserExe {

    $pf86 = ${env:ProgramFiles(x86)}

    $cands = @()

    if ($pf86) { $cands += (Join-Path $pf86 'Microsoft\Edge\Application\msedge.exe') }

    if ($env:ProgramFiles) { $cands += (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe') }

    if ($env:ProgramFiles) { $cands += (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe') }

    if ($pf86) { $cands += (Join-Path $pf86 'Google\Chrome\Application\chrome.exe') }

    if ($env:LOCALAPPDATA) { $cands += (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe') }

    foreach ($c in $cands) {

        if ($c -and (Test-Path -LiteralPath $c)) { return $c }

    }

    return $null

}

function Get-FreePort {

    $l = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 0)

    $l.Start()

    $p = $l.LocalEndpoint.Port

    $l.Stop()

    return $p

}

# 读本地 CDP 端点：必须绕开一切代理。curl 会读 HTTPS_PROXY/HTTP_PROXY 环境变量，

# 有人开着 Clash/代理软件时 127.0.0.1 的请求也会被塞进代理，直接连不上。

function Get-JsonFromUrl {

    param([string]$Url)

    $wc = New-Object System.Net.WebClient

    $wc.Proxy = $null

    $wc.Encoding = [Text.Encoding]::UTF8

    try { return $wc.DownloadString($Url) }

    finally { $wc.Dispose() }

}

function ConvertFrom-CookieString {

    param([string]$s)

    $h = @{}

    foreach ($p in ($s -split ';')) {

        $p = $p.Trim()

        if ($p -match '^([^=]+)=(.*)$') { $h[$Matches[1].Trim()] = $Matches[2].Trim() }

    }

    return $h

}

function Send-CdpCommand {

    param([string]$Method, $Params)

    if (-not $script:CdpWs) { throw 'CDP 会话未建立' }

    $script:CdpId++

    $id = $script:CdpId

    $obj = @{ id = $id; method = $Method }

    if ($null -ne $Params) { $obj.params = $Params }

    $json = $obj | ConvertTo-Json -Compress -Depth 12

    $bytes = [Text.Encoding]::UTF8.GetBytes($json)

    $seg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(, $bytes)

    $script:CdpWs.SendAsync($seg, [Net.WebSockets.WebSocketMessageType]::Text, $true, [Threading.CancellationToken]::None).GetAwaiter().GetResult() | Out-Null

    $deadline = (Get-Date).AddSeconds(90)

    while ((Get-Date) -lt $deadline) {

        $sb = New-Object Text.StringBuilder

        try {

            do {

                $c2 = New-Object System.Threading.CancellationTokenSource

                $c2.CancelAfter(20000)

                $rseg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(, $script:CdpBuf)

                $r = $script:CdpWs.ReceiveAsync($rseg, $c2.Token).GetAwaiter().GetResult()

                if ($r.MessageType -eq [Net.WebSockets.WebSocketMessageType]::Close) { throw 'DevTools 连接已关闭' }

                [void]$sb.Append([Text.Encoding]::UTF8.GetString($script:CdpBuf, 0, $r.Count))

            } while (-not $r.EndOfMessage)

        }

        catch {

            if ($_.Exception -is [System.OperationCanceledException]) { continue }

            throw

        }

        $txt = $sb.ToString()

        if (-not $txt) { continue }

        $o = $null

        try { $o = $txt | ConvertFrom-Json } catch { continue }

        if ($o.id -eq $id) { return $o }

    }

    throw ('CDP 命令超时: ' + $Method)

}

# 上一个实例被强杀时，headless 浏览器的子进程会残留并锁住 profile 目录，

# 导致新实例一启动就静默退出（表现为 "CDP 端口没起来"）。开一个前先清一遍。

function Clear-StaleBrowser {

    param([string]$ProfileDir)

    if (-not $ProfileDir) { return }

    $pat = [regex]::Escape($ProfileDir)

    foreach ($pn in @('msedge.exe', 'chrome.exe')) {

        Get-CimInstance Win32_Process -Filter "Name='$pn'" -ErrorAction SilentlyContinue |

            Where-Object { $_.CommandLine -and $_.CommandLine -match $pat } |

            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

    }

    Start-Sleep -Milliseconds 300

    $lock = Join-Path $ProfileDir 'lockfile'

    if (Test-Path -LiteralPath $lock) { Remove-Item -LiteralPath $lock -Force -ErrorAction SilentlyContinue }

}

function Start-CdpSession {

    if ($script:CdpWs) { return }

    $exe = Find-BrowserExe

    if (-not $exe) { throw '需要 Edge / Chrome：drive-h 的 API 只认浏览器上下文' }

    $port = Get-FreePort
    $prof = Join-Path $script:Root '.cdp-profile'
    try { New-Item -ItemType Directory -Force -Path $prof | Out-Null }
    catch {
        $prof = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'quark-dl-profile'
        New-Item -ItemType Directory -Force -Path $prof | Out-Null
    }
    Clear-StaleBrowser -ProfileDir $prof

    $argList = @(

        "--remote-debugging-port=$port",

        "--user-data-dir=`"$prof`"",

        '--headless=new',

        '--no-first-run',

        '--no-default-browser-check',

        '--disable-sync',

        '--disable-extensions',

        '--remote-allow-origins=*',

        'about:blank'

    )

    Write-Info ('拉起 headless 浏览器做 API 会话 (CDP:' + $port + ')')

    $script:BrowserProc = Start-Process -FilePath $exe -ArgumentList $argList -PassThru

    $pageWs = $null

    $deadline = (Get-Date).AddSeconds(25)

    while ((Get-Date) -lt $deadline -and -not $pageWs) {

        Start-Sleep -Milliseconds 300

        $raw = $null

        try { $raw = Get-JsonFromUrl ("http://127.0.0.1:$port/json/list") } catch { $raw = $null }

        if ($raw) {

            $o = $null

            try { $o = $raw | ConvertFrom-Json } catch { }

            if ($o) {

                $arr = if ($o -is [System.Array]) { $o } else { @($o) }

                $pg = $arr | Where-Object { $_.type -eq 'page' -and $_.webSocketDebuggerUrl -and $_.url -match 'pan\.quark\.cn' } | Select-Object -First 1

                if (-not $pg) { $pg = $arr | Where-Object { $_.type -eq 'page' -and $_.webSocketDebuggerUrl } | Select-Object -First 1 }

                if ($pg) { $pageWs = [string]$pg.webSocketDebuggerUrl }

            }

        }

    }

    if (-not $pageWs) { throw 'CDP 端口没起来（浏览器被策略拦？）' }

    $ws = New-Object System.Net.WebSockets.ClientWebSocket

    $cts = New-Object System.Threading.CancellationTokenSource

    $cts.CancelAfter(20000)

    $ws.ConnectAsync([Uri]$pageWs, $cts.Token).GetAwaiter().GetResult() | Out-Null

    if ($ws.State -ne [Net.WebSockets.WebSocketState]::Open) { throw ('DevTools 连接未打开: ' + $ws.State) }

    $script:CdpWs = $ws

    $script:CdpId = 100

    $script:CdpBuf = New-Object byte[] 4194304

    [void](Send-CdpCommand 'Network.enable' $null)

    $pairs = ConvertFrom-CookieString $script:Cookie

    $cookies = @()

    foreach ($k in $pairs.Keys) {

        $cookies += @{ name = $k; value = [string]$pairs[$k]; domain = '.quark.cn'; path = '/'; secure = $false; httpOnly = $false }

    }

    if ($cookies.Count -gt 0) {

        [void](Send-CdpCommand 'Network.setCookies' @{ cookies = $cookies })

        Write-Info ('已把 ' + $cookies.Count + ' 个 cookie 注入浏览器会话')

    }

    [void](Send-CdpCommand 'Page.navigate' @{ url = 'https://pan.quark.cn/' })

    Start-Sleep -Milliseconds 2000

}

function Stop-CdpSession {

    if ($script:CdpWs) { try { $script:CdpWs.Dispose() } catch { }; $script:CdpWs = $null }

    if ($script:BrowserProc) {

        try { & taskkill.exe /PID $script:BrowserProc.Id /T /F 2>$null | Out-Null } catch { }

        $script:BrowserProc = $null

    }

    # taskkill /T 偶尔漏掉被 Edge 重新挂到别的父进程下的子进程，再按 profile 路径扫一遍

    $prof = Join-Path $script:Root '.cdp-profile'

    if (Test-Path -LiteralPath $prof) { Clear-StaleBrowser -ProfileDir $prof }

}

function Invoke-CdpFetch {

    param(

        [Parameter(Mandatory)][string]$Url,

        [ValidateSet('GET','POST')][string]$Method = 'GET',

        $Body = $null

    )

    $opts = @{ method = $Method; credentials = 'include'; headers = @{ 'Accept' = 'application/json, text/plain, */*' } }

    if ($null -ne $Body) {

        $opts['headers']['Content-Type'] = 'application/json'

        $opts['body'] = ($Body | ConvertTo-Json -Compress -Depth 8)

    }

    $optsJson = $opts | ConvertTo-Json -Compress -Depth 8

    $js = "fetch('$Url', $optsJson).then(r=>r.text()).catch(e=>'__ERR__'+e)"

    $res = Send-CdpCommand 'Runtime.evaluate' @{ expression = $js; returnByValue = $true; awaitPromise = $true }

    if ($res.result.exceptionDetails) { throw ('页面执行异常: ' + $res.result.exceptionDetails.text) }

    $val = $res.result.result.value

    if ($null -eq $val) { throw '浏览器 fetch 返回空' }

    $val = [string]$val

    if ($val -match '^__ERR__') { throw ('浏览器 fetch 失败: ' + $val) }

    return $val

}

# ------------------------------------------------------------------ HTTP

function Invoke-QuarkApi {

    param(

        [ValidateSet('GET','POST')][string]$Method = 'GET',

        [Parameter(Mandatory)][string]$Path,

        $Body = $null,

        [int]$Retry = 2,

        [switch]$AllowError

    )

    $url = $script:ApiBase + $Path

    $raw = $null

    $lastErr = $null

    for ($i = 0; $i -le $Retry; $i++) {

        try { $raw = Invoke-CdpFetch -Url $url -Method $Method -Body $Body; $lastErr = $null; break }

        catch {

            $lastErr = $_

            if ($i -lt $Retry) { Start-Sleep -Milliseconds (600 * ($i + 1)) }

        }

    }

    if ($lastErr) { throw $lastErr.Exception.Message }

    if ([string]::IsNullOrWhiteSpace($raw)) { throw "空响应: $Method $Path" }

    $obj = $null

    try { $obj = $raw | ConvertFrom-Json } catch { throw "JSON 解析失败: $Method $Path -> $raw" }

    if ($obj.code -ne 0) {

        if ($AllowError) { return $obj }

        $hint = Get-QuarkHint $obj.code $obj.message

        $tail = if ($hint) { "  ==> $hint" } else { '' }

        throw "接口异常 code=$($obj.code) msg=$($obj.message)$tail"

    }

    return $obj

}

# ------------------------------------------------------------------ aria2

function Resolve-Aria2 {

    if ($Aria2Path -and (Test-Path -LiteralPath $Aria2Path)) { return (Resolve-Path -LiteralPath $Aria2Path).Path }

    $cmd = Get-Command aria2c -ErrorAction SilentlyContinue

    if ($cmd) { return $cmd.Source }

    $tools = Join-Path $script:Root 'tools'

    if (Test-Path -LiteralPath $tools) {

        $hit = Get-ChildItem -LiteralPath $tools -Recurse -Filter aria2c.exe -ErrorAction SilentlyContinue |

               Sort-Object FullName -Descending | Select-Object -First 1

        if ($hit) { return $hit.FullName }

    }

    $known = @(

        (Join-Path $env:ProgramFiles 'Motrix\resources\engine\aria2c.exe'),

        (Join-Path ${env:ProgramFiles(x86)} 'Motrix\resources\engine\aria2c.exe'),

        (Join-Path $env:LOCALAPPDATA 'Programs\Motrix\resources\engine\aria2c.exe'),

        (Join-Path $env:APPDATA 'Motrix\resources\engine\aria2c.exe')

    )

    foreach ($k in $known) {

        if ($k -and (Test-Path -LiteralPath $k)) { return $k }

    }

    foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:LOCALAPPDATA, 'C:\')) {

        if (-not $root -or -not (Test-Path -LiteralPath $root)) { continue }

        try {

            $f = Get-ChildItem -LiteralPath $root -Filter aria2c.exe -Recurse -Depth 3 -ErrorAction SilentlyContinue |

                 Select-Object -First 1

            if ($f) { return $f.FullName }

        } catch { }

    }

    return $null

}

# ------------------------------------------------------------------ 临时下载目录

# aria2 在本机只能写脚本所在盘，所以先落本地再搬。脚本放在不可写位置（Program Files、

# 只读共享、直接双击 zip 内文件）时退到 LOCALAPPDATA，避免整个流程卡死在这里。

function Resolve-DownloadDir {

    $cand = Join-Path $script:Root '.dl_tmp'

    try {

        New-Item -ItemType Directory -Force -Path $cand | Out-Null

        $probe = Join-Path $cand ('.w_' + [guid]::NewGuid().ToString('N'))

        [IO.File]::WriteAllText($probe, 'x')

        Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue

        return $cand

    }

    catch {

        $alt = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'quark-dl-tmp'

        New-Item -ItemType Directory -Force -Path $alt | Out-Null

        Write-Warn2 ('脚本目录不可写，临时下载目录改用 ' + $alt)

        return $alt

    }

}

# ------------------------------------------------------------------ 自检

function Invoke-SelfCheck {

    Write-Info '================ 环境体检 ================'

    $ok = $true

    try { $c = Get-CurlExe; Write-Ok ('curl      : ' + ((& $c --version) | Select-Object -First 1)) }

    catch { Write-Warn2 'curl      : 未找到（不影响主流程：API 走浏览器，aria2 负责下载）' }

    $a = Resolve-Aria2

    if ($a) { Write-Ok ('aria2c    : ' + ((& $a --version) | Select-Object -First 1) + '  ' + $a) }

    else { Write-Warn2 'aria2c    : 未找到，将退回内置分段下载器（慢）' }

    $bx = Find-BrowserExe

    if ($bx) { Write-Ok ('浏览器    : ' + $bx + '  (取 token 用)') }

    else { Write-Warn2 '浏览器    : 未找到 Edge/Chrome —— 取 token 会失败'; $ok = $false }

    Write-Ok ('PowerShell: ' + $PSVersionTable.PSVersion)

    $hasCookie = $false

    try { [void](Resolve-Cookie); $hasCookie = $true } catch { }

    if ($hasCookie) {

        $ck = $script:Cookie

        $p1 = $ck -match '__pus='

        $p2 = $ck -match '__puus='

        if ($p1 -and $p2) { Write-Ok 'cookie    : 含 __pus / __puus' }

        else { Write-Warn2 ("cookie    : 字段不全 __pus=" + $p1 + ' __puus=' + $p2); $ok = $false }

        try {

            Start-CdpSession

            $r = Invoke-QuarkApi -Path ('/file/sort?pr=ucpro&fr=pc&pdir_fid=0&_page=1&_size=1&_fetch_total=1&_t=' + [DateTimeOffset]::Now.ToUnixTimeMilliseconds()) -AllowError -Retry 0

            if ($r.code -eq 0) { Write-Ok ('API 连通  : 正常，账号根目录条目 ' + $r.metadata._total) }

            else {

                $hint = Get-QuarkHint $r.code $r.message

                if (-not $hint) { $hint = 'Cookie 多半已过期' }

                Write-Warn2 ('API 连通  : code=' + $r.code + ' msg=' + $r.message + '  ->  ' + $hint)

                $ok = $false

            }

        } catch { Write-Warn2 ('API 连通  : ' + $_.Exception.Message) }

        finally { Stop-CdpSession }

    } else {

        Write-Warn2 'cookie    : 未配置（跳过在线校验）'

    }

    Write-Info ('输出目录  : ' + $script:OutDir)

    Write-Info ('脚本目录  : ' + $script:Root)

    if ($ok) { Write-Ok '体检通过' } else { Write-Warn2 '体检有告警，按提示补齐后重跑' }

    return $ok

}

# ------------------------------------------------------------------ 分享遍历

function Get-ShareFileList {

    param([string]$PwdId, [string]$Stoken, [string]$PdirFid = '0')

    $acc = New-Object System.Collections.ArrayList

    $page = 1

    $total = -1

    do {

        $q = '/share/sharepage/detail?pr=ucpro&fr=pc&uc_param_str=&ver=2' +

             "&pwd_id=$PwdId&stoken=$([uri]::EscapeDataString($Stoken))" +

             "&pdir_fid=$PdirFid&force=0&_page=$page&_size=50&_fetch_total=1&_fetch_all=0" +

             '&_fetch_banner=1&_fetch_share=1&fetch_relate_conversation=1' +

             '&_sort=file_type:asc,file_name:asc&_t=' + [DateTimeOffset]::Now.ToUnixTimeMilliseconds()

        $d = Invoke-QuarkApi -Path $q

        $list = @($d.data.list)

        foreach ($x in $list) { [void]$acc.Add($x) }

        if ($total -lt 0) { try { $total = [int]$d.metadata._total } catch { $total = $list.Count } }

        if ($list.Count -eq 0) { break }

        $page++

    } while ($acc.Count -lt $total -and $page -le 100)

    return $acc

}

function Get-ShareAllFiles {

    param([string]$PwdId, [string]$Stoken, [switch]$NoRecurse)

    $files = New-Object System.Collections.ArrayList

    $q = New-Object System.Collections.Queue

    $q.Enqueue([pscustomobject]@{ Fid = '0'; Prefix = '' })

    while ($q.Count -gt 0) {

        $node = $q.Dequeue()

        $list = Get-ShareFileList -PwdId $PwdId -Stoken $Stoken -PdirFid $node.Fid

        foreach ($it in $list) {

            if ($it.dir) {

                if (-not $NoRecurse) {

                    $q.Enqueue([pscustomobject]@{ Fid = [string]$it.fid; Prefix = ($node.Prefix + [string]$it.file_name + '\') })

                }

            } else {

                [void]$files.Add([pscustomobject]@{

                    Fid    = [string]$it.fid

                    Token  = [string]$it.share_fid_token

                    Name   = [string]$it.file_name

                    Rel    = ($node.Prefix + [string]$it.file_name)

                    Size   = [double]$it.size

                })

            }

        }

    }

    return $files

}

function Save-ShareBatch {

    param([string]$PwdId, [string]$Stoken, $Items)

    $fids   = @($Items | ForEach-Object { $_.Fid })

    $tokens = @($Items | ForEach-Object { $_.Token })

    $body = @{

        fid_list       = $fids

        fid_token_list = $tokens

        to_pdir_fid    = '0'

        pwd_id         = $PwdId

        stoken         = $Stoken

        pdir_fid       = '0'

        scene          = 'link'

    }

    $r = Invoke-QuarkApi -Method POST -Path '/share/sharepage/save?pr=ucpro&fr=pc' -Body $body

    $taskId = [string]$r.data.task_id

    for ($i = 0; $i -lt 300; $i++) {

        Start-Sleep -Milliseconds 800

        $t = Invoke-QuarkApi -Path ('/task?pr=ucpro&fr=pc&task_id=' + $taskId + '&retry_index=0&_t=' + [DateTimeOffset]::Now.ToUnixTimeMilliseconds()) -Retry 1

        $st = [int]$t.data.status

        if ($st -eq 2) { return @($t.data.save_as.save_as_top_fids) }

        if ($st -eq 3 -or $st -lt 0) { throw ('转存失败 status=' + $st + ' msg=' + $t.data.message) }

    }

    throw '转存超时 240s'

}

# ------------------------------------------------------------------ 自己网盘遍历

function Get-DriveFiles {

    param([string]$PdirFid = '0', [switch]$NoRecurse)

    $acc = New-Object System.Collections.ArrayList

    $q = New-Object System.Collections.Queue

    $q.Enqueue([pscustomobject]@{ Fid = $PdirFid; Prefix = '' })

    while ($q.Count -gt 0) {

        $node = $q.Dequeue()

        $page = 1

        $total = -1

        do {

            $query = '/file/sort?pr=ucpro&fr=pc&pdir_fid=' + $node.Fid +

                     "&_page=$page&_size=100&_fetch_total=1&_fetch_all=0" +

                     '&_sort=file_type:asc,file_name:asc&_t=' + [DateTimeOffset]::Now.ToUnixTimeMilliseconds()

            $d = Invoke-QuarkApi -Path $query

            $list = @($d.data.list)

            if ($total -lt 0) { try { $total = [int]$d.metadata._total } catch { $total = $list.Count } }

            foreach ($it in $list) {

                if ($it.dir) {

                    if (-not $NoRecurse) { $q.Enqueue([pscustomobject]@{ Fid = [string]$it.fid; Prefix = ($node.Prefix + [string]$it.file_name + '\') }) }

                } else {

                    [void]$acc.Add([pscustomobject]@{

                        Fid  = [string]$it.fid

                        Name = [string]$it.file_name

                        Rel  = ($node.Prefix + [string]$it.file_name)

                        Size = [double]$it.size

                    })

                }

            }

            if ($list.Count -eq 0) { break }

            $page++

        } while ((($page - 1) * 100) -lt $total -and $page -le 200)

    }

    return $acc

}

# ------------------------------------------------------------------ 直链

# 用夸克客户端 UA 单独取一个文件的直链，专治网页 UA 的 1GB 限额。

# 注意：这里走 .NET WebClient 而不是 curl —— 同一个请求用 curl 发会被 drive-h 回 15000，

# 换成 WebClient / HttpWebRequest 就正常（实测 code=0）。

function Get-DirectLinkViaClientUA {

    param([string]$Fid)

    try {

        $url = $script:ApiBase + '/file/download?pr=ucpro&fr=pc'

        $body = (@{ fids = @($Fid) } | ConvertTo-Json -Compress -Depth 5)

        $wc = New-Object System.Net.WebClient

        $wc.Encoding = [Text.Encoding]::UTF8

        $wc.Headers.Add('Cookie', $script:Cookie)

        $wc.Headers.Add('User-Agent', $script:ClientUA)

        $wc.Headers.Add('Referer', 'https://pan.quark.cn/')

        $wc.Headers.Add('Content-Type', 'application/json')

        try { $resp = $wc.UploadString($url, 'POST', $body) } finally { $wc.Dispose() }

        $o = $null

        try { $o = $resp | ConvertFrom-Json } catch { return $null }

        if ($o.code -ne 0) { return $null }

        foreach ($d in @($o.data)) { if ($d.download_url) { return $d } }

        return $null

    }

    catch { return $null }

}

function Get-DirectLinks {

    param([string[]]$Fids)

    $map = @{}

    $failed = @{}

    $batch = 40

    for ($i = 0; $i -lt $Fids.Count; $i += $batch) {

        $end = [Math]::Min($i + $batch - 1, $Fids.Count - 1)

        $slice = @($Fids[$i..$end])

        $r = Invoke-QuarkApi -Method POST -Path '/file/download?pr=ucpro&fr=pc' -Body @{ fids = $slice } -AllowError

        if ($r.code -eq 0) {

            foreach ($d in @($r.data)) { if ($d.download_url) { $map[[string]$d.fid] = $d } }

            continue

        }

        # 整批失败时逐个重试：最常见的原因是一批里有个文件超过了账号的下载大小限制，

        # 不该因为一个 1.8GB 的文件把剩下的小文件全废掉。

        if ($slice.Count -gt 1) {

            Write-Warn2 ('批量取链失败（' + $r.message + '），改为逐个重试 ...')

            foreach ($f in $slice) {

                $r1 = Invoke-QuarkApi -Method POST -Path '/file/download?pr=ucpro&fr=pc' -Body @{ fids = @($f) } -AllowError

                if ($r1.code -eq 0) {

                    foreach ($d in @($r1.data)) { if ($d.download_url) { $map[[string]$d.fid] = $d } }

                }

                elseif ([string]$r1.message -match 'size limit') {

                    # 网页 UA 被 1GB 限额挡住，换客户端 UA 再试一次

                    $alt = Get-DirectLinkViaClientUA -Fid $f

                    if ($alt) {

                        $map[$f] = $alt

                        Write-Info ('   用客户端 UA 取到了超限文件的直链: ' + $alt.file_name)

                    } else {

                        $failed[$f] = [string]$r1.message

                    }

                }

                else {

                    $failed[$f] = [string]$r1.message

                }

            }

        } else {

            if ([string]$r.message -match 'size limit') {

                $alt = Get-DirectLinkViaClientUA -Fid $slice[0]

                if ($alt) {

                    $map[$slice[0]] = $alt

                    Write-Info ('   用客户端 UA 取到了超限文件的直链: ' + $alt.file_name)

                } else {

                    $failed[$slice[0]] = [string]$r.message

                }

            } else {

                $failed[$slice[0]] = [string]$r.message

            }

        }

    }

    return [pscustomobject]@{ Links = $map; Failed = $failed }

}

# ------------------------------------------------------------------ 兜底下载器

function Invoke-RangeDownload {

    param([string]$Url, [string]$Dest, [int]$Parts = 8)

    $curl = Get-CurlExe

    $head = (@(& $curl -sIL -m 30 -H ('User-Agent: ' + $script:UA) -H 'Referer: https://pan.quark.cn/' -H ('Cookie: ' + $script:Cookie) $Url)) -join "`n"

    $size = [int64]0

    foreach ($line in ($head -split "`n")) {

        if ($line -match '^(?i)content-length:\s*(\d+)') { $size = [int64]$Matches[1] }

    }

    if ($size -le 0) {

        & $curl -sSL -m 0 --retry 3 -H ('User-Agent: ' + $script:UA) -H 'Referer: https://pan.quark.cn/' -H ('Cookie: ' + $script:Cookie) -o $Dest $Url

        return ($LASTEXITCODE -eq 0)

    }

    $parts = [Math]::Max(1, [Math]::Min($Parts, [int][Math]::Ceiling($size / 4MB)))

    $chunk = [int64][Math]::Ceiling($size / $parts)

    $jobs = @()

    for ($i = 0; $i -lt $parts; $i++) {

        $s = $i * $chunk

        $e = [Math]::Min($size - 1, $s + $chunk - 1)

        $tmp = "$Dest.part$i"

        $jobs += Start-Job -ScriptBlock {

            param($curl, $url, $s, $e, $tmp, $ua, $ck)

            & $curl -sSL -m 0 --retry 3 -H ("User-Agent: $ua") -H 'Referer: https://pan.quark.cn/' -H ("Cookie: $ck") -H ("Range: bytes=$s-$e") -o $tmp $url 2>$null

            return ($LASTEXITCODE -eq 0)

        } -ArgumentList $curl, $Url, $s, $e, $tmp, $script:UA, $script:Cookie

    }

    $jobs | Wait-Job | Out-Null

    $okAll = $true

    foreach ($j in $jobs) {

        if (-not (Receive-Job $j)) { $okAll = $false }

        Remove-Job $j

    }

    if (-not $okAll) {

        for ($i = 0; $i -lt $parts; $i++) { Remove-Item -LiteralPath "$Dest.part$i" -Force -ErrorAction SilentlyContinue }

        return $false

    }

    $fs = [IO.File]::Create($Dest)

    for ($i = 0; $i -lt $parts; $i++) {

        $p = "$Dest.part$i"

        $bytes = [IO.File]::ReadAllBytes($p)

        $fs.Write($bytes, 0, $bytes.Length)

        Remove-Item -LiteralPath $p -Force

    }

    $fs.Close(); $fs.Dispose()

    return $true

}

# ================================================================== 主流程

# 脚本可能被放到 Program Files / 只读共享 / 直接从 zip 里双击，这些位置写不了。

# 三处临时目录各自退到用户可写目录，避免一上来就崩。

try { New-Item -ItemType Directory -Force -Path $script:RunDir | Out-Null }

catch {

    $script:RunDir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) ('quark-run_' + [guid]::NewGuid().ToString('N'))

    New-Item -ItemType Directory -Force -Path $script:RunDir | Out-Null

    Write-Warn2 ('脚本目录不可写，临时目录改用 ' + $script:RunDir)

}

try { New-Item -ItemType Directory -Force -Path $script:OutDir | Out-Null }

catch {

    $script:OutDir = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'quark-downloads'

    New-Item -ItemType Directory -Force -Path $script:OutDir | Out-Null

    Write-Warn2 ('输出目录不可写，改用 ' + $script:OutDir)

}

# ---------- -Check：只验证登录态（走浏览器通道，和真正下载一致），供一键脚本判断要不要弹登录

if ($Check) {

    $rc = 0

    try {

        [void](Resolve-Cookie)

        Start-CdpSession

        $r = Invoke-QuarkApi -Path ('/file/sort?pr=ucpro&fr=pc&pdir_fid=0&_page=1&_size=1&_fetch_total=1&_t=' + [DateTimeOffset]::Now.ToUnixTimeMilliseconds()) -AllowError -Retry 0

        if ($r.code -eq 0) { Write-Host 'COOKIE_OK' }

        else { Write-Host ('COOKIE_BAD code=' + $r.code + ' msg=' + $r.message); $rc = 3 }

    }

    catch {

        Write-Host ('COOKIE_ERR ' + $_.Exception.Message)

        $rc = 4

    }

    finally {

        Stop-CdpSession

        if (Test-Path -LiteralPath $script:RunDir) { Remove-Item -LiteralPath $script:RunDir -Recurse -Force -ErrorAction SilentlyContinue }

    }

    exit $rc

}

$exitCode = 0

try {

    if ($SelfCheck) { [void](Invoke-SelfCheck); return }

    [void](Resolve-Cookie)

    Start-CdpSession

    # ---------- 1. 收集条目

    $items = New-Object System.Collections.ArrayList

    if ($ShareUrl) {

        if ($ShareUrl -notmatch '/s/([0-9a-zA-Z]+)') { throw "无法从链接解析 pwd_id: $ShareUrl" }

        $pwdId = $Matches[1]

        if (-not $Passcode -and $ShareUrl -match '[?&]pwd=([0-9a-zA-Z]+)') { $Passcode = $Matches[1]; Write-Info ('从链接里取到提取码: ' + $Passcode) }

        Write-Info ('分享 pwd_id: ' + $pwdId)

        $tok = Invoke-QuarkApi -Method POST -Path '/share/sharepage/token?pr=ucpro&fr=pc&uc_param_str=' -Body @{ pwd_id = $pwdId; passcode = $Passcode; support_visit_limit_private_share = $true }

        $stoken = [string]$tok.data.stoken

        if (-not $stoken) { throw 'token 响应里没有 stoken' }

        Write-Ok 'stoken 就绪'

        $shareItems = @(Get-ShareAllFiles -PwdId $pwdId -Stoken $stoken -NoRecurse:$Flat)

        Write-Ok ('分享内文件数: ' + $shareItems.Count)

        $show = $shareItems.Count

        if (-not $ListOnly -and $show -gt 20) { $show = 20 }

        for ($n = 0; $n -lt $show; $n++) { Write-Host ('    {0,10}  {1}' -f (Format-Size $shareItems[$n].Size), $shareItems[$n].Rel) }

        if ($show -lt $shareItems.Count) { Write-Info ('... 其余 ' + ($shareItems.Count - $show) + ' 个略，-ListOnly 看全量') }

        if ($ListOnly) { return }

        if ($shareItems.Count -eq 0) { throw '分享内没有可下载文件（提取码错误 / 分享失效 / 只有空目录）' }

        # 超过账号下载上限的文件即使转存成功也取不到直链，白白占网盘空间。

        # 用 -MaxFileSizeMB 在转存前就挑出来，默认 0 = 不过滤。

        if ($MaxFileSizeMB -gt 0) {

            $limitBytes = [double]$MaxFileSizeMB * 1MB

            $tooBig = @($shareItems | Where-Object { [double]$_.Size -gt $limitBytes })

            if ($tooBig.Count -gt 0) {

                Write-Warn2 ('-MaxFileSizeMB ' + $MaxFileSizeMB + '：跳过 ' + $tooBig.Count + ' 个超大文件（不转存、不占网盘）')

                foreach ($x in $tooBig) { Write-Warn2 ('   跳过 ' + (Format-Size $x.Size) + '  ' + $x.Rel) }

                $shareItems = @($shareItems | Where-Object { [double]$_.Size -le $limitBytes })

            }

            if ($shareItems.Count -eq 0) { throw ('全部文件都超过 ' + $MaxFileSizeMB + ' MB，没有可下载的') }

        }

        # -MaxFiles 在转存之前就裁掉，避免为了下 1 个文件把整个分享都转存进网盘

        if ($MaxFiles -gt 0 -and $shareItems.Count -gt $MaxFiles) {

            $shareItems = @($shareItems | Select-Object -First $MaxFiles)

            Write-Info ('-MaxFiles ' + $MaxFiles + '：只转存/下载前 ' + $MaxFiles + ' 个')

        }

        $saved = New-Object System.Collections.ArrayList

        $batchSize = 50

        for ($i = 0; $i -lt $shareItems.Count; $i += $batchSize) {

            $end = [Math]::Min($i + $batchSize - 1, $shareItems.Count - 1)

            $slice = @($shareItems[$i..$end])

            Write-Info ('转存 ' + $slice.Count + ' 个文件 ...')

            $tops = @(Save-ShareBatch -PwdId $pwdId -Stoken $stoken -Items $slice)

            if ($tops.Count -eq $slice.Count) {

                for ($k = 0; $k -lt $slice.Count; $k++) {

                    [void]$saved.Add([pscustomobject]@{ Fid = [string]$tops[$k]; Name = $slice[$k].Name; Rel = $slice[$k].Rel; Size = $slice[$k].Size })

                }

            } else {

                Write-Warn2 ('顶层 fid 数 ' + $tops.Count + ' 与请求数 ' + $slice.Count + ' 不一致，改用网盘实际条目匹配')

                $drive = @(Get-DriveFiles -PdirFid '0' -NoRecurse:$true)

                $byName = @{}

                foreach ($d in $drive) { $byName[$d.Name] = $d }

                foreach ($s in $slice) {

                    if ($byName.ContainsKey($s.Name)) {

                        [void]$saved.Add([pscustomobject]@{ Fid = $byName[$s.Name].Fid; Name = $s.Name; Rel = $s.Rel; Size = $s.Size })

                    }

                }

            }

        }

        foreach ($s in $saved) { [void]$items.Add($s) }

    }

    else {

        Write-Info ('遍历自己网盘 pdir_fid=' + $PdirFid)

        $mine = @(Get-DriveFiles -PdirFid $PdirFid -NoRecurse:$Flat)

        foreach ($m in $mine) { [void]$items.Add($m) }

        if ($ListOnly) {

            foreach ($m in $items) { Write-Host ('    {0,10}  {1}' -f (Format-Size $m.Size), $m.Rel) }

            Write-Ok ('合计 ' + $items.Count + ' 个文件')

            return

        }

    }

    # ---------- 2. 去重 + 限额

    $seen = @{}

    $final = New-Object System.Collections.ArrayList

    foreach ($it in $items) {

        if (-not $it.Fid) { continue }

        if ($seen.ContainsKey($it.Fid)) { continue }

        $seen[$it.Fid] = 1

        [void]$final.Add($it)

    }

    if ($MaxFiles -gt 0 -and $final.Count -gt $MaxFiles) {

        $final = New-Object System.Collections.ArrayList (, @($final | Select-Object -First $MaxFiles))

    }

    $totalBytes = 0.0

    foreach ($f in $final) { $totalBytes += [double]$f.Size }

    Write-Ok ('待下载: ' + $final.Count + ' 个文件 / ' + (Format-Size $totalBytes))

    if ($final.Count -eq 0) { throw '没有可下载的文件' }

    # ---------- 3. 取直链

    $fidList = @($final | ForEach-Object { $_.Fid })

    $linkRes = Get-DirectLinks -Fids $fidList

    $linkMap = $linkRes.Links

    Write-Ok ('直链 ' + $linkMap.Count + ' / ' + $fidList.Count)

    if ($linkRes.Failed.Count -gt 0) {

        Write-Warn2 ('有 ' + $linkRes.Failed.Count + ' 个文件取不到直链，将跳过它们、继续下其余文件：')

        foreach ($fk in $linkRes.Failed.Keys) {

            $hit = $final | Where-Object { $_.Fid -eq $fk } | Select-Object -First 1

            $label = if ($hit) { $hit.Rel } else { $fk }

            $why = [string]$linkRes.Failed[$fk]

            if ($why -match 'size limit') { $why = '单文件超过账号的下载大小限制' }

            Write-Warn2 ('   ' + $label + '  ->  ' + $why)

        }

    }

    # ---------- 4. 生成清单

    $manifest = Join-Path $script:RunDir 'aria2.txt'

    $plan = New-Object System.Collections.ArrayList

    $links = New-Object System.Collections.ArrayList

    $usedName = @{}

    $idx = 0

    foreach ($it in $final) {

        if (-not $linkMap.ContainsKey($it.Fid)) { continue }

        $d = $linkMap[$it.Fid]

        $rel = Resolve-RelPath $it.Rel

        if ([string]::IsNullOrWhiteSpace($rel)) { $rel = Get-SafeName $it.Name }

        $leaf = [IO.Path]::GetFileName($rel)

        $dirPart = [IO.Path]::GetDirectoryName($rel)

        if ($usedName.ContainsKey($rel)) {

            $usedName[$rel]++

            $b = [IO.Path]::GetFileNameWithoutExtension($leaf)

            $x = [IO.Path]::GetExtension($leaf)

            $leaf = "$b`_$($usedName[$rel])$x"

            $rel = if ($dirPart) { Join-Path $dirPart $leaf } else { $leaf }

        } else { $usedName[$rel] = 1 }

        $idx++

        # 临时名一律 ASCII 且扁平落盘到 .dl_tmp：aria2 对中文/长路径不稳，且本机 aria2

        # 只能写脚本所在盘，所以先落本地，下载完再由 PowerShell 搬到 OutDir。

        $tmpLeaf = ('p{0:d4}' -f $idx) + [IO.Path]::GetExtension($rel)

        [void]$plan.Add([pscustomobject]@{

            Url      = [string]$d.download_url

            TmpName  = $tmpLeaf

            FinalRel = $rel

            Size     = [double]$it.Size

        })

        Add-Content -LiteralPath $manifest -Value ([string]$d.download_url) -Encoding ASCII

        Add-Content -LiteralPath $manifest -Value ('  out=' + $tmpLeaf) -Encoding ASCII

        [void]$links.Add(([string]$d.download_url + "`t" + $rel))

    }

    $linksFile = Join-Path $script:OutDir 'links.txt'

    $links | Set-Content -LiteralPath $linksFile -Encoding UTF8

    Write-Ok ('直链清单: ' + $linksFile)

    if ($LinkOnly) { Write-Info '仅取链模式，结束'; return }

    if ($plan.Count -eq 0) { throw '没有任何可用直链' }

    # ---------- 5. 下载（先落本地 .dl_tmp）

    $script:DlDir = Resolve-DownloadDir

    $aria = Resolve-Aria2

    if ($UseCurl -or -not $aria) {

        # 纯 curl 逐个下载：有些机器上 aria2c 会去下 manifest 里没有的任务并卡死，

        # 用 -UseCurl 可以完全绕开它。速度实测 2-3 MB/s（单连接）。

        if (-not $aria -and -not $UseCurl) { Write-Warn2 '未找到 aria2c，退回 curl 下载' }

        else { Write-Info 'curl 模式（-UseCurl）' }

        $curlExe = Get-CurlExe

        $ci = 0

        foreach ($p in $plan) {

            $ci++

            $dest = Join-Path $script:DlDir $p.TmpName

            if ((Test-Path -LiteralPath $dest) -and (Get-Item -LiteralPath $dest).Length -gt 0) {

                Write-Info ('  [' + $ci + '/' + $plan.Count + '] 已存在，跳过 ' + $p.FinalRel)

                continue

            }

            Write-Info ('  [' + $ci + '/' + $plan.Count + '] ' + $p.FinalRel)

            $expect = [double]$p.Size

            for ($try = 1; $try -le 50; $try++) {

                # 断点续传：断了重跑只补缺的部分。参数用数组避免续行符被空行截断
                $curlArgs = @(
                    '--location',
                    '--continue-at=-',
                    '--retry', '3', '--retry-delay', '2',
                    '--progress-bar',
                    '--user-agent', $script:UA,
                    '--header', 'Referer: https://pan.quark.cn/',
                    '--header', ('Cookie: ' + $script:Cookie),
                    '--output', $dest,
                    $p.Url
                )
                & $curlExe @curlArgs

                $rc = $LASTEXITCODE

                $len = if (Test-Path -LiteralPath $dest) { (Get-Item -LiteralPath $dest).Length } else { 0 }

                if ($rc -eq 0 -and ($expect -le 0 -or [Math]::Abs($len - $expect) -lt 1024)) { break }

                if ($expect -gt 0 -and $len -ge $expect) { break }

                if ($try -lt 50) {

                    Write-Warn2 ('    中断（curl=' + $rc + '，已下 ' + (Format-Size $len) + ' / ' + (Format-Size $expect) + '），5 秒后续传')

                    Start-Sleep -Seconds 5

                }

            }

        }

    }

    elseif ($aria) {

        Write-Info ('aria2c  (x' + $Threads + ' s' + $Threads + ' k' + $ChunkSizeMB + 'M j' + $Jobs + ') -> ' + $script:DlDir)

        $aconf = Join-Path $script:Root 'aria2.conf'

        $aargs = @(

            '-c',

            ("-x$Threads"), ("-s$Threads"), ("-k" + [Math]::Max(1, $ChunkSizeMB) + "M"),

            ("-j$Jobs"),

            '--disable-ipv6=true',

            '--file-allocation=none',

            '--auto-file-renaming=false',

            '--allow-overwrite=true',

            '--max-tries=5',

            '--retry-wait=3',

            '--connect-timeout=20',

            '--timeout=60',

            '--summary-interval=5',

            '--console-log-level=warn',

            '--download-result=default',

            ('--user-agent=' + $script:UA),

            '--header=Referer: https://pan.quark.cn/',

            ('--header=Cookie: ' + $script:Cookie),

            ('--dir=' + $script:DlDir),

            ('--input-file=' + $manifest)

        )

        if (Test-Path -LiteralPath $aconf) { $aargs = @(('--conf-path=' + $aconf)) + $aargs }

        & $aria @aargs

        Write-Info ('aria2c exit=' + $LASTEXITCODE)

    }

    else {

        Write-Warn2 '未找到 aria2c，使用内置分段下载器'

        foreach ($p in $plan) {

            $dest = Join-Path $script:DlDir $p.TmpName

            [void](Invoke-RangeDownload -Url $p.Url -Dest $dest -Parts ([Math]::Max(4, [Math]::Min($Threads, 16))))

        }

    }

    # ---------- 6. 搬到 OutDir + 报告

    $rows = New-Object System.Collections.ArrayList

    foreach ($p in $plan) {

        $tmp = Join-Path $script:DlDir $p.TmpName

        $dst = Join-Path $script:OutDir $p.FinalRel

        $dstDir = Split-Path -Parent $dst

        if ($dstDir) { New-Item -ItemType Directory -Force -Path $dstDir | Out-Null }

        $state = 'missing'

        if ((Test-Path -LiteralPath $tmp) -and ((Get-Item -LiteralPath $tmp).Length -gt 0)) {

            if (Test-Path -LiteralPath $dst) { Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue }

            try { Move-Item -LiteralPath $tmp -Destination $dst -Force -ErrorAction Stop; $state = 'ok' }

            catch {

                # 跨盘 Move 偶尔被占用，退回复制

                try { [IO.File]::Copy($tmp, $dst, $true); Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue; $state = 'ok' }

                catch { $state = 'move-failed' }

            }

        }

        elseif (Test-Path -LiteralPath $dst) { $state = 'ok' }

        $sz = 0.0

        if (Test-Path -LiteralPath $dst) { $sz = (Get-Item -LiteralPath $dst).Length }

        if ($state -eq 'ok' -and $p.Size -gt 0 -and [Math]::Abs($sz - $p.Size) -gt 1024) { $state = 'size-mismatch' }

        [void]$rows.Add([pscustomobject]@{ file = $p.FinalRel; bytes = $sz; expect = $p.Size; state = $state })

    }

    $report = Join-Path $script:OutDir 'report.json'

    $rows | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $report -Encoding UTF8

    $okCount = @($rows | Where-Object { $_.state -eq 'ok' }).Count

    Write-Host ''

    Write-Ok ('完成 ' + $okCount + ' / ' + $rows.Count + '   报告: ' + $report)

    foreach ($r in $rows) { Write-Host ('    {0,-14} {1,10}  {2}' -f $r.state, (Format-Size ([double]$r.bytes)), $r.file) }

    if ($okCount -lt $rows.Count) { $exitCode = 2 }

    Write-Info ('提示：分享文件已被转存到你网盘根目录，占 ' + (Format-Size $totalBytes) + '；不需要就手动删掉，或下次跑前清理。')

}

catch {

    Write-Err2 $_.Exception.Message

    if ($KeepTemp -and $_.ScriptStackTrace) { Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray }

    $exitCode = 1

}

finally {

    Stop-CdpSession

    if (-not $KeepTemp -and (Test-Path -LiteralPath $script:RunDir)) {

        Remove-Item -LiteralPath $script:RunDir -Recurse -Force -ErrorAction SilentlyContinue

    }

}

exit $exitCode

