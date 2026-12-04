# quark-dl · 夸克网盘分享直链下载器

[![Release](https://img.shields.io/github/v/release/wzlxcmt/quark-dl?label=release&color=2ea44f)](https://github.com/wzlxcmt/quark-dl/releases/latest)
[![Download](https://img.shields.io/badge/%E4%B8%8B%E8%BD%BD%E6%9C%80%E6%96%B0%E7%89%88-2ea44f?logo=github&logoColor=white)](https://github.com/wzlxcmt/quark-dl/releases/latest)
[![Platform](https://img.shields.io/badge/%E5%B9%B3%E5%8F%B0-Windows%2010%2F11%20x64-0078D6?logo=windows&logoColor=white)](https://github.com/wzlxcmt/quark-dl/releases/latest)

**[⬇️ 下载最新版](https://github.com/wzlxcmt/quark-dl/releases/latest)**（约 2.4 MB）· 解压后双击 `开始下载.cmd`

把一个夸克分享链接变成 **CDN 直链**，再用 aria2 多线程拉下来。全程在本机跑，不经过任何第三方服务器。

面向 Windows 双击党：解压 → 双击 `开始下载.cmd` → 扫码登录一次 → 粘贴链接 → 下完自动打开目录。

```
┌────────────────┐   ┌──────────────┐   ┌──────────────┐   ┌────────────┐
│ 分享链接        │ → │ 浏览器内取链  │ → │ 转存 + 直链   │ → │ aria2 多线程 │
│ pan.quark.cn/s │   │ (DevTools)   │   │ (drive-h)    │   │ x16 -j3    │
└────────────────┘   └──────────────┘   └──────────────┘   └────────────┘
```

## 特性

- **双击即用**：首次运行自动弹浏览器让你扫码登录，抓到的登录态写进 `cookie.txt`，之后失效时自动重新弹窗
- **多线程**：aria2 `-x16 -s16 -j3`，本机实测单文件 10 MiB/s（单连接约 3 MiB/s）
- **保留目录结构**：按分享里的相对路径落盘，不会把 60 集电视局拍平成 60 个文件
- **自带 aria2**：`tools/aria2c.exe`，不用另装
- **踩过的坑都填了**：中文/空格/括号路径、只读目录、系统代理、8.3 短路径、MOTW、PowerShell 受限模式（见[已知限制](#已知限制)）

## 环境要求

| 项 | 要求 |
|---|---|
| 系统 | Windows 10 / 11，64 位 |
| PowerShell | 5.1+（系统自带） |
| 浏览器 | Edge 或 Chrome（接口只认浏览器上下文，必需） |
| 权限 | 普通用户，不需要管理员 |

## 快速开始

1. 下载本仓库（`Code → Download ZIP`），解压到一个**可写**目录（桌面 / 文档 / D 盘都行）
2. 双击 `开始下载.cmd`
3. 第一次会让你登录，扫码即可；然后粘贴分享链接、提取码、保存目录

### 命令行

```powershell
# 交互式（和双击一样）
powershell -ExecutionPolicy Bypass -File .\quark-one.ps1

# 直接给参数
powershell -ExecutionPolicy Bypass -File .\quark-one.ps1 `
  -ShareUrl "https://pan.quark.cn/s/abc123def" -Passcode "x7k2" -OutDir "D:\下载"

# 强制重新登录
powershell -ExecutionPolicy Bypass -File .\quark-one.ps1 -ForceLogin

# 环境体检 / 只验证登录态
powershell -ExecutionPolicy Bypass -File .\quark-dl.ps1 -SelfCheck
powershell -ExecutionPolicy Bypass -File .\quark-dl.ps1 -Check      # 输出 COOKIE_OK
```

## 参数

`quark-one.ps1`（一键入口）

| 参数 | 默认 | 说明 |
|---|---|---|
| `-ShareUrl` | 交互输入 | 分享链接 |
| `-Passcode` | 交互输入 | 提取码，也可以写在链接的 `?pwd=` 里 |
| `-OutDir` | `文档\夸克下载` | 保存目录 |
| `-Threads` | 16 | 单文件并发连接数 |
| `-Jobs` | 3 | 同时下载几个文件 |
| `-MaxFiles` | 0 | 只下前 N 个（在转存**之前**裁剪，不会白占网盘） |<br>| `-MaxFileSizeMB` | 0 | 超过这个大小的文件直接跳过（在转存**之前**过滤，避免转存了却取不到直链，白占网盘） |
| `-ForceLogin` | 关 | 强制重新登录 |

`quark-dl.ps1`（核心，另有 `-ListOnly` / `-LinkOnly` / `-PdirFid` / `-KeepTemp`）

## 工作原理

夸克没有"免转存下载"通道，所以流程是：

1. `POST /share/sharepage/token` → 拿 `stoken`
2. `GET /share/sharepage/detail` 递归遍历 → 文件清单
3. `POST /share/sharepage/save` + `GET /task` 轮询 → 转存到自己网盘
4. `POST /file/download` → 每文件的 CDN 直链（带签名，30–120 分钟过期）
5. aria2 下载直链 → 落本地临时目录
6. PowerShell 搬到 `-OutDir`，校验字节数，写 `report.json`

### 三个必须知道的实现细节

**1. API 跑在浏览器里，不是 curl**

`drive-h.quark.cn` 的 `sharepage/token` 只认浏览器上下文。同一个请求用 curl / `Invoke-WebRequest` 直连，无论怎么补 `Referer`、`Origin`、`X-Requested-With`、时间戳，一律返回 `code=15000 inner error`；在页面里 `fetch` 一次就正常。所以脚本会起一个 headless Edge/Chrome，用 DevTools 的 `Runtime.evaluate` 执行 `fetch`，整个 API 层都在这条通道上。

**2. 登录态必须注进那个浏览器会话**

只从浏览器里取 `stoken`、却用 `cookie.txt` 的老 cookie 发请求，`save` 会返回 `401 / 31001 require login [guest]` —— stoken 是和会话绑定的。脚本启动浏览器后先用 `Network.setCookies` 把 `__pus` / `__puus` 注入 `.quark.cn`，再取 token，保证两者同源。

**3. 直链要带 Cookie，且要关 IPv6**

CDN 不带 cookie 下载会返回 `412 Precondition Failed`；本机到阿里 CDN 的 IPv6 不通，aria2 会报 `unreachable network`。所以 aria2 参数里固定 `--header=Cookie: ...` 和 `--disable-ipv6=true`。

另外 aria2 在某些环境下写不了脚本所在盘，所以固定"先下到 `.dl_tmp`，再由 PowerShell 搬走"。

## 下载器选择：aria2 还是 curl

默认用 aria2 多线程。但在部分机器上 aria2 会加载 manifest 里根本没有的任务并卡死（实测独立目录、只有 6 个小文件、带完整 cookie 也能复现）。遇到这种情况加 `-UseCurl`：

```bat
quark-dl.cmd -ShareUrl "https://pan.quark.cn/s/xxx" -UseCurl
```

纯 curl 单连接实测 40 KB/s ～ 2.8 MB/s（随 CDN 限速波动），进度条实时显示，**断线会 `-C -` 续传并自动重连**，已下完的文件自动跳过，适合挂机下大文件。aria2 正常时不加这个参数就行。

## 大文件（超过 1 GB）

夸克对**网页端**有单文件 1 GB 的下载限额，超了 `/file/download` 会返回 `code=23018 download file size limit`。
脚本遇到这个错误会自动换用**夸克客户端 UA** 重新取一次直链（实测 1.82 GB 的文件能正常拿到，`206` + `Content-Range` 校验通过），下载阶段仍用原来的 UA。

如果哪天这招失效（服务端改了校验），那就是资源层面的硬限制，只能开会员或用官方客户端。

也可以主动跳过：`-MaxFileSizeMB 1000` 会让脚本在**转存之前**就排除超限文件，不白占网盘。

## 已知限制

| 场景 | 表现 | 处理 |
|---|---|---|
| 放在 Program Files / 只读共享 / zip 内直接双击 | 提示"文件夹不可写" | 复制到桌面或文档再跑；临时目录会自动退到用户目录 |
| 32 位 Windows | 自带 aria2c 是 64 位 | 启动时直接提示 |
| PowerShell 被组策略锁成 `ConstrainedLanguage` | 无法构造 WebSocket | 启动时直接提示 |
| 开着 Clash / v2ray 等代理 | 正常（走浏览器通道）；若规则把夸克域名代理到不通的节点会取链失败 | 检查代理分流规则 |
| 单 IP 限流 | 速度骤降到几百 KB/s | `-Threads 8 -Jobs 2` 反而更快 |
| 分享文件很多 | 转存会占用自己网盘空间 | 下完自己清理；`-MaxFiles` 可先试水 |

## 常见问题

**Q：为什么我的网盘根目录多了一堆文件？**
夸克没有免转存通道，脚本必须先把文件转存到你自己的网盘才能取直链。下载完成后可以手动删除。

**Q：`cookie.txt` 能分享给别人吗？**
不能，它等同于你的账号凭证。仓库的 `.gitignore` 已经把它排除在外。

**Q：提示 `code=31001`？**
登录态过期。重跑一次，脚本会自动重新弹窗登录。

**Q：下载 0 字节 / 403？**
直链过期（30–120 分钟）。重跑，会重新取链。

**Q：中文文件名乱码？**
控制台代码页问题，`chcp 65001` 后再跑；批处理已设置 `chcp 936`。

## 目录结构

```
quark-dl/
├─ 开始下载.cmd      双击入口（内部走 PowerShell Bypass，并解除 MOTW）
├─ quark-one.ps1     环境检查 / 登录态检查 / 自动登录 / 调度
├─ quark-dl.ps1      下载核心
├─ aria2.conf        aria2 参数
├─ 使用说明.txt       给最终用户的中文说明
└─ tools/
   ├─ aria2c.exe     aria2 1.37.0（便携，免安装）
   └─ COPYING        aria2 的 GPLv2 许可文本
```

运行时会在同目录生成 `cookie.txt`、`.login-profile/`、`.cdp-profile/`、`.dl_tmp/`，都已在 `.gitignore` 里。

## 卸载

删掉整个文件夹即可，不写注册表、不装服务、不留后台进程。

## 免责声明

仅供个人学习、以及备份你自己有权访问的文件。请遵守所使用服务的使用条款和版权规定，不要用它分发你无权传播的内容。

## 许可

本仓库脚本为 MIT。`tools/aria2c.exe` 是 [aria2](https://github.com/aria2/aria2) 1.37.0 的官方 Windows 构建，遵循 GPLv2，许可全文见 `tools/COPYING`。
