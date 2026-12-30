# 校园网保活装置 NetKeepAlive —— 运行与部署文档（交接版）

| 项目 | 内容 |
|---|---|
| 名词 | **保活装置** = NetKeepAlive（独立网络保活脚本）。语音转写里的"饱和装置"按上下文即指此物。 |
| 文档日期 | 2026-12-30 |
| 来源 | 浮生本机 `%LOCALAPPDATA%\NetKeepAlive\NetKeepAlive.ps1`（85 行，3038 字节） |
| 适用 | Windows 10/11 + Windows PowerShell 5.1；电脑已能正常登录校园网 |
| 本包内容 | `README.md`（本文档）、`NetKeepAlive.ps1`（脚本本体）、`NetKeepAlive.vbs`（无窗口启动器） |
| 原脚本 SHA-256（无 BOM） | `5E9C28A6616FC98130AB40693E3917944700F7B3769DFE953CC071B801C06D51` |
| 包内脚本 SHA-256（UTF-8 带 BOM，内容不变） | `2304BB35C482BF9CC300076F70845432DB24C3335EC80AA52DF977270902785D` |

> 一句话：**每 3~7 分钟随机向 3 个公共连通性地址中的一个发一次 HTTP 请求，让校园网认证会话不因"长时间无网络交互"被网关踢下线；登录 Windows 时由启动文件夹里的一个 vbs 静默拉起，不需要管理员，不依赖 QQ 机器人。**
>
> 注意区分：保活是**预防**（别被闲置踢线）；"断线后自动点客户端上的『连接』"是另一套东西（RuijieAutoConnect，断线自救），见第 8 节。

---

## 1. 它解决什么问题、不解决什么

**解决**：认证成功之后，长时间没有网络交互被认证网关踢下线。脚本注释里写的触发条件是"设备 10~20 分钟无网络交互"，所以默认每 3~7 分钟出一次网，把会话养着。

**不解决**：

- 认证本身过期/失效、被管理员踢下线、超过终端数量上限 → 这类要重新登录（手动点客户端"连接"，或另配断线自救）。
- 电脑睡眠 / 关机 / 还没登录 Windows 时，它不跑。
- 它**不是登录器**，不会替你输入账号密码，也不会去点任何按钮。

---

## 2. 文件与位置（Windows）

| 项目 | 位置 |
|---|---|
| 守护脚本 | `%LOCALAPPDATA%\NetKeepAlive\NetKeepAlive.ps1` |
| 日志 | `%LOCALAPPDATA%\NetKeepAlive\keepalive.log` |
| 登录时启动器 | `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\NetKeepAlive.vbs` |

运行时不需要读别的文件，没有配置文件——所有可调项都在脚本 `param()` 里（第 7 节）。

**提取时（2026-12-30）浮生本机的实际状态**（供核对，同学机器按第 6 节从零装）：

- 脚本还在 `%LOCALAPPDATA%\NetKeepAlive\`，`live-interpreter\tools\NetKeepAlive.ps1` 里有一份同哈希副本。
- **启动文件夹里没有 NetKeepAlive.vbs**——它在 2026-12-08 清理启动项时被挪到了 `cleanup-backup\NetKeepAlive.vbs`，所以本机此刻没有常驻保活在跑。
- `keepalive.log` 里最后一条记录停在 2026-12-09 16:19:47（之后没有新记录，说明它确实没在跑）。
- 提取时用 `-Once` 做过自测：exit code 0，日志新增了 `保活成功` 记录（一次性测试，不是常驻）。
- 同机另一套 `RuijieAutoConnect` 计划任务仍在运行（属断线自救，不属本文档）。

---

## 3. 它是怎么"运行"起来的（启动链）

```
用户登录 Windows
   └─ %APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\NetKeepAlive.vbs
         └─ wscript 静默运行 WScript.Shell.Run（窗口状态 0，无窗口、不阻塞）
              └─ powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File
                     "%LOCALAPPDATA%\NetKeepAlive\NetKeepAlive.ps1"
                   └─ 常驻 while 循环（单实例互斥）
```

要点：

- 触发点是**当前用户的登录启动文件夹**，不是系统服务：登录 Windows 才起；不需要管理员权限。
- 无控制台窗口：vbs 用 `Run ..., 0, False`，命令行还有 `-WindowStyle Hidden`。
- 早期版本是 AstrBot 插件的 `net_keepalive`（机器人关了就不跑）；现在这个脚本是它的**独立替代**，不依赖 QQ 机器人/AstrBot。
- 不用管理员，也不改网卡、不模拟键鼠、不碰客户端界面。纯后台 HTTP。
- 关机/重启后靠启动文件夹自动再起；睡眠期间不跑，醒来循环继续。

---

## 4. 运行逻辑（读脚本可得）

### 4.1 主循环

```
启动
 ├─ 建/取互斥体  Local\NetKeepAlive_<当前用户名>
 │     └─ 已被占用 → 写「已有保活实例在跑，本次退出」→ exit 0（不留第二个进程）
 ├─ 写日志「保活常驻启动（间隔 180~420 秒，失败 60 秒后重试）」
 └─ while (true)
       一次保活成功 → 随机睡 MinSec~MaxSec 秒（默认 180~420 秒）
       一次保活失败 → 睡 RetrySec 秒（默认 60 秒）后重试
```

### 4.2 "一次保活"具体做什么

端点（每轮随机排序，逐个试，任一成功即止）：

| URL | 期望 |
|---|---|
| `http://connect.rom.miui.com/generate_204` | 204 |
| `https://www.baidu.com/favicon.ico` | 200 |
| `https://connectivitycheck.gstatic.com/generate_204` | 204 |

- 用 `System.Net.HttpWebRequest` 发 GET，接受任意 `200~399` 状态码。
- 超时：连接 15 秒、读写 15 秒（`-TimeoutMs 15000`）。
- **直连**：`Proxy = $null`，不走系统代理（开着 Clash 之类也不影响；也不会把请求经代理带走）。
- UA：`Mozilla/5.0 (Windows NT 10.0; Win64; x64) NetKeepAlive/1.1`。
- 成功写一行：`保活成功 HTTP <状态码> <URL>`；全部失败写一行：`保活失败：所有端点都不通（网络可能已掉线，等 RuijieAutoConnect 接回）`。
- 一轮只发一个请求就够（成功即止），流量极小。

### 4.3 单实例

互斥体名 `Local\NetKeepAlive_<用户名>`。你手动再起第二份，或重复触发，第二个进程会写「已有保活实例在跑，本次退出」然后退出（exit 0），不会双份心跳。

### 4.4 日志

- 路径：`%LOCALAPPDATA%\NetKeepAlive\keepalive.log`
- 格式：`[yyyy-MM-dd HH:mm:ss] 消息`
- 每条写入之前检查：文件超过 1 MB 就裁成最近 500 行再写（不会无限涨）。
- 断网时每 60 秒一条「保活失败」，属预期；一直失败说明网络真的不通，先把网络接回来。
- 脚本里 `$ErrorActionPreference = 'SilentlyContinue'`，不会弹错误框。

---

## 5. 可调参数（脚本 `param()`）

| 参数 | 默认 | 含义 |
|---|---|---|
| `-Once` | 无 | 只做一次保活请求就退出：成功 exit 0，失败 exit 1。用于自测，**别放进启动项**。 |
| `-MinSec` | 180 | 成功后的最小间隔（秒） |
| `-MaxSec` | 420 | 成功后的最大间隔（秒），每轮在 Min~Max 之间取随机秒数 |
| `-RetrySec` | 60 | 失败后多少秒重试 |
| `-TimeoutMs` | 15000 | 单次请求连接/读写超时（毫秒） |

要改默认值：直接改脚本 `param()` 里的默认数字（或让启动器在命令行追加参数），然后重启那个 powershell 进程。如果发现校园网踢得更快，把 `MaxSec` 调到比踢线阈值小（例如 240），但别低于 60 秒。

---

## 6. 部署（照做即可，不需要管理员）

### 6.1 前置检查

```powershell
# Windows PowerShell 5.1 可用
powershell.exe -NoProfile -Command '$PSVersionTable.PSVersion.ToString()'
# 先手动把校园网认证好，确认当前能上网；然后 cd 到本包目录（三个文件都在这里）
Get-ChildItem
```

### 6.2 四步命令（普通权限的 PowerShell 窗口）

```powershell
# 1) 复制脚本本体
$dst = Join-Path $env:LOCALAPPDATA 'NetKeepAlive'
New-Item -ItemType Directory -Force -Path $dst | Out-Null
Copy-Item .\NetKeepAlive.ps1 -Destination $dst -Force
Test-Path (Join-Path $dst 'NetKeepAlive.ps1')          # 应为 True

# 2) 单次自测：应输出 exit=0，并在日志末尾看到一条新的「保活成功 HTTP ...」
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$dst\NetKeepAlive.ps1" -Once
"exit=$LASTEXITCODE"
Get-Content "$dst\keepalive.log" -Tail 3

# 3) 把无窗口启动器放进当前用户的「启动」文件夹
$startup = [Environment]::GetFolderPath('Startup')       # 即 %APPDATA%\...\Startup
Copy-Item .\NetKeepAlive.vbs -Destination $startup -Force
Test-Path (Join-Path $startup 'NetKeepAlive.vbs')       # 应为 True

# 4) 现在就起来（不用等下次登录）
Start-Process wscript.exe -ArgumentList ('"' + (Join-Path $startup 'NetKeepAlive.vbs') + '"')
```

备用（不用 vbs，直接在隐藏窗口起进程）：

```powershell
Start-Process powershell.exe -WindowStyle Hidden -ArgumentList `
  '-NoProfile','-ExecutionPolicy','Bypass','-File',"$dst\NetKeepAlive.ps1"
```

### 6.3 判断"装好了"的四条

```powershell
# ① 启动项在
Test-Path (Join-Path ([Environment]::GetFolderPath('Startup')) 'NetKeepAlive.vbs')   # True
# ② 脚本在
Test-Path "$env:LOCALAPPDATA\NetKeepAlive\NetKeepAlive.ps1"                           # True
# ③ 常驻进程在（等 2 秒再查；应有一行，CommandLine 含 NetKeepAlive.ps1）
Start-Sleep 2
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
  Where-Object { $_.CommandLine -like '*NetKeepAlive.ps1*' } |
  Select-Object ProcessId, CommandLine
# ④ 日志里先有「保活常驻启动（间隔 180~420 秒，失败 60 秒后重试）」，
#    之后 3~7 分钟内出现新的「保活成功 HTTP ...」
Get-Content "$env:LOCALAPPDATA\NetKeepAlive\keepalive.log" -Tail 5
```

第 ④ 条需要等几分钟：刚启动时只有「保活常驻启动」和启动瞬间那一次保活成功，下一轮要 3~7 分钟后才出现。

### 6.4 暂停 / 取消 / 彻底卸载（都不需要管理员）

```powershell
# 临时停：找到那个含 NetKeepAlive.ps1 的 powershell 进程并结束
$p = Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
     Where-Object { $_.CommandLine -like '*NetKeepAlive.ps1*' }
$p | ForEach-Object { Stop-Process -Id $_.ProcessId }
# 永久停：删掉启动文件夹里的 vbs（下次登录不再起）
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup')) 'NetKeepAlive.vbs')
# 彻底删：再删目录（脚本 + 日志）
Remove-Item "$env:LOCALAPPDATA\NetKeepAlive" -Recurse -Force
```

停止后想再开：按 6.2 的第 4 步起进程即可。

---

## 7. 验证与排查

| 现象 | 判断 |
|---|---|
| 日志里反复「保活失败：所有端点都不通」 | 网络本身已断（认证掉了/网卡断了）。保活不是登录器：先手动点客户端「连接」，把网接回来，日志自然恢复「保活成功」。 |
| 日志里出现「已有保活实例在跑，本次退出」 | 正常，说明已有一个在跑（单实例互斥）。 |
| 日志没有新增、查不到含 NetKeepAlive 的 powershell 进程 | 进程没起：检查 6.2 第 1、3、4 步；或看启动器的路径是不是 `%LOCALAPPDATA%\NetKeepAlive\NetKeepAlive.ps1`。 |
| 启动器好像没生效 | 手动 `Start-Process powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\NetKeepAlive\NetKeepAlive.ps1"` 直接起（会开窗口、能看到报错）；确认没有被组策略锁执行策略。 |
| 日志中文乱码 | Windows PowerShell 5.1 读**无 BOM 的 UTF-8** 脚本时按系统 ANSI 代码页解。本包里的 `NetKeepAlive.ps1` 已存成 **UTF-8 带 BOM**，请直接用包里的这份，不要自己手抄另存。 |
| 会不会影响鼠标/焦点 | 不会。没有任何 UI 操作、没有窗口、不模拟键鼠。 |
| 占资源 | 每 3~7 分钟一个 HTTP 请求；一个隐藏的 powershell 进程常驻（几十 MB 内存量级）。 |
| 系统睡眠时 | 不跑；醒来后循环继续。需要不睡就把电源设置的睡眠关掉（这是另一件事）。 |
| 杀毒/安全软件提示 | 只是 powershell 发 3 个常见连通性地址的 GET + 启动文件夹里的 vbs；被拦就把这两个文件加信任。 |
| 装了代理软件 | 不影响：脚本 `Proxy=$null` 直连。 |

---

## 8. 和「断线自救」（RuijieAutoConnect）的关系（选读）

- **保活（本文档）** = 预防：别让网关因为"闲置"把你踢下线。
- **断线自救（RuijieAutoConnect）** = 善后：已经被踢/掉线了，自动识别并点击锐捷客户端上的「连接」按钮把网接回来。原机上它每 30 秒探测外网、连续 3 次失败才判定掉线（约 90 秒）、**人空闲 ≥120 秒才动手**（不抢鼠标）、失败冷却 3 分钟；还带夜间（周日~周四 00:50–06:00）自动换手机热点的逻辑；通过管理员计划任务 `RuijieAutoConnect` 以最高权限运行（客户端 `8021x.exe` 是高完整性进程，普通权限的鼠标注入会被 UIPI 丢弃）。
- 它是**广外锐捷客户端 V4.96 专用**、靠客户端按钮的像素模板（`tpl\connect.png` / `disconnect.png`）匹配点击，换学校/换客户端版本就不一定能用。它的文档在原机 workspace 的 `ruijie-autoconnect\README.md`（不在本包）。
- 对同学的建议：**先只装保活**。装完还"老是断联"，说明问题不在"闲置踢线"，再判断是认证失效还是客户端掉线，然后把客户端版本、掉线时刻和日志发回来；别直接照搬断线自救的模板和计划任务。

---

## 9. 安全边界（脚本干了什么、没干什么）

- 只对上面 3 个公共地址发 GET，不下载文件、不上传数据、不连任何自建服务器。
- 不读账号密码、不碰注册表/服务/计划任务、不模拟键鼠、不改网络配置。
- 只有脚本 + 无窗口启动器 + 一个本地日志文件；全文见附录，共 85 行，可逐行核对。

---

## 10. 给同学 AI 的一段话（直接粘贴给它的 AI）

```
这是一台 Windows 上的校园网断线处理包，请按以下步骤部署「网络保活装置 NetKeepAlive」，不要动其他启动项，不需要管理员权限：

1. 读本目录 README.md 第 6 节「部署」，确认同目录有 NetKeepAlive.ps1 和 NetKeepAlive.vbs。
2. 把 NetKeepAlive.ps1 复制到 %LOCALAPPDATA%\NetKeepAlive\。
3. 运行自测：
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\NetKeepAlive\NetKeepAlive.ps1" -Once
   确认 exit code 为 0，且 keepalive.log 末尾新出现「保活成功 HTTP」。
4. 把 NetKeepAlive.vbs 复制到当前用户的启动文件夹 [Environment]::GetFolderPath('Startup')。
5. 立即启动一次：Start-Process wscript.exe -ArgumentList ('"' + (Join-Path ([Environment]::GetFolderPath('Startup')) 'NetKeepAlive.vbs') + '"')
6. 2 秒后确认有 powershell 进程的命令行包含 NetKeepAlive.ps1。
7. 把 keepalive.log 末尾 5 行和进程 PID 报给我。
8. 如果日志全是「保活失败」，不要继续折腾脚本，先告诉我当前网络通不通（可能需要重新登录校园网）。
```

---

## 附录 A：`NetKeepAlive.ps1` 全文（85 行，与包内文件同文）

```powershell
# NetKeepAlive.ps1 —— 独立网络保活（不依赖 QQ 机器人 / AstrBot）
#
# 背景：学校认证网关常在设备"10~20 分钟无网络交互"时踢下线。
# 原来的保活是 AstrBot 插件（net_keepalive），机器人不开就不跑；这个脚本是它的独立替代。
#
# 用法：
#   常驻（默认）：powershell -NoProfile -WindowStyle Hidden -File NetKeepAlive.ps1
#                 由「启动」文件夹里的 NetKeepAlive.vbs 在登录时悄悄拉起
#   单次测试    ：powershell -NoProfile -File NetKeepAlive.ps1 -Once
#
# 行为：每轮随机 3~7 分钟发一个外网请求；失败就 60 秒后重试。日志在
#       %LOCALAPPDATA%\NetKeepAlive\keepalive.log

param(
    [switch]$Once,
    [int]$MinSec = 180,
    [int]$MaxSec = 420,
    [int]$RetrySec = 60,
    [int]$TimeoutMs = 15000
)

$ErrorActionPreference = 'SilentlyContinue'
$dir = Join-Path $env:LOCALAPPDATA 'NetKeepAlive'
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
$log = Join-Path $dir 'keepalive.log'

$Urls = @(
    'http://connect.rom.miui.com/generate_204',
    'https://www.baidu.com/favicon.ico',
    'https://connectivitycheck.gstatic.com/generate_204'
)

function Write-KLog {
    param([string]$Msg)
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    try {
        if ((Test-Path $log) -and ((Get-Item $log).Length -gt 1MB)) {
            Set-Content -Path $log -Value (Get-Content $log -Tail 500) -Encoding UTF8
        }
        Add-Content -Path $log -Value "[$ts] $Msg" -Encoding UTF8
    } catch { }
}

function Invoke-Ping {
    foreach ($u in (@($Urls) | Sort-Object { Get-Random })) {
        try {
            $req = [System.Net.HttpWebRequest]::Create($u)
            $req.Timeout = $TimeoutMs
            $req.ReadWriteTimeout = $TimeoutMs
            $req.Proxy = $null
            $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) NetKeepAlive/1.1'
            $resp = $req.GetResponse()
            $code = [int]$resp.StatusCode
            $resp.Close()
            if ($code -ge 200 -and $code -lt 400) {
                Write-KLog ("保活成功 HTTP {0} {1}" -f $code, $u)
                return $true
            }
        } catch { }
    }
    Write-KLog '保活失败：所有端点都不通（网络可能已掉线，等 RuijieAutoConnect 接回）'
    return $false
}

# ---------- 单次模式 ----------
if ($Once) {
    if (Invoke-Ping) { exit 0 } else { exit 1 }
}

# ---------- 常驻模式：只允许一个实例 ----------
$mutex = New-Object System.Threading.Mutex($false, ("Local\NetKeepAlive_" + $env:USERNAME))
if (-not $mutex.WaitOne(0)) {
    Write-KLog '已有保活实例在跑，本次退出'
    exit 0
}
Write-KLog ("保活常驻启动（间隔 {0}~{1} 秒，失败 {2} 秒后重试）" -f $MinSec, $MaxSec, $RetrySec)

while ($true) {
    $ok = Invoke-Ping
    if ($ok) {
        Start-Sleep -Seconds (Get-Random -Minimum $MinSec -Maximum ($MaxSec + 1))
    } else {
        Start-Sleep -Seconds $RetrySec
    }
}
```

## 附录 B：`NetKeepAlive.vbs`（无窗口启动器，本包版本）

```vbscript
' Silent launcher: campus network keep-alive (NetKeepAlive), no console window
' Portable version: resolves the script path from this user's LOCALAPPDATA
Set sh = CreateObject("WScript.Shell")
p = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\NetKeepAlive\NetKeepAlive.ps1"
sh.Run "powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File """ & p & """", 0, False
```

> 原机那份启动器把路径写死成了 `C:\Users\浮生\AppData\Local\NetKeepAlive\NetKeepAlive.ps1`；本包改成 `ExpandEnvironmentStrings("%LOCALAPPDATA%")` 拼路径，换用户名/换机器直接可用，行为一致（无窗口、登录时拉起）。

## 附录 C：日志样例（原机日志节选）

```
[2026-12-09 15:12:42] 保活成功 HTTP 204 http://connect.rom.miui.com/generate_204
[2026-12-09 15:17:00] 保活成功 HTTP 200 https://www.baidu.com/favicon.ico
[2026-12-09 15:23:22] 保活成功 HTTP 200 https://www.baidu.com/favicon.ico
[2026-12-30 19:48:31] 保活成功 HTTP 204 http://connect.rom.miui.com/generate_204
```

启动时的样子：

```
[... ] 保活常驻启动（间隔 180~420 秒，失败 60 秒后重试）
```

断网时的样子：

```
[... ] 保活失败：所有端点都不通（网络可能已掉线，等 RuijieAutoConnect 接回）
```
