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
