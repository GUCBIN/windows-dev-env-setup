<#
=============================================================================
 脚本名称 : setup-environment.ps1
 功    能 : Windows 开发环境部署助手（检测 + 引导安装 + 自动配置环境变量）
 目    标 : Java(JDK) / Python / C/C++(MinGW-w64) / Node.js / npm / pnpm / .NET SDK / Git
 说    明 : 幂等可重复运行；已装好的跳过；已配好的环境变量不重复添加。

 -----------------------------------------------------------------------------
 运行模式（-Mode，默认 Install）:
   Check    : 只检测，列出已装/未装 + 环境变量配置情况，不做任何改动
   Install  : 交互式（默认）。对每个未装工具弹菜单，可选：
              [1] 自动下载（可选版本） [2] 手动选择本地安装包
              [3] 手动指定已安装目录   [4] 跳过
   Auto     : 全自动。所有未装工具自动下载安装（不询问，根目录默认 C:\Environment）
   Manual   : 纯手动。不下载，只检测已装环境 + 配置环境变量
   Uninstall: 卸载（可选单个/全部），清理目录 + 环境变量 + 清单
   Download : 只下载安装包到 downloads（.NET 无离线包，会直接在线装好）
   Single   : 单工具安装（只装你选的那一个）
   Force    : 强制重装/更新（多选要重装哪些）
   PipLibs  : 一键安装 Python 常用库（内置 75 个库，按类别选/全部/轻量）
   Doctor   : 环境体检（工具、PATH、环境变量、镜像配置）
   Bundle   : 打包离线安装包（downloads + 脚本 → offline-bundle）
   Config   : 按配置文件 config.json 自动部署（工具 + 库）
 -----------------------------------------------------------------------------
 参数说明:
   -Mode            Check/Install/Auto/Manual/Uninstall/Download/Single/Force/PipLibs/Config/Doctor/Bundle
   -OnlyTools       逗号分隔: java,python,c,node,npm,pnpm,net,git
   -EnvironmentRoot 根目录（留空：Auto/Config 默认 C:\Environment，其余优先 D 盘）
   -EnvScope        Auto(系统级优先,无管理员自动降级用户级) / User / Machine
   -Proxy           代理地址（如 http://127.0.0.1:7890；留空自动读系统代理）
   -ConfigFile      配置文件路径（默认脚本目录下的 config.json）
   -LogKeepDays     日志保留天数（默认 30）
   -Force           配合 Auto/Install，强制清理重装（全部）
   -SkipEnvVar      跳过环境变量配置
 -----------------------------------------------------------------------------
 用法示例:
   powershell -STA -ExecutionPolicy Bypass -File .\setup-environment.ps1 -Mode Check
   powershell -STA -ExecutionPolicy Bypass -File .\setup-environment.ps1 -Mode Auto
   powershell -STA -ExecutionPolicy Bypass -File .\setup-environment.ps1 -OnlyTools java,python
   powershell -STA -ExecutionPolicy Bypass -File .\setup-environment.ps1 -EnvironmentRoot E:\Environment
   powershell -STA -ExecutionPolicy Bypass -File .\setup-environment.ps1 -Mode Config -ConfigFile .\config.json
 -----------------------------------------------------------------------------
#>

[CmdletBinding()]
param(
    [ValidateSet('Check', 'Install', 'Auto', 'Manual', 'Uninstall', 'Download', 'Single', 'Force', 'PipLibs', 'Config', 'Doctor', 'Bundle')]
    [string]$Mode = 'Install',

    [string[]]$OnlyTools = @(),

    [string]$EnvironmentRoot = '',

    [ValidateSet('Auto', 'User', 'Machine')]
    [string]$EnvScope = 'Auto',

    [string]$Proxy = '',

    [string]$ConfigFile = '',

    [int]$LogKeepDays = 30,

    [switch]$Force,

    [switch]$SkipEnvVar
)

# ---------------------------------------------------------------------------
# 0. 全局设置
# ---------------------------------------------------------------------------
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11
$ErrorActionPreference = 'Stop'

$script:GitHubHeaders = @{
    'User-Agent' = 'setup-environment/1.0'
    'Accept'     = 'application/vnd.github+json'
}
if ($env:GITHUB_TOKEN) {
    $script:GitHubHeaders['Authorization'] = "Bearer $env:GITHUB_TOKEN"
}

$script:EnvRoot     = ''     # 根目录，如 D:\Environment
$script:DownloadDir = ''     # 下载缓存目录
$script:LogFile     = $null
$script:Scope       = 'User' # 最终环境变量作用域(User/Machine)，初始化时解析
$script:ManualDirs  = @{}    # 手动指定的已装目录 { toolKey -> 目录 }
$script:Interactive = $true  # 是否交互式（Install 模式为真；Auto/Manual 为假，下载慢/失败时不询问而自动切镜像）
$script:ManifestFile = ''    # 安装清单文件路径（记录装了哪些工具/版本/路径）
$script:DownloadOnly = $false  # 只下载不安装（Download 模式）

# pip 国内镜像源（供 Python 装库时优先使用）
$script:PipMirrors = [ordered]@{
    '阿里云'         = 'https://mirrors.aliyun.com/pypi/simple/'
    '清华大学'       = 'https://pypi.tuna.tsinghua.edu.cn/simple/'
    '中国科学技术大学' = 'https://pypi.mirrors.ustc.edu.cn/simple/'
    '豆瓣'           = 'https://pypi.douban.com/simple/'
    '华中科技大学'   = 'https://pypi.hustunique.com/simple/'
}

# Python 默认安装的版本系列（装该系列的最新补丁版，而非最新版）
$script:PythonDefaultVersion = '3.12'

# pip 安装库默认使用的国内镜像源
$script:PipLibMirror = 'https://mirrors.aliyun.com/pypi/simple/'

# 常用库清单（按类别分组，pip 包名，去重）
$script:PipLibGroups = [ordered]@{
    '数据处理'     = @('numpy', 'pandas', 'polars', 'openpyxl', 'XlsxWriter')
    '可视化'       = @('matplotlib', 'seaborn', 'plotly', 'pyecharts')
    'Web开发'      = @('fastapi', 'uvicorn', 'flask', 'django', 'sqlalchemy', 'pydantic')
    '网络爬虫'     = @('requests', 'httpx', 'beautifulsoup4', 'lxml', 'scrapy', 'playwright', 'selenium')
    '机器学习AI'   = @('scikit-learn', 'torch', 'tensorflow', 'xgboost', 'lightgbm', 'transformers', 'langchain', 'llama-index')
    '办公自动化'   = @('python-docx', 'python-pptx', 'pdfplumber', 'pypdf', 'schedule', 'APScheduler', 'pyautogui')
    '命令行配置'   = @('click', 'typer', 'rich', 'tqdm', 'PyYAML', 'python-dotenv')
    '测试与质量'   = @('pytest', 'ruff', 'mypy', 'pre-commit')
    '环境与打包'   = @('uv', 'poetry')
    '嵌入式开发'   = @('pyserial', 'pymodbus', 'python-can', 'bleak', 'paho-mqtt', 'pyusb', 'esptool', 'pyocd', 'platformio', 'intelhex', 'pyelftools', 'mpremote', 'adafruit-ampy', 'crcmod', 'bitstring', 'protobuf', 'msgpack', 'cbor2', 'scipy', 'PySide6', 'pyqtgraph', 'pytest-embedded', 'pexpect', 'paramiko', 'pyvisa', 'jinja2')
}

# 体积较大的库（安装时提示耐心等待）
$script:PipLibBigPkgs = @('torch', 'tensorflow', 'PySide6', 'scipy', 'scikit-learn', 'matplotlib', 'platformio', 'pyocd', 'transformers', 'llama-index', 'langchain', 'django', 'playwright')

# ---------------------------------------------------------------------------
# 1. 基础辅助函数
# ---------------------------------------------------------------------------
function Write-Log {
    param([string]$Msg, [string]$Color = 'Gray', [switch]$NoConsole)
    $ts   = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$ts] $Msg"
    if ($script:LogFile) { Add-Content -Path $script:LogFile -Value $line -Encoding UTF8 }
    if (-not $NoConsole) { Write-Host $line -ForegroundColor $Color }
}
function Write-Step { param([string]$Msg) Write-Log $Msg -Color Cyan }
function Write-Ok   { param([string]$Msg) Write-Log "  [OK]   $Msg" -Color Green }
function Write-Warn { param([string]$Msg) Write-Log "  [WARN] $Msg" -Color Yellow }
function Write-Fail { param([string]$Msg) Write-Log "  [FAIL] $Msg" -Color Red }

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $p  = New-Object Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# 决定根目录：用户指定 > 检测 D 盘(固定盘) > C 盘
function Get-EnvRoot {
    param([string]$UserRoot)
    if ($UserRoot) { return $UserRoot.TrimEnd('\') }
    $d = [System.IO.DriveInfo]::GetDrives() | Where-Object {
        $_.IsReady -and $_.Name -eq 'D:\' -and $_.DriveType -eq [System.IO.DriveType]::Fixed
    }
    if ($d) { return 'D:\Environment' }
    return 'C:\Environment'
}

# 交互选择根目录所在盘（或自定义路径）
function Choose-EnvRoot {
    $drives = [System.IO.DriveInfo]::GetDrives() | Where-Object { $_.IsReady -and $_.DriveType -eq [System.IO.DriveType]::Fixed }
    $letters = @($drives | ForEach-Object { $_.Name.Substring(0, 1) })
    # D 盘优先排前面（默认建议 D）
    $letters = @($letters | Where-Object { $_ -eq 'D' }) + @($letters | Where-Object { $_ -ne 'D' })
    if ($letters.Count -eq 0) { return 'C:\Environment' }

    Write-Log "请选择 Environment 根目录所在盘:" -Color White
    for ($i = 0; $i -lt $letters.Count; $i++) {
        Write-Host "    [$($i + 1)] $($letters[$i]):\Environment"
    }
    Write-Host "    [0] 自定义路径"
    while ($true) {
        $ans = Read-Host "    请输入序号（直接回车=1）"
        if ([string]::IsNullOrWhiteSpace($ans)) { return "$($letters[0]):\Environment" }
        if ($ans -eq '0') {
            $custom = Read-Host "    请输入自定义根目录完整路径"
            if ($custom) { return $custom.TrimEnd('\') }
            continue
        }
        $n = 0
        if ([int]::TryParse($ans, [ref]$n) -and $n -ge 1 -and $n -le $letters.Count) {
            return "$($letters[$n - 1]):\Environment"
        }
        Write-Warn "输入无效，请重新输入"
    }
}

function Initialize-Environment {
    param([string]$Root)
    $subDirs = @('downloads', 'logs', 'java', 'python', 'c', 'node', 'npm', 'pnpm', 'net', 'git')
    foreach ($d in $subDirs) {
        $p = Join-Path $Root $d
        if (-not (Test-Path $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }
    }
    # npm 随 Node 安装，这里放一份说明文件
    $npmReadme = Join-Path $Root 'npm\README.txt'
    if (-not (Test-Path $npmReadme)) {
        Set-Content -Path $npmReadme -Value "npm 随 Node.js 一起安装，实际位于 node 目录内（node.exe 与 npm.cmd 同目录），本文件夹仅作结构占位。" -Encoding UTF8
    }
    $script:LogFile = Join-Path $Root ("logs\setup_{0}.log" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
}

# 启用网络代理：显式 -Proxy 优先，否则读取系统代理；都没有则不动
function Initialize-Proxy {
    param([string]$ProxyUrl = '')
    if (-not $ProxyUrl) {
        try {
            $reg = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
            if ($reg -and $reg.ProxyEnable -eq 1 -and $reg.ProxyServer) {
                $ProxyUrl = $reg.ProxyServer
                if ($ProxyUrl -match ';') {
                    # 形如 "http=host:port;https=host:port"，取第一个
                    $ProxyUrl = ($ProxyUrl -split ';' | Select-Object -First 1) -replace '^\w+=', ''
                }
            }
        } catch { }
    }
    if (-not $ProxyUrl) { return }
    if ($ProxyUrl -notmatch '^https?://') { $ProxyUrl = "http://$ProxyUrl" }
    try {
        [System.Net.WebRequest]::DefaultWebProxy = New-Object System.Net.WebProxy($ProxyUrl)
        $env:HTTP_PROXY = $ProxyUrl
        $env:HTTPS_PROXY = $ProxyUrl
        Write-Ok "已启用网络代理: $ProxyUrl"
    } catch {
        Write-Warn "代理设置失败: $($_.Exception.Message)"
    }
}

# 清理超过保留天数的旧日志
function Clear-OldLogs {
    param([int]$KeepDays = 30)
    if ($KeepDays -le 0) { return }
    try {
        $logDir = Join-Path $script:EnvRoot 'logs'
        if (-not (Test-Path $logDir)) { return }
        $cutoff = (Get-Date).AddDays(-$KeepDays)
        $old = @(Get-ChildItem $logDir -Filter '*.log' -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cutoff })
        if ($old.Count -gt 0) {
            $old | Remove-Item -Force -ErrorAction SilentlyContinue
            Write-Ok "已清理 $($old.Count) 个超过 $KeepDays 天的旧日志"
        }
    } catch { }
}

# 读取 JSON 配置文件（失败返回 $null）
function Read-AppConfig {
    param([string]$Path)
    try {
        if (-not (Test-Path $Path)) { return $null }
        return (Get-Content $Path -Raw -Encoding UTF8 | ConvertFrom-Json)
    } catch {
        Write-Warn "读取配置文件失败: $($_.Exception.Message)"
        return $null
    }
}

# 生成示例配置文件
function Write-SampleConfig {
    param([string]$Path)
    $sample = [ordered]@{
        _说明         = 'Tools=要装哪些工具(留空=全部)；PythonVersion=Python默认版本系列；PipLibGroups=要装库的类别(留空=不装库；可选: 数据处理/可视化/Web开发/网络爬虫/机器学习AI/办公自动化/命令行配置/测试与质量/环境与打包/嵌入式开发)；Proxy=代理地址(留空=自动读系统代理)；KeepLogDays=日志保留天数'
        Tools         = @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')
        PythonVersion = '3.12'
        PipLibGroups  = @()
        Proxy         = ''
        KeepLogDays   = 30
    }
    $sample | ConvertTo-Json -Depth 4 | Set-Content -Path $Path -Encoding UTF8
    Write-Ok "已生成示例配置文件: $Path"
}

# 在系统 PATH 中查找命令（排除 Windows 商店占位程序）
function Get-SystemCommand {
    param([string[]]$Names)
    foreach ($n in $Names) {
        # 只认真正可执行的（.exe/.cmd/.bat/.com）：PowerShell 的 .ps1 shim（npm 全局包常见）不能直接 Start-Process，
        # 否则版本读不出来；同类里 .exe 优先，其次 .cmd/.bat
        $cands = @(Get-Command $n -All -ErrorAction SilentlyContinue | Where-Object {
            $_.Source -and ($_.Source -notmatch 'WindowsApps') -and ($_.Source -match '\.(exe|cmd|bat|com)$')
        })
        if ($cands.Count -gt 0) {
            $pick = @($cands | Where-Object { $_.Source -match '\.exe$' })
            if ($pick.Count -eq 0) { $pick = @($cands) }
            return [pscustomobject]@{ Name = $n; Source = $pick[0].Source }
        }
    }
    return $null
}

function Get-ToolVersion {
    # 注意：参数名不能叫 $Args —— 它会跟 PowerShell 自动变量 $args 冲突，函数体里读到的是空值
    param([string]$Exe, [string[]]$Arguments, [int]$TimeoutSec = 10)
    $tmpOut = [System.IO.Path]::GetTempFileName()
    $tmpErr = [System.IO.Path]::GetTempFileName()
    try {
        if ($Exe -like '*.cmd' -or $Exe -like '*.bat') {
            $p = Start-Process -FilePath 'cmd.exe' -ArgumentList @('/c', "`"$Exe`" $($Arguments -join ' ')") -RedirectStandardOutput $tmpOut -RedirectStandardError $tmpErr -PassThru -WindowStyle Hidden -ErrorAction Stop
        } else {
            $p = Start-Process -FilePath $Exe -ArgumentList $Arguments -RedirectStandardOutput $tmpOut -RedirectStandardError $tmpErr -PassThru -WindowStyle Hidden -ErrorAction Stop
        }
        # 超时保护：命令挂起就杀掉，避免检测卡死
        if (-not $p.WaitForExit($TimeoutSec * 1000)) {
            try { $p.Kill() } catch { }
            return ''
        }
        $out = (Get-Content $tmpOut -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $tmpErr -Raw -ErrorAction SilentlyContinue)
        $first = ($out -split "`r?`n" | Where-Object { $_.Trim() } | Select-Object -First 1)
        return $first.Trim()
    } catch {
        return ''
    } finally {
        Remove-Item $tmpOut -ErrorAction SilentlyContinue
        Remove-Item $tmpErr -ErrorAction SilentlyContinue
    }
}

# 同步流式下载单个 URL（断点续传 + 自动重试 + 超时 + 速度检测 + SHA256 校验）
#   Done    : 是否成功下载完成
#   Error   : 失败原因
#   TooSlow : 是否因速度过慢而中止（提示切换镜像）
function Download-SingleStream {
    param(
        [string]$Url,
        [string]$OutFile,
        [int]$ReadWriteTimeoutSec = 30,   # 连续 30 秒无数据判定卡死
        [double]$SlowSpeedKBps = 200,     # 低于 200 KB/s 视为过慢
        [int]$SlowCheckSec = 5,           # 每 5 秒统计一次速度
        [int]$Retries = 2,                # 同一源自动重试次数（断点续传）
        [string]$Checksum = ''            # 期望的 SHA256（空则跳过校验）
    )

    for ($attempt = 1; $attempt -le ($Retries + 1); $attempt++) {
        if ($attempt -gt 1) { Write-Warn "下载中断，第 $attempt 次尝试（断点续传）..." }

        # 断点：已有部分文件
        $existingLen = [long]0
        if (Test-Path $OutFile) { $existingLen = (Get-Item $OutFile).Length }

        $req = [System.Net.HttpWebRequest]::Create($Url)
        $req.UserAgent = 'setup-environment/1.0'
        $req.Timeout = 30000                  # 连接超时 30 秒
        $req.ReadWriteTimeout = $ReadWriteTimeoutSec * 1000
        $req.AllowAutoRedirect = $true
        if ($existingLen -gt 0) { $req.AddRange($existingLen) }   # 断点续传

        Write-Log "    正在连接服务器 ..." -Color DarkGray
        try {
            $resp = $req.GetResponse()
        } catch [System.Net.WebException] {
            # 4xx（如 404）说明这个地址确实没有文件，重试也没用 → 立即返回，省时间
            $statusCode = 0
            if ($_.Exception.Response) {
                try { $statusCode = [int]$_.Exception.Response.StatusCode } catch { $statusCode = 0 }
            }
            if ($statusCode -ge 400 -and $statusCode -lt 500) {
                return @{ Done = $false; Error = "HTTP $statusCode（该地址无此文件）"; TooSlow = $false }
            }
            if ($attempt -le $Retries) { Start-Sleep -Seconds 1; continue }
            return @{ Done = $false; Error = "连接失败: $($_.Exception.Message)"; TooSlow = $false }
        } catch {
            if ($attempt -le $Retries) { Start-Sleep -Seconds 1; continue }
            return @{ Done = $false; Error = "连接失败: $($_.Exception.Message)"; TooSlow = $false }
        }

        $isPartial = ($resp.StatusCode -eq [System.Net.HttpStatusCode]::PartialContent)
        $stream = $resp.GetResponseStream()

        if ($isPartial -and $existingLen -gt 0) {
            $fs = [System.IO.File]::Open($OutFile, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write)
        } else {
            $fs = [System.IO.File]::Create($OutFile)
            $existingLen = 0
        }
        $total = $existingLen + $resp.ContentLength   # 206 时 ContentLength 是剩余部分

        $buffer   = New-Object byte[] 65536
        $received = [long]$existingLen
        $sw       = [System.Diagnostics.Stopwatch]::StartNew()
        $segBytes = [long]0
        $segWatch = [System.Diagnostics.Stopwatch]::StartNew()
        $painted  = $false
        $lastPaintMs = 0

        $outcome = 'done'    # done / stalled / slow
        $errMsg  = ''

        try {
            while ($true) {
                try {
                    $n = $stream.Read($buffer, 0, $buffer.Length)
                } catch {
                    $outcome = 'stalled'
                    $errMsg  = $_.Exception.Message
                    break
                }
                if ($n -le 0) { break }    # 下载完成

                $fs.Write($buffer, 0, $n)
                $received += $n
                $segBytes += $n

                # 文本进度（行内刷新，每 200ms 一次）：不依赖 Write-Progress，任何终端都看得到
                if (($sw.ElapsedMilliseconds - $lastPaintMs) -ge 200) {
                    $lastPaintMs = $sw.ElapsedMilliseconds
                    $elapsed = $sw.Elapsed.TotalSeconds
                    $speed = if ($elapsed -gt 0) { ($received - $existingLen) / $elapsed } else { 0 }
                    $fname = [System.IO.Path]::GetFileName($OutFile)
                    if ($total -gt 0) {
                        $pct = [math]::Min(100, [int](($received / $total) * 100))
                        $line = "    下载 $fname  $pct%  $([math]::Round($received/1MB,1))/$([math]::Round($total/1MB,1)) MB  $([math]::Round($speed/1KB,1)) KB/s"
                    } else {
                        $line = "    下载 $fname  已下载 $([math]::Round($received/1MB,1)) MB  $([math]::Round($speed/1KB,1)) KB/s"
                    }
                    Write-Host ("`r" + $line + "        ") -NoNewline
                    $painted = $true
                }

                # 慢速检测（所有文件，每 SlowCheckSec 秒一次）
                if ($segWatch.Elapsed.TotalSeconds -ge $SlowCheckSec) {
                    $segSpeed = $segBytes / $segWatch.Elapsed.TotalSeconds / 1KB   # KB/s
                    $segWatch.Restart()
                    $segBytes = 0
                    # 顺便往日志文件留一条进度，方便事后查看
                    if ($script:LogFile -and $total -gt 0) {
                        $pctLog = [math]::Min(100, [int](($received / $total) * 100))
                        Add-Content -Path $script:LogFile -Encoding UTF8 -Value ("[{0}] 下载进度: {1}%  {2}/{3} MB  {4} KB/s" -f (Get-Date -Format 'HH:mm:ss'), $pctLog, [math]::Round($received/1MB,1), [math]::Round($total/1MB,1), [math]::Round($segSpeed,1))
                    }
                    if ($segSpeed -lt $SlowSpeedKBps) {
                        $outcome = 'slow'
                        break
                    }
                }

                # 用户下载时手动按 1 切换下载源
                try {
                    if ([Console]::KeyAvailable) {
                        $key = [Console]::ReadKey($true)
                        # 清空残留按键，避免连锁切换
                        while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) }
                        if ($key.KeyChar -eq '1') {
                            $outcome = 'user-switch'
                            break
                        }
                    }
                } catch { }
            }
        } finally {
            $fs.Close()
            $stream.Close()
            $resp.Close()
            # 结束行内进度行：换行，避免后续输出粘在同一行
            if ($painted) { Write-Host "" }
        }

        if ($outcome -eq 'slow') {
            return @{ Done = $false; Error = "速度过慢"; TooSlow = $true }
        }
        if ($outcome -eq 'user-switch') {
            return @{ Done = $false; Error = "用户手动切换"; TooSlow = $false; UserSwitch = $true }
        }
        if ($outcome -eq 'stalled') {
            if ($attempt -le $Retries) { continue }   # 断点续传重试
            return @{ Done = $false; Error = "读取中断(可能超时): $errMsg"; TooSlow = $false }
        }
        break   # 下载完成
    }

    # 结果校验
    if (-not (Test-Path $OutFile)) { return @{ Done = $false; Error = "未生成文件"; TooSlow = $false } }
    if ((Get-Item $OutFile).Length -eq 0) { return @{ Done = $false; Error = "文件大小为 0"; TooSlow = $false } }

    # SHA256 校验
    if ($Checksum) {
        Write-Step "校验 SHA256 ..."
        $actual = (Get-FileHash -Path $OutFile -Algorithm SHA256).Hash.ToLower()
        if ($actual -ne $Checksum.ToLower()) {
            Remove-Item $OutFile -ErrorAction SilentlyContinue   # 删掉损坏文件，避免下次错误续传
            return @{ Done = $false; Error = "SHA256 校验失败（期望 $Checksum，实际 $actual）"; TooSlow = $false }
        }
        Write-Ok "SHA256 校验通过"
    }

    Write-Ok "下载完成，大小 $([math]::Round((Get-Item $OutFile).Length/1MB,1)) MB"
    return @{ Done = $true; Error = ''; TooSlow = $false }
}

# 从校验和文件（SHASUMS256.txt / .sha256 等）里提取某个文件的 SHA256
function Get-ChecksumFromFile {
    param([string]$ChecksumUrl, [string]$FileName)
    try {
        $content = (Invoke-WebRequest -Uri $ChecksumUrl -UseBasicParsing -TimeoutSec 30).Content
        $escaped = [regex]::Escape($FileName)
        foreach ($line in ($content -split "`r?`n")) {
            if ($line -match "^([0-9a-fA-F]{64})\s+\*?$escaped\s*$") {
                return $Matches[1].ToLower()
            }
        }
    } catch { }
    return ''
}

# 解析阿里云 Temurin 镜像（目录结构与官方不同，需动态匹配版本）
function Get-AliyunTemurin {
    param([int]$Major)
    try {
        $base = "https://mirrors.aliyun.com/eclipse/temurin-compliance/temurin/$Major/"
        # 1. 列出所有 jdk-* 目录
        $html = (Invoke-WebRequest -Uri $base -UseBasicParsing -TimeoutSec 20).Content
        $dirs = [regex]::Matches($html, 'href="(jdk-[^"/]+)/"') | ForEach-Object { $_.Groups[1].Value }
        if (-not $dirs) { return $null }

        # 2. 选最新版本（去掉 +build，按版本号排序，跳过无法解析的）
        $latest = $dirs | ForEach-Object {
            $raw = ($_ -replace '^jdk-', '') -split '\+'
            try { $v = [version]$raw[0] } catch { $v = $null }
            if ($v) { [pscustomobject]@{ Dir = $_; Ver = $v } }
        } | Sort-Object Ver -Descending | Select-Object -First 1
        if (-not $latest) { return $null }

        # 3. 进入目录，找 Windows x64 JDK zip
        $dirUrl = "$base$($latest.Dir)/"
        $dirHtml = (Invoke-WebRequest -Uri $dirUrl -UseBasicParsing -TimeoutSec 20).Content
        $zipMatch = [regex]::Match($dirHtml, 'href="(OpenJDK' + $Major + 'U-jdk_x64_windows_hotspot_[^"]+\.zip)"')
        if (-not $zipMatch.Success) { return $null }
        $zipName = $zipMatch.Groups[1].Value

        # 4. 找对应 sha256 校验值
        $checksum = ''
        $shaMatch = [regex]::Match($dirHtml, 'href="(' + [regex]::Escape($zipName) + '\.sha256\.txt)"')
        if ($shaMatch.Success) {
            try {
                $checksum = (Invoke-WebRequest -Uri "$dirUrl$($shaMatch.Groups[1].Value)" -UseBasicParsing -TimeoutSec 20).Content.Trim()
            } catch { $checksum = '' }
        }

        # 5. 提取版本号（用于目录命名/manifest）
        $ver = ($latest.Dir -replace '^jdk-', '') -replace '\+.*', ''

        return @{ Url = "$dirUrl$zipName"; Checksum = $checksum; Version = $ver }
    } catch {
        return $null
    }
}

# 测单个 URL 的下载速度（字节/秒），失败/超时返回 0
function Test-UrlSpeed {
    param([string]$Url, [int]$ProbeBytes = 131072, [int]$TimeoutMs = 3000)
    try {
        $req = [System.Net.HttpWebRequest]::Create($Url)
        $req.UserAgent = 'setup-environment/1.0'
        $req.Timeout = $TimeoutMs
        $req.ReadWriteTimeout = $TimeoutMs
        $req.AllowAutoRedirect = $true
        $req.AddRange(0, $ProbeBytes - 1)   # 只探测前 128KB，测速用
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $resp = $req.GetResponse()
        $stream = $resp.GetResponseStream()
        $buf = New-Object byte[] 8192
        $got = 0
        while ($got -lt $ProbeBytes) {
            $n = $stream.Read($buf, 0, $buf.Length)
            if ($n -le 0) { break }
            $got += $n
        }
        $sw.Stop()
        $stream.Close()
        $resp.Close()
        if ($got -gt 0 -and $sw.Elapsed.TotalSeconds -gt 0) {
            return [double]($got / $sw.Elapsed.TotalSeconds)
        }
        return 0
    } catch {
        return 0
    }
}

# 按实测速度对 URL 排序（快在前，测速失败的排后面）
function Sort-UrlsBySpeed {
    param([string[]]$Urls)
    if ($Urls.Count -le 1) { return @($Urls) }
    $list = @()
    foreach ($u in $Urls) {
        $list += [pscustomobject]@{ Url = $u; Speed = (Test-UrlSpeed -Url $u) }
    }
    return @($list | Sort-Object -Property @{ Expression = { $_.Speed }; Descending = $true } | ForEach-Object { $_.Url })
}

# 探测某个 URL 是否真实存在（HEAD 请求；不支持 HEAD 时回退 Range GET）
function Test-UrlExists {
    param([string]$Url, [int]$TimeoutMs = 15000)
    try {
        $req = [System.Net.HttpWebRequest]::Create($Url)
        $req.Method = 'HEAD'
        $req.UserAgent = 'setup-environment/1.0'
        $req.Timeout = $TimeoutMs
        $req.AllowAutoRedirect = $true
        $resp = $req.GetResponse()
        $code = [int]$resp.StatusCode
        $resp.Close()
        return ($code -ge 200 -and $code -lt 400)
    } catch [System.Net.WebException] {
        $resp = $_.Exception.Response
        if ($resp) {
            $code = [int]$resp.StatusCode
            if ($code -eq 405 -or $code -eq 403) {
                # 服务器不支持 HEAD → 用 Range GET 再确认一次
                try {
                    $req2 = [System.Net.HttpWebRequest]::Create($Url)
                    $req2.UserAgent = 'setup-environment/1.0'
                    $req2.Timeout = $TimeoutMs
                    $req2.AllowAutoRedirect = $true
                    $req2.AddRange(0, 0)
                    $r2 = $req2.GetResponse()
                    $r2.Close()
                    return $true
                } catch { return $false }
            }
        }
        return $false
    } catch {
        return $false
    }
}

# 从候选版本（从新到旧）里找出第一个真正有 Windows 安装包（python-x.y.z-amd64.exe）的版本
# 背景：Python 进入安全维护期后只发布源码，版本目录存在但没有 amd64.exe（如 3.12.11+）
function Select-PythonInstallableVersion {
    param([string[]]$Versions)
    foreach ($v in $Versions) {
        if (-not $v) { continue }
        $fn = "python-$v-amd64.exe"
        if (Test-UrlExists -Url "https://registry.npmmirror.com/-/binary/python/$v/$fn") { return $v }
        if (Test-UrlExists -Url "https://www.python.org/ftp/python/$v/$fn") { return $v }
    }
    return $null
}

# 下载（官方源 + 国内镜像；慢/失败时询问或自动切换镜像）
function Invoke-FileDownload {
    param(
        [string]$Url,
        [string]$OutFile,
        [string[]]$Mirrors = @(),
        [string]$Checksum = ''
    )

    # 复用本地已有安装包（离线可用）：有 .done 标记，或带校验和且校验通过
    if (Test-Path $OutFile) {
        $fi = Get-Item $OutFile -ErrorAction SilentlyContinue
        if ($fi -and $fi.Length -gt 0) {
            $ok = $false
            if (Test-Path ($OutFile + '.done')) { $ok = $true }
            elseif ($Checksum) {
                try { $ok = ((Get-FileHash -Path $OutFile -Algorithm SHA256).Hash.ToLower() -eq $Checksum.ToLower()) } catch { $ok = $false }
            }
            if ($ok) {
                Write-Ok "复用本地已有安装包: $(Split-Path $OutFile -Leaf)（$([math]::Round($fi.Length/1MB,1)) MB）"
                return
            }
        }
        # 未完成/无完成标记 → 保留文件，交给 Download-SingleStream 断点续传（不要在这里删除）
    }

    # 镜像优先：国内镜像排前面，官方源兜底
    $urls = New-Object System.Collections.Generic.List[string]
    foreach ($m in $Mirrors) {
        if ($m -and $m -ne $Url -and -not $urls.Contains($m)) { $urls.Add($m) }
    }
    $urls.Add($Url)

    # 多个源时先测速排序：快的优先，省得挨个试慢源
    if ($urls.Count -gt 1) {
        Write-Step "正在测速排序下载源（共 $($urls.Count) 个，各探测约 128KB）..."
        $sorted = Sort-UrlsBySpeed -Urls $urls.ToArray()
        $urls = New-Object System.Collections.Generic.List[string]
        foreach ($u in $sorted) { $urls.Add($u) }
        Write-Ok "测速完成，将按速度从快到慢依次尝试"
    }

    $idx = 0
    while ($idx -lt $urls.Count) {
        $current = $urls[$idx]
        if ($idx -eq 0) { Write-Step "开始下载 [源 $($idx + 1)/$($urls.Count)]: $current" }
        else            { Write-Step "切换镜像源 [源 $($idx + 1)/$($urls.Count)]（还剩 $($urls.Count - $idx - 1) 个）: $current" }

        if ($urls.Count -gt 1) { Write-Host "    下载中可按 1 键手动切换下载源（剩余 $($urls.Count - $idx - 1) 个备选源）" -ForegroundColor DarkGray }

        $result = Download-SingleStream -Url $current -OutFile $OutFile -Checksum $Checksum
        if ($result.Done) {
            # 打上完成标记，供下次/离线复用
            Set-Content -Path ($OutFile + '.done') -Value (Get-Date).ToString('o') -Encoding ASCII -ErrorAction SilentlyContinue
            return
        }

        # 用户手动按 1 切换：直接切下一个源，不询问
        if ($result.UserSwitch) {
            if ($idx -lt $urls.Count - 1) {
                Remove-Item $OutFile -ErrorAction SilentlyContinue
                $idx++
                continue
            }
            throw "已是最后一个下载源，无法继续切换"
        }

        # 失败或过慢
        if ($idx -lt $urls.Count - 1) {
            if ($script:Interactive) {
                $ans = Read-Host "    $($result.Error)，是否切换到国内镜像继续下载？（还剩 $($urls.Count - $idx - 1) 个源）[Y/N]"
                if ($ans -notmatch '^[Yy]') { throw "下载失败: $($result.Error)（用户放弃切换镜像）" }
            } else {
                Write-Warn "$($result.Error)，自动切换到镜像源（还剩 $($urls.Count - $idx - 1) 个）"
            }
            Remove-Item $OutFile -ErrorAction SilentlyContinue
            $idx++
            continue
        }
        if ($urls.Count -eq 1) {
            throw "下载失败: $($result.Error)（该工具暂未配置国内镜像，可手动下载安装包后用《手动选择本地安装包》安装）"
        }
        throw "下载失败: $($result.Error)（所有镜像源均失败）"
    }
}

# 解压（优先系统 tar.exe，回退 Expand-Archive）
function Expand-ArchiveFile {
    param([string]$Archive, [string]$Dest)
    if (-not (Test-Path $Dest)) { New-Item -ItemType Directory -Path $Dest -Force | Out-Null }
    $tar = Get-Command tar.exe -ErrorAction SilentlyContinue
    if ($tar) {
        Write-Step "解压(系统 tar): $([System.IO.Path]::GetFileName($Archive)) -> $Dest"
        & tar.exe -xf $Archive -C $Dest
        if ($LASTEXITCODE -ne 0) { throw "tar 解压失败 (退出码 $LASTEXITCODE)" }
    } else {
        Write-Step "解压(Expand-Archive): $([System.IO.Path]::GetFileName($Archive)) -> $Dest"
        Expand-Archive -Path $Archive -DestinationPath $Dest -Force
    }
}

# 弹出文件夹选择框（需要 STA，Windows PowerShell 5.1 默认 STA）
function Select-Folder {
    param([string]$Description, [string]$Initial)
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $Description
    if ($Initial -and (Test-Path $Initial)) { $dlg.SelectedPath = $Initial }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
    return $null
}

# 弹出文件选择框
function Select-File {
    param([string]$Title, [string]$Filter)
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title  = $Title
    $dlg.Filter = $Filter
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.FileName }
    return $null
}

# ---------------------------------------------------------------------------
# 2. 环境变量辅助函数（核心：自动检测已配好的，避免重复）
# ---------------------------------------------------------------------------

# 判断某个目录是否已经存在于「用户级 PATH + 系统级 PATH」合并结果里
function Test-PathInEnvironment {
    param([string]$Dir)
    $dirNorm = $Dir.TrimEnd('\')
    $all = @(
        [Environment]::GetEnvironmentVariable('Path', 'User'),
        [Environment]::GetEnvironmentVariable('Path', 'Machine')
    ) | ForEach-Object { $_ -split ';' } |
        Where-Object { $_ } | ForEach-Object { $_.Trim().TrimEnd('\') }
    return [bool]($all | Where-Object { $_ -ieq $dirNorm })
}

# 判断某个变量（如 JAVA_HOME/DOTNET_ROOT）是否已在用户级或系统级配置
function Get-ExistingEnvValue {
    param([string]$Name)
    $m = [Environment]::GetEnvironmentVariable($Name, 'Machine')
    $u = [Environment]::GetEnvironmentVariable($Name, 'User')
    if ($m) { return @{ Scope = 'Machine'; Value = $m } }
    if ($u) { return @{ Scope = 'User'; Value = $u } }
    return $null
}

# 设置环境变量：已配置好(系统级优先)就跳过，否则写入目标作用域
function Set-EnvValue {
    param([string]$Name, [string]$Value)
    $existing = Get-ExistingEnvValue -Name $Name
    if ($existing) {
        Write-Ok "环境变量 $Name 已配置($($existing.Scope)级) = $($existing.Value)，跳过"
        return
    }
    [Environment]::SetEnvironmentVariable($Name, $Value, $script:Scope)
    Write-Ok "设置环境变量 $Name = $Value  (作用域: $script:Scope)"
}

# 往 PATH 加目录：已存在(任一作用域)则跳过，否则插到最前
function Add-PathEntry {
    param([string]$Entry)
    $entryNorm = $Entry.TrimEnd('\')
    if (Test-PathInEnvironment -Dir $entryNorm) {
        Write-Ok "PATH 已包含 $entryNorm，跳过"
        return
    }
    $cur = [Environment]::GetEnvironmentVariable('Path', $script:Scope)
    $parts = @($cur -split ';' | Where-Object { $_ -and ($_.Trim() -ne '') } | ForEach-Object { $_.Trim().TrimEnd('\') })
    $new = (@($entryNorm) + $parts) -join ';'
    [Environment]::SetEnvironmentVariable('Path', $new, $script:Scope)
    Write-Ok "PATH 已添加 $entryNorm  (作用域: $script:Scope)"
}

# ---------------------------------------------------------------------------
# 3. 各工具：状态检测
# ---------------------------------------------------------------------------
function Resolve-ToolStatus {
    param([string]$Key)
    $root = $script:EnvRoot
    $st = [pscustomobject]@{
        Key = $Key; Name = ''; Status = 'Missing'
        SystemSource = ''; LocalPath = ''; Version = ''
    }
    switch ($Key) {
        'java' {
            $st.Name = 'Java (JDK)'
            $sys = Get-SystemCommand @('java')
            $loc = @(Get-ChildItem (Join-Path $root 'java') -Directory -ErrorAction SilentlyContinue |
                Where-Object { Test-Path (Join-Path $_.FullName 'bin\java.exe') } | Sort-Object Name -Descending)
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('-version') }
            elseif ($loc.Count -gt 0) { $st.Status = 'Local'; $st.LocalPath = $loc[0].FullName; $st.Version = Get-ToolVersion -Exe (Join-Path $loc[0].FullName 'bin\java.exe') -Arguments @('-version') }
        }
        'python' {
            $st.Name = 'Python'
            $sys = Get-SystemCommand @('python', 'python3', 'py')
            $loc = @(Get-ChildItem (Join-Path $root 'python') -Directory -ErrorAction SilentlyContinue |
                Where-Object { Test-Path (Join-Path $_.FullName 'python.exe') } | Sort-Object Name -Descending)
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            elseif ($loc.Count -gt 0) { $st.Status = 'Local'; $st.LocalPath = $loc[0].FullName; $st.Version = Get-ToolVersion -Exe (Join-Path $loc[0].FullName 'python.exe') -Arguments @('--version') }
        }
        'c' {
            $st.Name = 'C/C++ (MinGW-w64)'
            $sys = Get-SystemCommand @('gcc')
            $gccLocal = Join-Path $root 'c\mingw64\bin\gcc.exe'
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            elseif (Test-Path $gccLocal) { $st.Status = 'Local'; $st.LocalPath = Split-Path (Split-Path $gccLocal); $st.Version = Get-ToolVersion -Exe $gccLocal -Arguments @('--version') }
        }
        'node' {
            $st.Name = 'Node.js'
            $sys = Get-SystemCommand @('node')
            $loc = @(Get-ChildItem (Join-Path $root 'node') -Directory -ErrorAction SilentlyContinue |
                Where-Object { Test-Path (Join-Path $_.FullName 'node.exe') } | Sort-Object Name -Descending)
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            elseif ($loc.Count -gt 0) { $st.Status = 'Local'; $st.LocalPath = $loc[0].FullName; $st.Version = Get-ToolVersion -Exe (Join-Path $loc[0].FullName 'node.exe') -Arguments @('--version') }
        }
        'npm' {
            $st.Name = 'npm (随 Node.js)'
            $sys = Get-SystemCommand @('npm')
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            else {
                $nodeDir = @(Get-ChildItem (Join-Path $root 'node') -Directory -ErrorAction SilentlyContinue |
                    Where-Object { Test-Path (Join-Path $_.FullName 'npm.cmd') } | Sort-Object Name -Descending)
                if ($nodeDir.Count -gt 0) { $st.Status = 'Local'; $st.LocalPath = $nodeDir[0].FullName; $st.Version = Get-ToolVersion -Exe (Join-Path $nodeDir[0].FullName 'npm.cmd') -Arguments @('--version') }
            }
        }
        'pnpm' {
            $st.Name = 'pnpm'
            $sys = Get-SystemCommand @('pnpm')
            $pnpmLocal = Join-Path $root 'pnpm\pnpm.exe'
            if (-not (Test-Path $pnpmLocal)) { $pnpmLocal = Join-Path $root 'pnpm\pnpm.cmd' }
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            elseif (Test-Path $pnpmLocal) {
                $st.Status = 'Local'; $st.LocalPath = Split-Path $pnpmLocal
                $exe = if ($pnpmLocal -like '*.cmd') { 'pnpm.cmd' } else { 'pnpm.exe' }
                $st.Version = Get-ToolVersion -Exe (Join-Path $st.LocalPath $exe) -Arguments @('--version')
            }
        }
        'net' {
            $st.Name = '.NET SDK'
            $sys = Get-SystemCommand @('dotnet')
            $dotnetLocal = Join-Path $root 'net\dotnet.exe'
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            elseif (Test-Path $dotnetLocal) { $st.Status = 'Local'; $st.LocalPath = Split-Path $dotnetLocal; $st.Version = Get-ToolVersion -Exe $dotnetLocal -Arguments @('--version') }
        }
        'git' {
            $st.Name = 'Git'
            $sys = Get-SystemCommand @('git')
            $gitDir = Join-Path $root 'git'
            $gitExe = Join-Path $gitDir 'cmd\git.exe'
            if (-not (Test-Path $gitExe)) { $gitExe = Join-Path $gitDir 'bin\git.exe' }
            if ($sys) { $st.Status = 'System'; $st.SystemSource = $sys.Source; $st.Version = Get-ToolVersion -Exe $sys.Source -Arguments @('--version') }
            elseif (Test-Path $gitExe) { $st.Status = 'Local'; $st.LocalPath = $gitDir; $st.Version = Get-ToolVersion -Exe $gitExe -Arguments @('--version') }
        }
    }
    return $st
}

# 验证用户手动指定的目录里是否有对应可执行文件
function Test-ToolDirValid {
    param([string]$Key, [string]$Dir)
    switch ($Key) {
        'java'   { return [bool](Test-Path (Join-Path $Dir 'bin\java.exe')) }
        'python' { return [bool](Test-Path (Join-Path $Dir 'python.exe')) }
        'c'      { return [bool]((Test-Path (Join-Path $Dir 'bin\gcc.exe')) -or (Test-Path (Join-Path $Dir 'gcc.exe'))) }
        'node'   { return [bool](Test-Path (Join-Path $Dir 'node.exe')) }
        'pnpm'   { return [bool]((Test-Path (Join-Path $Dir 'pnpm.exe')) -or (Test-Path (Join-Path $Dir 'pnpm.cmd'))) }
        'net'    { return [bool](Test-Path (Join-Path $Dir 'dotnet.exe')) }
        'git'    { return [bool]((Test-Path (Join-Path $Dir 'cmd\git.exe')) -or (Test-Path (Join-Path $Dir 'bin\git.exe'))) }
    }
    return $false
}

# ---------------------------------------------------------------------------
# 4. 各工具：安装函数（都支持 -PackagePath 手动包；为空则自动下载）
# ---------------------------------------------------------------------------

# 配置 pip 使用国内镜像源（写 pip.ini）
function Set-PipMirror {
    param([string]$IndexUrl)
    try {
        $pipDir = Join-Path $env:APPDATA 'pip'
        if (-not (Test-Path $pipDir)) { New-Item -ItemType Directory -Path $pipDir -Force | Out-Null }
        $pipIni = Join-Path $pipDir 'pip.ini'
        $hostName = ([uri]$IndexUrl).Host
        $content = "[global]`r`nindex-url = $IndexUrl`r`n`r`n[install]`r`ntrusted-host = $hostName`r`n"
        # 必须写「UTF-8 无 BOM」：带 BOM 的 pip.ini 会让 pip 报 "File contains no section headers"（BOM 字节被当成 [global] 的一部分）
        [System.IO.File]::WriteAllText($pipIni, $content, (New-Object System.Text.UTF8Encoding($false)))
        Write-Ok "已配置 pip 镜像源: $IndexUrl"
        Write-Ok "配置文件: $pipIni"
    } catch {
        Write-Warn "配置 pip 镜像源失败: $($_.Exception.Message)"
    }
}

# 修复旧版本脚本写出的「带 BOM 的 pip.ini」：pip 读到 BOM 会报 "File contains no section headers"
function Repair-PipConfig {
    $pipIni = Join-Path $env:APPDATA 'pip\pip.ini'
    if (-not (Test-Path $pipIni)) { return }
    try {
        $bytes = [System.IO.File]::ReadAllBytes($pipIni)
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
            $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
            [System.IO.File]::WriteAllText($pipIni, $text, (New-Object System.Text.UTF8Encoding($false)))
            Write-Ok "已修复 pip.ini 编码（去掉 BOM 头，pip 现在可正常读取）"
        }
    } catch {
        Write-Warn "检查/修复 pip.ini 失败: $($_.Exception.Message)"
    }
}

# 对内置的 PyPI 国内镜像逐个测速，返回按速度从快到慢排序的列表（每项 @{Name; Url; SpeedKBps}）
function Get-SortedPipMirrors {
    Write-Step "测速 PyPI 镜像源（按速度从快到慢排序）..."
    $list = @()
    foreach ($kv in $script:PipMirrors.GetEnumerator()) {
        $probe = ($kv.Value.TrimEnd('/') + '/numpy/')
        $sp = 0
        try { $sp = [double](Test-UrlSpeed -Url $probe -ProbeBytes 131072 -TimeoutMs 4000) } catch { $sp = 0 }
        $spKB = [math]::Round($sp / 1KB, 1)
        Write-Log ("    {0,-10} {1,8} KB/s" -f $kv.Key, $spKB) -Color DarkGray
        $list += [pscustomobject]@{ Name = $kv.Key; Url = $kv.Value; SpeedKBps = $spKB }
    }
    $ranked = @($list | Sort-Object -Property @{ Expression = { $_.SpeedKBps }; Descending = $true })
    if ($ranked.Count -gt 0 -and $ranked[0].SpeedKBps -gt 0) {
        Write-Ok "最快镜像: $($ranked[0].Url)（约 $($ranked[0].SpeedKBps) KB/s）"
    } else {
        Write-Warn "所有镜像测速失败/极慢，将按顺序逐个尝试"
    }
    return $ranked
}

# pip 的临时下载目录（%TEMP%\pip-*）当前总大小，用来判断下载速度
function Get-PipTempBytes {
    $total = [long]0
    try {
        foreach ($d in @(Get-ChildItem -Path $env:TEMP -Directory -Filter 'pip-*' -ErrorAction SilentlyContinue)) {
            try {
                $s = (Get-ChildItem -Path $d.FullName -Recurse -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
                if ($s) { $total += [long]$s }
            } catch { }
        }
    } catch { }
    return $total
}

# 删除本次 pip 运行新产生的临时目录（含下到一半的安装包文件）
function Clear-NewPipTempDirs {
    param([string[]]$Before)
    try {
        foreach ($d in @(Get-ChildItem -Path $env:TEMP -Directory -Filter 'pip-*' -ErrorAction SilentlyContinue)) {
            if ($Before -notcontains $d.Name) { Remove-Item $d.FullName -Recurse -Force -ErrorAction SilentlyContinue }
        }
    } catch { }
}

# 把文件新追加的内容输出到控制台，并把新增文本累加到 $AllText（用于解析 pip 进度）
function Show-NewFileText {
    param([string]$Path, [ref]$Pos, [ref]$AllText)
    try {
        if (-not (Test-Path $Path)) { return }
        $t = [System.IO.File]::ReadAllText($Path)
        if ($t.Length -gt $Pos.Value) {
            $chunk = $t.Substring($Pos.Value)
            Write-Host $chunk -NoNewline
            $Pos.Value = $t.Length
            if ($null -ne $AllText) {
                $AllText.Value += $chunk
                if ($AllText.Value.Length -gt 20000) { $AllText.Value = $AllText.Value.Substring($AllText.Value.Length - 6000) }
            }
        }
    } catch { }
}

# 安装单个包：先试最快镜像；下载速度过慢/卡住 → 中止 pip、删掉下到一半的包文件、自动换下一个镜像
# 返回 @{ Ok = $true/$false; Mirror = 成功的镜像URL; Error = 失败原因 }
function Invoke-PipInstallWithFallback {
    param(
        [string]$Python,
        [string]$Package,
        [string[]]$Mirrors,
        [double]$MinSpeedKBps = 100,      # 低于 100 KB/s 视为过慢
        [int]$WindowSec = 6,              # 每 6 秒统计一次下载速度
        [int]$NoActivitySec = 60          # 60 秒没有任何下载进度视为卡死
    )
    $lastErr = ''
    for ($mi = 0; $mi -lt $Mirrors.Count; $mi++) {
        $mirror = $Mirrors[$mi]
        $mHost = $mirror
        try { $mHost = ([uri]$mirror).Host } catch { }
        if ($mi -gt 0) { Write-Log "    → 换镜像 [$($mi + 1)/$($Mirrors.Count)] $mirror" -Color Yellow }

        # 说明：Start-Process 一旦带 -RedirectStandardOutput，PowerShell 5.1 里 ExitCode 会取不到（为空）。
        # 所以用临时 .cmd 包一层：cmd 把 pip 输出重定向到文件、把真实退出码写进 code 文件，我们再读。
        $baseTmp = Join-Path $env:TEMP ("pipslow_" + [guid]::NewGuid().ToString('N'))
        $scriptFile = $baseTmp + '.cmd'
        $outFile    = $baseTmp + '.out.txt'
        $errFile    = $baseTmp + '.err.txt'
        $codeFile   = $baseTmp + '.code.txt'
        $beforeDirs = @(Get-ChildItem -Path $env:TEMP -Directory -Filter 'pip-*' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        $outPos = 0
        $errPos = 0
        $outAll = ''
        $errAll = ''
        $proc = $null
        $aborted = $false
        $procExited = $false
        $exitCode = -1

        $pipCmd = '"' + $Python + '" -u -m pip install ' + $Package + ' -i "' + $mirror + '" --disable-pip-version-check --no-input --timeout 20 --retries 1'
        $bat = "@echo off`r`n$pipCmd > `"$outFile`" 2> `"$errFile`"`r`n> `"$codeFile`" echo %errorlevel%`r`n"
        [System.IO.File]::WriteAllText($scriptFile, $bat, [System.Text.Encoding]::Default)
        try {
            $proc = Start-Process -FilePath $env:ComSpec -ArgumentList @('/c', "`"$scriptFile`"") -PassThru -WindowStyle Hidden
        } catch {
            $lastErr = "无法启动 pip: $($_.Exception.Message)"
            Remove-Item $scriptFile, $outFile, $errFile, $codeFile -ErrorAction SilentlyContinue
            continue
        }

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $prevMetric = Get-PipTempBytes
        $gainInWindow = [long]0       # 本统计窗口内新增的下载量
        $downloadedTotal = [long]0    # 本次累计下载量（仅用于显示进度）
        $windowStart = 0.0
        $activityStart = -1.0
        $lastPaint = 0.0

        while ($true) {
            if ($proc.HasExited) {
                $procExited = $true
                # 读 cmd 写出的真实退出码（等它落盘，最多 1 秒）
                for ($k = 0; $k -lt 10; $k++) {
                    if (Test-Path $codeFile) {
                        try {
                            $ct = Get-Content $codeFile -Raw -ErrorAction SilentlyContinue
                            if ($ct -and $ct.Trim() -match '^-?\d+$') { $exitCode = [int]$ct.Trim(); break }
                        } catch { }
                    }
                    Start-Sleep -Milliseconds 100
                }
                break
            }
            Start-Sleep -Milliseconds 500

            # 回显 pip 的新输出
            Show-NewFileText -Path $outFile -Pos ([ref]$outPos) -AllText ([ref]$outAll)
            Show-NewFileText -Path $errFile -Pos ([ref]$errPos) -AllText ([ref]$errAll)

            # 判断是否处于「安装/编译」阶段（这期间没有下载，不做慢速判定，避免误杀）
            $tail = $outAll
            if ($tail.Length -gt 600) { $tail = $tail.Substring($tail.Length - 600) }
            $installingPhase = ($tail -match 'Installing collected packages|Building wheel|Successfully built|Successfully installed|Created wheel')

            # 下载量：优先取 pip 输出里的 "x.x/14.0 MB" 进度，其次取 TEMP 下 pip-* 临时文件大小
            $curMetric = Get-PipTempBytes
            $mm = [regex]::Matches($outAll, '(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)\s*MB')
            if ($mm.Count -gt 0) {
                $mbNow = 0.0
                [void][double]::TryParse($mm[$mm.Count - 1].Groups[1].Value, [ref]$mbNow)
                $outMetric = [long]($mbNow * 1MB)
                if ($outMetric -gt $curMetric) { $curMetric = $outMetric }
            }
            if ($curMetric -gt $prevMetric) {
                $delta = $curMetric - $prevMetric
                $gainInWindow += $delta
                $downloadedTotal += $delta
                $prevMetric = $curMetric
            } elseif ($curMetric -lt $prevMetric) {
                # 一个 wheel 下完被清理/或换下一个 wheel，重置基准（不当作负增长）
                $prevMetric = $curMetric
            }

            $now = $sw.Elapsed.TotalSeconds
            if ($installingPhase) {
                # 安装/编译阶段：重置速度窗口，不判定慢
                $windowStart = $now
                $gainInWindow = 0
                if ($activityStart -lt 0) { $activityStart = $now }
            }

            if ($activityStart -lt 0 -and $downloadedTotal -gt 0) {
                $activityStart = $now
                $windowStart = $now
                $gainInWindow = 0
            }

            # 约每秒刷新一次自定义进度行
            if ($now - $lastPaint -ge 1) {
                $lastPaint = $now
                if ($installingPhase) {
                    Write-Host ("`r    正在安装/解压 $Package ... 已下载 $([math]::Round($downloadedTotal / 1MB, 1)) MB        ") -NoNewline
                } elseif ($activityStart -ge 0 -and ($now - $windowStart) -gt 0) {
                    $spKB = ($gainInWindow / ($now - $windowStart)) / 1KB
                    Write-Host ("`r    下载中 $Package  已获取 $([math]::Round($downloadedTotal / 1MB, 1)) MB  $([math]::Round($spKB, 1)) KB/s        ") -NoNewline
                } elseif ($activityStart -lt 0) {
                    Write-Host ("`r    解析依赖/准备中 $Package ... 已等待 $([int]$now) 秒        ") -NoNewline
                }
            }

            if (-not $installingPhase) {
                if ($activityStart -lt 0) {
                    if ($now -ge $NoActivitySec) {
                        $aborted = $true
                        $lastErr = "超过 $NoActivitySec 秒没有任何下载进度"
                        break
                    }
                } elseif (($now - $windowStart) -ge $WindowSec) {
                    $spKB = ($gainInWindow / ($now - $windowStart)) / 1KB
                    if ($spKB -lt $MinSpeedKBps) {
                        $aborted = $true
                        $lastErr = "下载速度过慢（约 $([math]::Round($spKB, 1)) KB/s，低于 $MinSpeedKBps KB/s）"
                        break
                    }
                    $windowStart = $now
                    $gainInWindow = 0
                }
            }
        }

        Write-Host ""   # 结束进度行

        # 回显剩余输出
        Show-NewFileText -Path $outFile -Pos ([ref]$outPos) -AllText ([ref]$outAll)
        Show-NewFileText -Path $errFile -Pos ([ref]$errPos) -AllText ([ref]$errAll)

        if ($aborted) {
            try { & taskkill.exe /PID $proc.Id /T /F 2>$null | Out-Null } catch { try { $proc.Kill() } catch { } }
            Write-Warn "镜像 $mHost $lastErr → 已中止下载，并清理下到一半的包文件"
            Clear-NewPipTempDirs -Before $beforeDirs
        } elseif ($procExited -and $exitCode -eq 0) {
            Remove-Item $scriptFile, $outFile, $errFile, $codeFile -ErrorAction SilentlyContinue
            return @{ Ok = $true; Mirror = $mirror; Error = '' }
        } else {
            $lastErr = "pip 退出码 $exitCode"
            Write-Warn "镜像 $mHost 安装失败（$lastErr），清理临时文件后换下一个镜像"
            Clear-NewPipTempDirs -Before $beforeDirs
        }
        Remove-Item $scriptFile, $outFile, $errFile, $codeFile -ErrorAction SilentlyContinue
    }
    return @{ Ok = $false; Mirror = ''; Error = $lastErr }
}

# 交互选择 pip 镜像源（默认阿里云）
function Choose-PipMirror {
    $names = @($script:PipMirrors.Keys)
    Write-Log "请选择 pip 镜像源（加快 Python 装库速度）:" -Color White
    for ($i = 0; $i -lt $names.Count; $i++) {
        Write-Host "    [$($i + 1)] $($names[$i])  $($script:PipMirrors[$names[$i]])"
    }
    while ($true) {
        $ans = Read-Host "    请输入序号（直接回车=1 阿里云）"
        if ([string]::IsNullOrWhiteSpace($ans)) { return $script:PipMirrors[$names[0]] }
        $n = 0
        if ([int]::TryParse($ans, [ref]$n) -and $n -ge 1 -and $n -le $names.Count) {
            return $script:PipMirrors[$names[$n - 1]]
        }
        Write-Warn "输入无效，请输入 1-$($names.Count)"
    }
}

# 配置 npm / pnpm 使用国内镜像源（写用户级 .npmrc，npm 和 pnpm 共用这个 registry）
function Set-NpmRegistry {
    param([string]$Registry = 'https://registry.npmmirror.com')
    try {
        $npmrc = Join-Path $env:USERPROFILE '.npmrc'
        $lines = @()
        if (Test-Path $npmrc) {
            $lines = @(Get-Content $npmrc -ErrorAction SilentlyContinue)
        }
        # 去掉已有的 registry 行，再追加新的（避免重复/冲突）
        $lines = @($lines | Where-Object { $_ -notmatch '^\s*registry\s*=' })
        $lines += "registry=$Registry"
        # 写 UTF-8 无 BOM（避免 npm 读 .npmrc 时被 BOM 干扰）
        [System.IO.File]::WriteAllText($npmrc, (($lines -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
        Write-Ok "已配置 npm/pnpm 镜像源: $Registry"
        Write-Ok "配置文件: $npmrc"
    } catch {
        Write-Warn "配置 npm/pnpm 镜像源失败: $($_.Exception.Message)"
    }
}

# 检测 Python 安装路径（注册表 + py launcher + 常见路径）
function Detect-PythonDir {
    $candidates = @()

    # 1. 注册表检测（用户级 + 系统级）
    #    结构：...\PythonCore\<版本>\InstallPath  （InstallPath 是子键，默认值为安装目录，ExecutablePath 为 python.exe）
    foreach ($rp in @('HKCU:\SOFTWARE\Python\PythonCore', 'HKLM:\SOFTWARE\Python\PythonCore')) {
        if (Test-Path $rp) {
            Get-ChildItem $rp -ErrorAction SilentlyContinue | ForEach-Object {
                $ipKey = Join-Path $_.PSPath 'InstallPath'
                if (Test-Path $ipKey) {
                    $ip = Get-ItemProperty $ipKey -ErrorAction SilentlyContinue
                    if ($ip.ExecutablePath) { $candidates += (Split-Path $ip.ExecutablePath) }
                    elseif ($ip.'(default)') { $candidates += "$($ip.'(default)')".TrimEnd('\') }
                }
            }
        }
    }

    # 2. py launcher 检测
    $py = Get-SystemCommand @('py')
    if ($py) {
        try {
            $prefix = (& $py.Source -c "import sys; print(sys.prefix)" 2>&1 | Out-String).Trim()
            if ($prefix) { $candidates += $prefix }
        } catch { }
    }

    # 3. 常见路径检测
    $commonRoots = @(
        (Join-Path $env:LOCALAPPDATA 'Programs\Python'),
        'C:\Program Files\Python',
        'C:\Python'
    )
    foreach ($root in $commonRoots) {
        if (Test-Path $root) {
            Get-ChildItem $root -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match '^Python\d' -and (Test-Path (Join-Path $_.FullName 'python.exe')) } |
                ForEach-Object { $candidates += $_.FullName }
        }
    }

    # 去重，返回第一个有效（含 python.exe）的
    $candidates | Where-Object { $_ -and (Test-Path (Join-Path $_ 'python.exe')) } |
        ForEach-Object { $_.TrimEnd('\') } | Select-Object -Unique | Select-Object -First 1
}

# 深检测：查找「已安装但未加入 PATH/Environment」的环境目录（注册表 + 常见路径）
# 用于全自动模式识别用户已手动装好、但没加环境变量的环境
function Detect-InstalledDir {
    param([string]$Key)
    switch ($Key) {
        'python' { return Detect-PythonDir }
        'java' {
            $regs = @(
                'HKLM:\SOFTWARE\JavaSoft\Java Development Kit',
                'HKLM:\SOFTWARE\JavaSoft\JDK',
                'HKLM:\SOFTWARE\Eclipse Foundation\JDK',
                'HKLM:\SOFTWARE\Eclipse Adoptium\JDK',
                'HKLM:\SOFTWARE\Microsoft\JDK'
            )
            foreach ($rp in $regs) {
                if (Test-Path $rp) {
                    foreach ($sub in (Get-ChildItem $rp -ErrorAction SilentlyContinue)) {
                        $jh = (Get-ItemProperty -Path $sub.PSPath -Name 'JavaHome' -ErrorAction SilentlyContinue).JavaHome
                        if ($jh -and (Test-Path (Join-Path $jh 'bin\java.exe'))) { return $jh }
                    }
                }
            }
            foreach ($root in @('C:\Program Files\Java', 'C:\Program Files\Eclipse Adoptium', 'C:\Program Files\Microsoft', (Join-Path $env:LOCALAPPDATA 'Programs\Eclipse Adoptium'))) {
                if (Test-Path $root) {
                    foreach ($sub in (Get-ChildItem $root -Directory -ErrorAction SilentlyContinue)) {
                        if (Test-Path (Join-Path $sub.FullName 'bin\java.exe')) { return $sub.FullName }
                    }
                }
            }
            return $null
        }
        'node' {
            # 注册表（Node 官方 MSI / nvm-windows 会写 InstallPath）
            foreach ($rp in @('HKLM:\SOFTWARE\Node.js', 'HKCU:\SOFTWARE\Node.js')) {
                if (Test-Path $rp) {
                    $ip = (Get-ItemProperty -Path $rp -Name 'InstallPath' -ErrorAction SilentlyContinue).InstallPath
                    if ($ip -and (Test-Path (Join-Path $ip 'node.exe'))) { return $ip.TrimEnd('\') }
                }
            }
            foreach ($root in @('C:\Program Files\nodejs', (Join-Path $env:LOCALAPPDATA 'Programs\nodejs'), 'C:\Program Files (x86)\nodejs')) {
                if (Test-Path (Join-Path $root 'node.exe')) { return $root }
            }
            return $null
        }
        'c' {
            foreach ($root in @('C:\mingw64', 'C:\msys64\mingw64', 'C:\msys64\ucrt64', 'C:\Program Files\mingw-w64')) {
                if (Test-Path (Join-Path $root 'bin\gcc.exe')) { return $root }
            }
            return $null
        }
        'net' {
            # 注册表存在性判断（有 SDK 安装记录 → 默认装在 Program Files\dotnet）
            foreach ($rp in @('HKLM:\SOFTWARE\dotnet\Setup\InstalledVersions\x64\sdk', 'HKLM:\SOFTWARE\WOW6432Node\dotnet\Setup\InstalledVersions\x64\sdk')) {
                if (Test-Path $rp) {
                    if (Test-Path 'C:\Program Files\dotnet\dotnet.exe') { return 'C:\Program Files\dotnet' }
                }
            }
            foreach ($root in @('C:\Program Files\dotnet', (Join-Path $env:LOCALAPPDATA 'Microsoft\dotnet'))) {
                if (Test-Path (Join-Path $root 'dotnet.exe')) { return $root }
            }
            return $null
        }
        'git' {
            # 注册表（Git for Windows 安装记录）
            foreach ($rp in @('HKLM:\SOFTWARE\GitForWindows', 'HKCU:\SOFTWARE\GitForWindows')) {
                if (Test-Path $rp) {
                    $ip = (Get-ItemProperty -Path $rp -Name 'InstallPath' -ErrorAction SilentlyContinue).InstallPath
                    if ($ip -and ((Test-Path (Join-Path $ip 'cmd\git.exe')) -or (Test-Path (Join-Path $ip 'bin\git.exe')))) { return $ip }
                }
            }
            foreach ($root in @('C:\Program Files\Git', 'C:\Program Files (x86)\Git', (Join-Path $env:LOCALAPPDATA 'Programs\Git'))) {
                if ((Test-Path (Join-Path $root 'cmd\git.exe')) -or (Test-Path (Join-Path $root 'bin\git.exe'))) { return $root }
            }
            return $null
        }
        'pnpm' { return $null }
    }
    return $null
}

# 图形界面手动安装（启动安装器，检测路径，支持手动输入/jx/qzjx/q）
function Invoke-GuiInstall {
    param(
        [string]$ToolName,          # 工具名，如 "Python"
        [string]$ExeName,           # 检测的 exe 文件名，如 'python.exe'
        [string[]]$DetectCommands,  # 检测命令，如 @('py','python','python3')
        [string]$LaunchExe,         # 安装器路径
        [string[]]$LaunchArgs = @(), # 安装器参数（图形界面通常为空）
        [string]$RecommendedDir = '', # 推荐安装目录（图形界面安装前提示）
        [scriptblock]$ExtraDetect = $null # 额外检测函数（如注册表检测，返回目录或 $null）
    )
    Write-Log "正在打开 $ToolName 安装向导，请在弹出的窗口中完成安装 ..." -Color Yellow
    Write-Log "提示：可自定义安装路径；建议勾选 Add to PATH（如有）"
    if ($RecommendedDir) {
        Write-Log "建议安装到目录: $RecommendedDir" -Color Yellow
    }
    # 记录安装前已有的 Python/工具路径：如果向导还在运行时检测到的还是"旧的那份"，不算本次安装成功
    $preExisting = ''
    $sys0 = Get-SystemCommand @($DetectCommands)
    if ($sys0) { $preExisting = (Split-Path $sys0.Source).TrimEnd('\') }
    if ($ExtraDetect) {
        $e0 = & $ExtraDetect
        if ($e0) { $preExisting = "$e0".TrimEnd('\') }
    }
    # 记录安装前已存在的 msiexec，用来判断向导是否仍在运行（msi 安装的真正进程是 msiexec）
    $msiBefore = @(Get-Process msiexec -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $proc = $null
    if ($LaunchArgs -and $LaunchArgs.Count -gt 0) {
        $proc = Start-Process -FilePath $LaunchExe -ArgumentList $LaunchArgs -PassThru
    } else {
        $proc = Start-Process -FilePath $LaunchExe -PassThru
    }
    Write-Log "向导打开中：脚本会在后台每 2 秒自动检测一次，装完自动继续（无需按回车）..." -Color DarkGray

    $dir = $null
    $elapsed = 0
    $waitLimitSec = 600   # 图形向导由用户手动操作，最多自动等待 10 分钟

    # ---- 阶段 1：自动轮询等待（不打断用户）----
    while ($true) {
        # 刷新进程 PATH（GUI 安装器可能改了用户/系统 PATH，避免检测不到刚装的命令）
        $m = [Environment]::GetEnvironmentVariable('Path', 'Machine')
        $u = [Environment]::GetEnvironmentVariable('Path', 'User')
        $mergedPath = (@($m, $u) | Where-Object { $_ }) -join ';'
        if ($mergedPath) { $env:Path = $mergedPath }

        # 向导是否仍在运行？
        $busy = $false
        if ($proc) { try { if (-not $proc.HasExited) { $busy = $true } } catch { } }
        $newMsi = @(Get-Process msiexec -ErrorAction SilentlyContinue | Where-Object { $msiBefore -notcontains $_.Id })
        if ($newMsi.Count -gt 0) { $busy = $true }

        # 检测安装结果
        $cand = ''
        $sys = Get-SystemCommand @($DetectCommands)
        if ($sys) { $cand = (Split-Path $sys.Source).TrimEnd('\') }
        if (-not $cand -and $ExtraDetect) {
            $extra = & $ExtraDetect
            if ($extra) { $cand = "$extra".TrimEnd('\') }
        }
        if ($cand) {
            # 向导还在跑、且检测到的还是安装前就有的旧路径 → 忽略，继续等新装的
            if ($busy -and $preExisting -and ($cand -ieq $preExisting)) {
                $cand = ''
            } else {
                $dir = $cand
                Write-Ok "检测到 $ToolName 安装路径: $dir"
                break
            }
        }

        if ($elapsed -gt 0 -and ($elapsed % 10 -eq 0)) {
            Write-Log "    等待 $ToolName 安装完成 ... 已等待 $elapsed 秒" -Color DarkGray
        }
        # 向导已关闭、且又等了 10 秒仍没检测到 → 停止自动等待，转手动输入
        if (-not $busy -and $elapsed -ge 10) { break }
        if ($elapsed -ge $waitLimitSec) {
            Write-Warn "自动等待 $ToolName 安装超过 $waitLimitSec 秒，仍未检测到，转为手动输入"
            break
        }
        Start-Sleep -Seconds 2
        $elapsed += 2
    }
    if ($dir) { return $dir }

    # ---- 阶段 2：自动检测不到，手动兜底 ----
    Write-Log "未自动检测到 $ToolName。可手动输入安装路径，或输入 jx 再检测一次、qzjx 强制继续、q 放弃" -Color Yellow
    while ($true) {
        $ans = Read-Host "    请输入 $ToolName 安装路径（或 jx / qzjx / q）"
        if ($ans -match '^[qQ]$') { throw "用户放弃安装 $ToolName" }
        if ($ans -match '^[qQ][zZ][jJ][xX]$') {
            Write-Warn "用户确认已安装完成，强制继续（路径未自动检测到，请自行确保 PATH 正确）"
            return $null
        }
        if ($ans -match '^[jJ][xX]$' -or [string]::IsNullOrWhiteSpace($ans)) {
            # 再检测一次
            $m = [Environment]::GetEnvironmentVariable('Path', 'Machine')
            $u = [Environment]::GetEnvironmentVariable('Path', 'User')
            $mergedPath = (@($m, $u) | Where-Object { $_ }) -join ';'
            if ($mergedPath) { $env:Path = $mergedPath }
            $sys = Get-SystemCommand @($DetectCommands)
            if ($sys) { return (Split-Path $sys.Source) }
            if ($ExtraDetect) {
                $extra = & $ExtraDetect
                if ($extra) { return $extra.TrimEnd('\') }
            }
            Write-Warn "仍未检测到 $ToolName，请确认安装已完成，或直接输入安装目录"
            continue
        }
        $ans = $ans.TrimEnd('\')
        if (Test-Path (Join-Path $ans $ExeName)) { return $ans }
        Write-Warn "路径 $ans 中未找到 $ExeName，请重新输入"
    }
}

# 询问是否用图形界面安装（交互模式下）
function Ask-ForGui {
    param([string]$ToolName)
    if (-not $script:Interactive) { return $false }
    $choice = Read-Choice "请选择 [$ToolName] 的安装方式:" @(
        '静默安装（脚本自动）',
        '打开图形界面手动安装'
    )
    return ($choice -eq 2)
}

# 返回某工具的推荐安装目录（图形界面安装前提示用户）
function Get-RecommendedDir {
    param([string]$Key)
    $root = $script:EnvRoot
    switch ($Key) {
        'java'   { return (Join-Path $root 'java') }
        'python' { return (Join-Path $root 'python') }
        'c'      { return (Join-Path $root 'c\mingw64') }
        'node'   { return (Join-Path $root 'node') }
        'pnpm'   { return (Join-Path $root 'pnpm') }
        'net'    { return (Join-Path $root 'net') }
    }
    return $root
}

# ---------------------------------------------------------------------------
# 3.5 版本选择（列版本列表 + 模糊搜索 + 精确下载链接）
# ---------------------------------------------------------------------------

# 获取 GitHub releases（分页合并，避免 per_page=100 只拿最新 100 个）
function Get-GitHubReleases {
    param([string]$Repo, [int]$MaxPages = 3)
    $all = @()
    for ($page = 1; $page -le $MaxPages; $page++) {
        try {
            $rels = Invoke-RestMethod -Headers $script:GitHubHeaders -Uri "https://api.github.com/repos/$Repo/releases?per_page=100&page=$page"
            if (-not $rels -or @($rels).Count -eq 0) { break }
            $all += @($rels)
        } catch {
            # 403 通常是 GitHub 未登录限流（60 次/小时），提示用户设 GITHUB_TOKEN
            $status = $_.Exception.Response.StatusCode.value__
            if ($status -eq 403 -or "$($_.Exception.Message)" -match 'rate limit') {
                Write-Warn "GitHub 请求被限流，版本列表可能不完整。可设置环境变量 GITHUB_TOKEN 后重试"
            }
            break
        }
    }
    return $all
}

# 获取 GitHub tags（分页合并）
function Get-GitHubTags {
    param([string]$Repo, [int]$MaxPages = 3)
    $all = @()
    for ($page = 1; $page -le $MaxPages; $page++) {
        try {
            $tags = Invoke-RestMethod -Headers $script:GitHubHeaders -Uri "https://api.github.com/repos/$Repo/tags?per_page=100&page=$page"
            if (-not $tags -or @($tags).Count -eq 0) { break }
            $all += @($tags)
        } catch {
            $status = $_.Exception.Response.StatusCode.value__
            if ($status -eq 403 -or "$($_.Exception.Message)" -match 'rate limit') {
                Write-Warn "GitHub 请求被限流，版本列表可能不完整。可设置环境变量 GITHUB_TOKEN 后重试"
            }
            break
        }
    }
    return $all
}

# 版本列表缓存：把在线拉取的版本列表存到本地，限流/断网时用缓存兜底，避免重复请求 GitHub
function Get-VersionCachePath {
    param([string]$Key)
    # 缓存文件名带结构版本号：旧版本脚本写入的过期/格式不对的缓存会被自动忽略
    return Join-Path $script:CacheDir "versions_v2_$Key.json"
}

function Read-VersionCache {
    param([string]$Key, [int]$MaxAgeHours = 24)
    if (-not $script:CacheDir) { return $null }
    $path = Get-VersionCachePath -Key $Key
    if (-not (Test-Path $path)) { return $null }
    try {
        $obj = Get-Content $path -Raw | ConvertFrom-Json
        $age = (Get-Date) - [datetime]$obj.SavedAt
        if ($age.TotalHours -gt $MaxAgeHours) { return $null }
        return @($obj.Versions)
    } catch { return $null }
}

function Write-VersionCache {
    param([string]$Key, [object[]]$Versions)
    if (-not $script:CacheDir) { return }
    try {
        $path = Get-VersionCachePath -Key $Key
        $dir = Split-Path $path -Parent
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $obj = @{ SavedAt = (Get-Date).ToString('o'); Versions = @($Versions) }
        $obj | ConvertTo-Json -Depth 5 | Set-Content -Path $path -Encoding UTF8
    } catch { }
}

# 获取某工具可用版本列表（新→旧），返回 @(@{Version=展示号; Key=下载标识}, ...)
function Get-AvailableVersions {
    param([string]$Key)

    # 优先读本地缓存（24 小时内有效），避免频繁请求在线接口导致限流
    $cached = Read-VersionCache -Key $Key
    if ($cached) { return $cached }
    $list = @()
    try {
        switch ($Key) {
            'java' {
                # 主版本（含 LTS 8/11/17/21/25 和非 LTS）
                $info = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/info/available_releases"
                $majors = @($info.available_releases | Sort-Object -Descending)
                foreach ($m in $majors) {
                    $list += [pscustomobject]@{ Version = "$m"; Key = "$m" }
                }
                # 补丁版本：release_names 每页固定约 20 个，但支持 page 翻页，翻页拿全（最多 15 页≈300 个）
                $seen = @{}
                for ($page = 0; $page -lt 15; $page++) {
                    try {
                        $names = (Invoke-RestMethod -Uri "https://api.adoptium.net/v3/info/release_names?architecture=x64&image_type=jdk&os=windows&vendor=eclipse&release_type=ga&page=$page").releases
                        if (-not $names -or @($names).Count -eq 0) { break }
                        foreach ($n in $names) {
                            $v = ($n -replace '^jdk-', '') -replace '\+.*', ''
                            if ($v -match '^\d+$') { continue }   # 纯主版本号已在上面加过，跳过
                            if ($seen.ContainsKey($v)) { continue }
                            $seen[$v] = $true
                            $list += [pscustomobject]@{ Version = $v; Key = $n }
                        }
                    } catch { break }
                }
            }
            'python' {
                # 用 npmmirror 国内镜像的目录列表拿版本号（1 次请求，不依赖 GitHub）
                $dirs = Invoke-RestMethod -Uri "https://registry.npmmirror.com/-/binary/python/"
                $vers = @($dirs | Where-Object { $_.name -match '^\d+\.\d+\.\d+/$' } | ForEach-Object { $_.name.TrimEnd('/') })
                $vers = @($vers | Sort-Object { try { [version]$_ } catch { [version]'0.0.0' } } -Descending)
                foreach ($v in $vers) {
                    $list += [pscustomobject]@{ Version = $v; Key = $v }
                }
            }
            'node' {
                $idx = Invoke-RestMethod -Uri "https://nodejs.org/dist/index.json"
                foreach ($e in $idx) {
                    $list += [pscustomobject]@{ Version = ($e.version -replace '^v', ''); Key = $e.version }
                }
            }
            'c' {
                $rels = Get-GitHubReleases -Repo 'brechtsanders/winlibs_mingw' -MaxPages 3
                foreach ($r in $rels) {
                    if ($r.tag_name -match '^\d') { $list += [pscustomobject]@{ Version = $r.tag_name; Key = $r.tag_name } }
                }
            }
            'pnpm' {
                # 版本列表直接取 npm 上的 Windows 二进制包（npmmirror 国内源，不依赖 GitHub）：
                #   pnpm 12+  → @pnpm/exe.win32-x64（包内是 pnpm.exe）
                #   pnpm 6-11 → @pnpm/win-x64（包内是 pnpm.exe）
                # 这样列出来的每个版本都保证有对应的 Windows 二进制包
                $allVers = @()
                foreach ($pkgUrl in @('https://registry.npmmirror.com/@pnpm%2fexe.win32-x64', 'https://registry.npmmirror.com/@pnpm%2fwin-x64')) {
                    try {
                        $meta = Invoke-RestMethod -Uri $pkgUrl
                        $allVers += @($meta.versions.PSObject.Properties.Name | Where-Object {
                            $_ -match '^\d+\.\d+\.\d+$' -and ([int](($_ -split '\.')[0]) -ge 6)
                        })
                    } catch { }
                }
                $vers = @($allVers | Sort-Object -Unique | Sort-Object { try { [version]$_ } catch { [version]'0.0.0' } } -Descending)
                foreach ($v in $vers) {
                    $list += [pscustomobject]@{ Version = $v; Key = "v$v" }
                }
            }
            'net' {
                $idx = Invoke-RestMethod -Uri "https://dotnetcli.blob.core.windows.net/dotnet/release-metadata/releases-index.json"
                foreach ($e in $idx.'releases-index') {
                    $list += [pscustomobject]@{ Version = $e.'channel-version'; Key = $e.'channel-version' }
                }
            }
            'git' {
                # 用 npmmirror 的 git-for-windows 目录列表拿版本（1 次请求，不依赖 GitHub）
                $dirs = Invoke-RestMethod -Uri "https://registry.npmmirror.com/-/binary/git-for-windows/"
                $tags = @($dirs | Where-Object { $_.name -match '^v\d+\.\d+\.\d+\.windows\.\d+/$' } | ForEach-Object { $_.name.TrimEnd('/') })
                $tags = @($tags | Sort-Object { try { [version](($_ -replace '^v', '') -replace '\.windows\.', '.') } catch { [version]'0.0.0.0' } } -Descending)
                foreach ($t in $tags) {
                    $list += [pscustomobject]@{ Version = ($t -replace '^v', ''); Key = $t }
                }
            }
        }
    } catch {
        Write-Warn "获取 [$Key] 版本列表失败: $($_.Exception.Message)"
    }
    if ($list.Count -gt 0) {
        Write-VersionCache -Key $Key -Versions $list
        return $list
    }
    # 在线获取失败：用本地缓存兜底（即使已过期）
    $stale = Read-VersionCache -Key $Key -MaxAgeHours 999999
    if ($stale) {
        Write-Warn "在线获取 [$Key] 版本列表失败，已自动使用本地缓存的版本列表"
        return $stale
    }
    return $list
}

# 根据版本 Key 获取下载信息：返回 @{ Url; Mirrors; Checksum; FileName; Channel? }，找不到返回 $null
function Get-VersionDownload {
    param([string]$Key, [string]$VersionKey)
    try {
        switch ($Key) {
            'python' {
                $fn = "python-$VersionKey-amd64.exe"
                # 有些版本只有源码包（进入安全维护期后不再发 Windows 安装包，如 3.12.11+），
                # 这里用 HEAD 探测确认安装包真实存在，不存在就返回 $null（不给出死链接）
                if (-not (Test-UrlExists -Url "https://registry.npmmirror.com/-/binary/python/$VersionKey/$fn") -and
                    -not (Test-UrlExists -Url "https://www.python.org/ftp/python/$VersionKey/$fn")) {
                    return $null
                }
                return @{
                    Url = "https://www.python.org/ftp/python/$VersionKey/$fn"
                    Mirrors = @(
                        "https://mirrors.huaweicloud.com/python/$VersionKey/$fn",
                        "https://registry.npmmirror.com/-/binary/python/$VersionKey/$fn"
                    )
                    Checksum = ''; FileName = $fn
                }
            }
            'node' {
                $fn = "node-$VersionKey-win-x64.zip"
                $msiFn = "node-$VersionKey-x64.msi"
                $ck = Get-ChecksumFromFile -ChecksumUrl "https://nodejs.org/dist/$VersionKey/SHASUMS256.txt" -FileName $fn
                $msiCk = Get-ChecksumFromFile -ChecksumUrl "https://nodejs.org/dist/$VersionKey/SHASUMS256.txt" -FileName $msiFn
                return @{
                    Url = "https://nodejs.org/dist/$VersionKey/$fn"
                    Mirrors = @(
                        "https://registry.npmmirror.com/-/binary/node/$VersionKey/$fn",
                        "https://mirrors.huaweicloud.com/nodejs/$VersionKey/$fn",
                        "https://mirrors.cloud.tencent.com/nodejs-release/$VersionKey/$fn",
                        "https://mirrors.aliyun.com/nodejs-release/$VersionKey/$fn"
                    )
                    Checksum = $ck; FileName = $fn
                    MsiUrl = "https://nodejs.org/dist/$VersionKey/$msiFn"
                    MsiMirrors = @(
                        "https://registry.npmmirror.com/-/binary/node/$VersionKey/$msiFn",
                        "https://mirrors.huaweicloud.com/nodejs/$VersionKey/$msiFn",
                        "https://mirrors.cloud.tencent.com/nodejs-release/$VersionKey/$msiFn",
                        "https://mirrors.aliyun.com/nodejs-release/$VersionKey/$msiFn"
                    )
                    MsiChecksum = $msiCk; MsiName = $msiFn
                }
            }
            'java' {
                if ($VersionKey -match '^jdk-') {
                    # 补丁版本：release_name API
                    $enc = [uri]::EscapeDataString($VersionKey)
                    $rel = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/assets/release_name/eclipse/$enc`?architecture=x64&image_type=jdk&os=windows&vendor=eclipse"
                    $pkg = $rel.binaries | Where-Object { $_.package.name -like '*.zip' } | Select-Object -First 1
                    if (-not $pkg) { return $null }
                    $msi = $rel.binaries | Where-Object { $_.installer.name -like '*.msi' } | Select-Object -First 1
                    $major = ($VersionKey -replace '^jdk-', '') -replace '\..*', ''
                    $ver = ($VersionKey -replace '^jdk-', '') -replace '\+.*', ''
                    return @{
                        Url = $pkg.package.link
                        Mirrors = @("https://mirrors.tuna.tsinghua.edu.cn/Adoptium/$major/jdk/x64/windows/$($pkg.package.name)")
                        Checksum = $pkg.package.checksum; FileName = $pkg.package.name; Version = $ver
                        MsiUrl = if ($msi) { $msi.installer.link } else { '' }
                        MsiName = if ($msi) { $msi.installer.name } else { '' }
                        MsiChecksum = if ($msi) { $msi.installer.checksum } else { '' }
                    }
                } else {
                    # 主版本：assets/latest API（装该主版本最新补丁版）
                    $major = $VersionKey
                    $assets = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/assets/latest/$major/hotspot?architecture=x64&image_type=jdk&os=windows&vendor=eclipse"
                    $p = $assets | Where-Object { $_.binary.os -eq 'windows' -and $_.binary.architecture -eq 'x64' -and $_.binary.package.name -like '*.zip' } | Select-Object -First 1
                    if (-not $p) { return $null }
                    $m = $assets | Where-Object { $_.binary.os -eq 'windows' -and $_.binary.architecture -eq 'x64' -and $_.binary.installer.name -like '*.msi' } | Select-Object -First 1
                    $ver = ($p.version.openjdk_version -replace '\+.*', '') -replace '-.*', ''
                    return @{
                        Url = $p.binary.package.link
                        Mirrors = @("https://mirrors.tuna.tsinghua.edu.cn/Adoptium/$major/jdk/x64/windows/$($p.binary.package.name)")
                        Checksum = $p.binary.package.checksum; FileName = $p.binary.package.name; Version = $ver
                        MsiUrl = if ($m) { $m.binary.installer.link } else { '' }
                        MsiName = if ($m) { $m.binary.installer.name } else { '' }
                        MsiChecksum = if ($m) { $m.binary.installer.checksum } else { '' }
                    }
                }
            }
            'c' {
                $rels = Invoke-RestMethod -Headers $script:GitHubHeaders -Uri "https://api.github.com/repos/brechtsanders/winlibs_mingw/releases/tags/$VersionKey"
                $asset = $rels.assets | Where-Object { $_.name -match '^winlibs-x86_64-posix-seh-.*\.zip$' -and $_.name -notmatch 'llvm' } | Select-Object -First 1
                if (-not $asset) { $asset = $rels.assets | Where-Object { $_.name -match '^winlibs-x86_64-.*\.zip$' -and $_.name -notmatch 'llvm' } | Select-Object -First 1 }
                if (-not $asset) { return $null }
                $ck = Get-ChecksumFromFile -ChecksumUrl ($asset.browser_download_url + '.sha256') -FileName $asset.name
                return @{ Url = $asset.browser_download_url; Mirrors = @(); Checksum = $ck; FileName = $asset.name }
            }
            'pnpm' {
                # pnpm 的 Windows 原生二进制发布在 npm（npmmirror 有完整镜像），不再走 GitHub：
                #   pnpm 12+  → @pnpm/exe.win32-x64
                #   pnpm 6-11 → @pnpm/win-x64
                # 下载 tgz，解压出里面的 pnpm.exe
                $v = ($VersionKey -replace '^v', '')
                $maj = 0
                [void][int]::TryParse((($v -split '\.')[0]), [ref]$maj)
                if ($maj -ge 12) {
                    $url = "https://registry.npmmirror.com/@pnpm/exe.win32-x64/-/exe.win32-x64-$v.tgz"
                    $off = "https://registry.npmjs.org/@pnpm/exe.win32-x64/-/exe.win32-x64-$v.tgz"
                } else {
                    $url = "https://registry.npmmirror.com/@pnpm/win-x64/-/win-x64-$v.tgz"
                    $off = "https://registry.npmjs.org/@pnpm/win-x64/-/win-x64-$v.tgz"
                }
                if (-not (Test-UrlExists -Url $url)) { return $null }
                return @{
                    Url = $url
                    Mirrors = @($off)
                    Checksum = ''; FileName = "pnpm-$v.tgz"
                }
            }
            'net' {
                # .NET 用 dotnet-install.ps1 的 -Channel 指定版本
                return @{ Url = ''; Mirrors = @(); Checksum = ''; FileName = ''; Channel = $VersionKey }
            }
            'git' {
                # tag 形如 v2.56.1.windows.2 → 安装包名 Git-2.56.1.2-64-bit.exe
                $ver = ($VersionKey -replace '^v', '') -replace '\.windows\.', '.'
                $fn = "Git-$ver-64-bit.exe"
                return @{
                    Url = "https://github.com/git-for-windows/git/releases/download/$VersionKey/$fn"
                    Mirrors = @("https://registry.npmmirror.com/-/binary/git-for-windows/$VersionKey/$fn")
                    Checksum = ''; FileName = $fn
                }
            }
        }
    } catch { }
    return $null
}

# 交互式版本选择：列版本列表 + 模糊/精准搜索，返回具体 Key 或 'latest'
function Choose-Version {
    param([string]$Key, [string]$ToolName, [string]$DefaultVersion = '')
    Write-Step "获取 [$ToolName] 可用版本列表 ..."
    $versions = @(Get-AvailableVersions -Key $Key)
    if ($versions.Count -eq 0) {
        Write-Warn "未能获取版本列表，将使用最新版"
        return 'latest'
    }

    # 列前 50 个版本（每行 6 个，≤10 行）
    $shown = @($versions | Select-Object -First 50)
    Write-Log "可选版本（前 $($shown.Count) 个，从新到旧）:" -Color White
    for ($i = 0; $i -lt $shown.Count; $i += 6) {
        $end = [Math]::Min($i + 5, $shown.Count - 1)
        $chunk = @($shown[$i..$end] | ForEach-Object { $_.Version })
        Write-Host ("    " + ($chunk -join "  "))
    }
    if ($DefaultVersion) {
        Write-Host "    输入版本号（支持模糊：3.12 / 3. / 精准：3.12.4）；回车=默认 $DefaultVersion 系列，latest=装最新"
    } else {
        Write-Host "    输入版本号（支持模糊：3.12 / 3. / 精准：3.12.4），或 latest / 回车装最新"
    }

    while ($true) {
        $ans = Read-Host "    请输入版本"
        if ([string]::IsNullOrWhiteSpace($ans)) {
            # 回车：有默认系列就装该系列里「真正有安装包」的最新版，否则装最新
            if ($DefaultVersion) {
                $cands = @($versions | Where-Object { $_.Version -like "$DefaultVersion.*" } |
                    Sort-Object { try { [version]$_.Version } catch { [version]'0.0.0' } } -Descending)
                foreach ($c in $cands) {
                    if (Get-VersionDownload -Key $Key -VersionKey $c.Key) { return $c.Key }
                }
                Write-Warn "未找到 $DefaultVersion 系列的可下载版本，改用最新版"
            }
            return 'latest'
        }
        if ($ans -eq 'latest') { return 'latest' }
        $ans = $ans.Trim()

        # 1) 精准匹配（兼容 "17." → 主版本 17 这种末尾带点的输入）
        $exact = $versions | Where-Object { $_.Version -eq $ans -or ($ans -match '\.$' -and $_.Version -eq $ans.TrimEnd('.')) } | Select-Object -First 1
        if ($exact) {
            if (-not (Get-VersionDownload -Key $Key -VersionKey $exact.Key)) {
                Write-Warn "版本 $($exact.Version) 没有可用的 Windows 下载链接"
                continue
            }
            $ok = Read-Host "    找到版本 $($exact.Version)，确认安装？[Y/N]"
            if ($ok -match '^[Yy]') { return $exact.Key }
            continue
        }

        # 2) 模糊匹配（前缀）
        $matched = @($versions | Where-Object { $_.Version.StartsWith($ans) } | Select-Object -First 100)
        if ($matched.Count -gt 0) {
            if ($matched.Count -eq 1) {
                $one = $matched[0]
                if (-not (Get-VersionDownload -Key $Key -VersionKey $one.Key)) {
                    Write-Warn "版本 $($one.Version) 没有可用的 Windows 下载链接"
                    continue
                }
                $ok = Read-Host "    找到唯一版本 $($one.Version)，确认安装？[Y/N]"
                if ($ok -match '^[Yy]') { return $one.Key }
                continue
            }
            # 多个匹配：紧凑列出，让用户再输入具体版本号
            Write-Log "    [$ans] 匹配到以下 $($matched.Count) 个版本:" -Color White
            for ($i = 0; $i -lt $matched.Count; $i += 6) {
                $end = [Math]::Min($i + 5, $matched.Count - 1)
                $chunk = @($matched[$i..$end] | ForEach-Object { $_.Version })
                Write-Host ("        " + ($chunk -join "  "))
            }
            Write-Host "        请从上面输入具体版本号（回车=返回重输）"
            continue
        }

        # 3) 找不到
        Write-Warn "未找到匹配 [$ans] 的版本"
        $ans2 = Read-Host "    [N] 装最新版  [其他/回车] 返回重新输入版本"
        if ($ans2 -match '^[Nn]') { return 'latest' }
    }
}

# ---- Java ----
function Install-Java {
    param([string]$PackagePath, [string]$Version)
    $pkg = $PackagePath
    $isMsi = $false
    $isExe = $false
    if ($pkg) {
        Write-Step "使用手动安装包: $pkg"
        if ($pkg -like '*.msi') { $isMsi = $true }
        elseif ($pkg -like '*.exe') { $isExe = $true }
    } else {
        # 交互模式下询问安装方式（静默 zip vs 图形 msi）
        $useGui = $false
        if ($script:Interactive -and -not $script:DownloadOnly) {
            $guiChoice = Read-Choice "请选择 [Java (JDK)] 的安装方式:" @(
                '静默安装（下载 zip 解压，绿色免安装）',
                '图形界面安装（下载 msi，弹官方安装向导）'
            )
            $useGui = ($guiChoice -eq 2)
        }
        if ($useGui) {
            # 图形界面：下载 msi 并图形界面安装
            $msiUrl = ''; $msiName = ''; $msiChecksum = ''
            if ($Version -and $Version -ne 'latest') {
                $dl = Get-VersionDownload -Key 'java' -VersionKey $Version
                if (-not $dl -or -not $dl.MsiUrl) { throw "该 JDK 版本没有 msi 安装包，无法图形界面安装，请改用静默安装" }
                $msiUrl = $dl.MsiUrl; $msiName = $dl.MsiName; $msiChecksum = $dl.MsiChecksum
            } else {
                $rel = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/info/available_releases"
                $ltsMajor = ($rel.available_lts_releases | Sort-Object | Select-Object -Last 1)
                $assets = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/assets/latest/$ltsMajor/hotspot?architecture=x64&image_type=jdk&os=windows&vendor=eclipse"
                $m = $assets | Where-Object { $_.binary.installer.name -like '*.msi' } | Select-Object -First 1
                if (-not $m) { throw "最新 LTS 没有 msi 安装包，无法图形界面安装" }
                $msiUrl = $m.binary.installer.link; $msiName = $m.binary.installer.name; $msiChecksum = $m.binary.installer.checksum
            }
            $msiPkg = Join-Path $script:DownloadDir $msiName
            Invoke-FileDownload -Url $msiUrl -OutFile $msiPkg -Checksum $msiChecksum
            $javaBin = Invoke-GuiInstall -ToolName 'Java (JDK)' -ExeName 'java.exe' -DetectCommands @('java') -LaunchExe 'msiexec.exe' -LaunchArgs @('/i', $msiPkg) -RecommendedDir (Get-RecommendedDir 'java')
            $dest = if ($javaBin) { Split-Path $javaBin } else { $null }
            if ($dest) { $script:ManualDirs['java'] = $dest; Update-Manifest -Key 'java' -Version 'gui' -Path $dest -Method 'gui' }
            Write-Ok "Java 图形界面安装完成"
            return
        }
        if ($Version -and $Version -ne 'latest') {
            # 指定版本下载（文件名统一用 jdk-$ver.zip，保证后续解压目录名正确）
            $dl = Get-VersionDownload -Key 'java' -VersionKey $Version
            if (-not $dl) { throw "未找到 JDK 版本 $Version 的下载链接" }
            $ver = if ($dl.Version) { $dl.Version } else { ($Version -replace '^jdk-', '') -replace '\+.*', '' }
            $pkg = Join-Path $script:DownloadDir "jdk-$ver.zip"
            Invoke-FileDownload -Url $dl.Url -OutFile $pkg -Mirrors $dl.Mirrors -Checksum $dl.Checksum
        } else {
            Write-Step "获取 JDK 最新 LTS 版本信息 ..."
            $rel = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/info/available_releases"
        $ltsMajor = ($rel.available_lts_releases | Sort-Object | Select-Object -Last 1)
        Write-Step "最新 LTS 主版本: $ltsMajor"
        $assets = Invoke-RestMethod -Uri "https://api.adoptium.net/v3/assets/latest/$ltsMajor/hotspot?architecture=x64&image_type=jdk&os=windows&vendor=eclipse"
        $p = $assets | Where-Object { $_.binary.os -eq 'windows' -and $_.binary.architecture -eq 'x64' -and $_.binary.package.name -like '*.zip' } | Select-Object -First 1
        if (-not $p) { throw "未找到 JDK 下载包" }
        $ver = ($p.version.openjdk_version -replace '\+.*', '') -replace '-.*', ''
        $pkg = Join-Path $script:DownloadDir "jdk-$ver.zip"
        $jdkMirrors = @(
            "https://mirrors.tuna.tsinghua.edu.cn/Adoptium/$ltsMajor/jdk/x64/windows/$($p.binary.package.name)",
            "https://mirror.lzu.edu.cn/adoptium/$ltsMajor/jdk/x64/windows/$($p.binary.package.name)",
            "https://mirrors.sustech.edu.cn/Adoptium/$ltsMajor/jdk/x64/windows/$($p.binary.package.name)"
        )
        $downloaded = $false
        try {
            Invoke-FileDownload -Url $p.binary.package.link -OutFile $pkg -Mirrors $jdkMirrors -Checksum $p.binary.package.checksum
            $downloaded = $true
        } catch {
            Write-Warn "常规下载源失败，尝试阿里云镜像兜底 ..."
        }

        if (-not $downloaded) {
            $aliyun = Get-AliyunTemurin -Major $ltsMajor
            if ($aliyun) {
                Write-Log "阿里云镜像版本: $($aliyun.Version)（可能略低于官方最新版）" -Color Yellow
                try {
                    Invoke-FileDownload -Url $aliyun.Url -OutFile $pkg -Checksum $aliyun.Checksum
                    $downloaded = $true
                    $ver = $aliyun.Version   # 更新为阿里云实际版本，保证目录/manifest 正确
                } catch {
                    Write-Fail "阿里云镜像也下载失败: $($_.Exception.Message)"
                }
            } else {
                Write-Warn "未能在阿里云镜像找到对应版本"
            }
        }

        if (-not $downloaded) {
            throw "JDK 所有下载源均失败，请手动下载安装包后选择《手动选择本地安装包》"
        }
        }
    }

    if ($script:DownloadOnly) {
        Write-Ok "已下载 JDK 安装包（未安装）: $pkg"
        return
    }

    if ($isMsi) {
        if (Ask-ForGui 'Java (JDK)') {
            $javaBin = Invoke-GuiInstall -ToolName 'Java (JDK)' -ExeName 'java.exe' -DetectCommands @('java') -LaunchExe 'msiexec.exe' -LaunchArgs @('/i', $pkg) -RecommendedDir (Get-RecommendedDir 'java')
            if ($javaBin) { $dest = Split-Path $javaBin; $script:ManualDirs['java'] = $dest } else { $dest = $null }
            $ver = 'gui'
        } else {
            # MSI 静默安装，尽量指定 INSTALLDIR
            $ver = 'manual'
            $dest = Join-Path $script:EnvRoot ("java\jdk-$ver")
            Write-Step "静默安装 MSI 到: $dest"
            $p = Start-Process msiexec.exe -ArgumentList @('/i', "`"$pkg`"", '/qn', "INSTALLDIR=$dest", '/norestart') -Wait -PassThru
            if ($p.ExitCode -ne 0) { throw "JDK MSI 安装失败 (退出码 $($p.ExitCode))" }
            if (-not (Test-Path (Join-Path $dest 'bin\java.exe'))) {
                Write-Warn "MSI 未安装到指定目录，尝试在系统里查找实际路径 ..."
                $real = Detect-InstalledDir -Key 'java'
                if ($real) { $dest = $real; $script:ManualDirs['java'] = $dest }
            }
        }
    } elseif ($isExe) {
        if (Ask-ForGui 'Java (JDK)') {
            $javaBin = Invoke-GuiInstall -ToolName 'Java (JDK)' -ExeName 'java.exe' -DetectCommands @('java') -LaunchExe $pkg -RecommendedDir (Get-RecommendedDir 'java')
            if ($javaBin) { $dest = Split-Path $javaBin; $script:ManualDirs['java'] = $dest } else { $dest = $null }
            $ver = 'gui'
        } else {
            # exe 静默安装（如 Oracle JDK），通常装到默认目录，装完从系统检测实际路径
            Write-Step "静默运行 JDK exe 安装器（装到默认目录）..."
            $p = Start-Process -FilePath $pkg -ArgumentList '/s' -Wait -PassThru
            if ($p.ExitCode -ne 0) { throw "JDK exe 安装失败 (退出码 $($p.ExitCode))" }
            $sys = Get-SystemCommand @('java')
            if (-not $sys) { throw "exe 安装后未在系统检测到 java，请手动确认安装结果" }
            $dest = Split-Path (Split-Path $sys.Source)
            $ver = 'exe'
        }
    } else {
        $tmp = Join-Path $script:DownloadDir ("jdk_extract_" + [guid]::NewGuid().ToString('N'))
        Expand-ArchiveFile -Archive $pkg -Dest $tmp
        $inner = Get-ChildItem $tmp -Directory | Select-Object -First 1
        if ($PackagePath) {
            # 手动 zip 包：从文件名宽松提取版本号（兼容 jdk-25.0.5.1.zip / OpenJDK25U-..._25.0.5.1_2.zip 等）
            $fn = [System.IO.Path]::GetFileNameWithoutExtension($pkg)
            $ver = if ($fn -match '(\d+\.\d+\.\d+(?:\.\d+)?)') { $Matches[1] } else { 'custom' }
        }
        $dest = Join-Path $script:EnvRoot ("java\jdk-$ver")
        if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
        Move-Item $inner.FullName $dest
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
        if (-not (Test-Path (Join-Path $dest 'bin\java.exe'))) { throw "JDK 安装后未找到 java.exe" }
    }
    if ($dest) {
        Update-Manifest -Key 'java' -Version $ver -Path $dest -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })
        Write-Ok "JDK 安装完成: $dest"
    } else {
        Write-Warn "JDK 路径未检测到（用户已强制继续），请自行确保 PATH 配置正确"
    }
}

# ---- Python：安装路径由用户手动选择（弹框），默认建议 Environment\python ----
function Install-Python {
    param([string]$PackagePath, [string]$TargetDir, [string]$Version)

    $pkg = $PackagePath
    $ver = 'custom'
    if ($pkg) {
        Write-Step "使用手动安装包: $pkg"
        $fname = [System.IO.Path]::GetFileName($pkg)
        # 从文件名提取版本号（如 python-3.12.5-amd64.exe → 3.12.5）；提不到就用 'custom'
        if ($fname -match '(\d+\.\d+(?:\.\d+)?)') {
            $ver = $Matches[1]
        } else {
            $ver = 'custom'
        }
    } else {
        if ($Version -and $Version -ne 'latest') {
            # 指定具体版本（如 3.12.8）
            $dl = Get-VersionDownload -Key 'python' -VersionKey $Version
            if (-not $dl) { throw "未找到 Python 版本 $Version 的下载链接" }
            $pkg = Join-Path $script:DownloadDir $dl.FileName
            Invoke-FileDownload -Url $dl.Url -OutFile $pkg -Mirrors $dl.Mirrors -Checksum $dl.Checksum
            $ver = $Version
        } elseif ($Version -eq 'latest') {
            # 用户明确输入 latest：装最新稳定版（跳过只有源码包、没有 Windows 安装包的版本）
            Write-Step "获取 Python 最新可用版本 ..."
            $verList = @(Get-AvailableVersions -Key 'python')
            $cands = @($verList | Sort-Object { try { [version]$_.Version } catch { [version]'0.0.0' } } -Descending | ForEach-Object { $_.Version })
            $ver = Select-PythonInstallableVersion -Versions $cands
            if (-not $ver) { throw "未找到可用的 Python 版本（没有 Windows 安装包）" }
            $pkg = Join-Path $script:DownloadDir "python-$ver-amd64.exe"
            Invoke-FileDownload -Url "https://www.python.org/ftp/python/$ver/python-$ver-amd64.exe" -OutFile $pkg -Mirrors @(
                "https://mirrors.huaweicloud.com/python/$ver/python-$ver-amd64.exe",
                "https://registry.npmmirror.com/-/binary/python/$ver/python-$ver-amd64.exe"
            )
        } else {
            # 默认（未指定版本）：装 Python 默认系列（3.12）里最新的、确实有 Windows 安装包的版本
            Write-Step "获取 Python $($script:PythonDefaultVersion) 系列可用版本 ..."
            $verList = @(Get-AvailableVersions -Key 'python')
            $cands = @($verList | Where-Object { $_.Version -like "$($script:PythonDefaultVersion).*" } |
                Sort-Object { try { [version]$_.Version } catch { [version]'0.0.0' } } -Descending | ForEach-Object { $_.Version })
            $ver = Select-PythonInstallableVersion -Versions $cands
            if (-not $ver) { throw "未找到 Python $($script:PythonDefaultVersion) 系列的 Windows 安装包" }
            $pkg = Join-Path $script:DownloadDir "python-$ver-amd64.exe"
            Invoke-FileDownload -Url "https://www.python.org/ftp/python/$ver/python-$ver-amd64.exe" -OutFile $pkg -Mirrors @(
                "https://mirrors.huaweicloud.com/python/$ver/python-$ver-amd64.exe",
                "https://registry.npmmirror.com/-/binary/python/$ver/python-$ver-amd64.exe"
            )
        }
    }

    if ($script:DownloadOnly) {
        Write-Ok "已下载 Python 安装包（未安装）: $pkg"
        return
    }

    # 交互模式下，询问是否用图形界面手动安装（手动包/自动下载均支持）
    if ($script:Interactive) {
        $installChoice = Read-Choice "请选择 Python 的安装方式:" @(
            '静默安装（脚本自动装到建议目录）',
            '打开图形界面手动安装（可自定义路径）'
        )
        if ($installChoice -eq 2) {
            # 先看本机是否已经装过 Python：同版本已安装时，Python 安装器会进入「修改/修复/卸载」模式，
            # 不会出现 Customize installation，也就无法重新选安装目录。
            $existingPy = Detect-PythonDir
            if ($existingPy) {
                Write-Warn "检测到本机已经安装 Python: $existingPy"
                Write-Warn "同版本已安装时，Python 安装器只会进入「修改/修复」界面，无法重新选择安装目录。"
                $useExisting = Read-Host "    直接使用这个已安装的 Python（不再运行安装器）？[Y/n]"
                if ($useExisting -notmatch '^[Nn]') {
                    $script:ManualDirs['python'] = $existingPy
                    Update-Manifest -Key 'python' -Version $ver -Path $existingPy -Method 'detected'
                    $pipUrl = if ($script:Interactive) { Choose-PipMirror } else { $script:PipMirrors['阿里云'] }
                    Set-PipMirror -IndexUrl $pipUrl
                    Write-Ok "已使用现有 Python: $existingPy"
                    return
                }
                Write-Warn "要继续用安装器换目录，请先在「设置→应用」里卸载已装的 Python（或换一个版本号），否则安装器只会进入修改/修复模式。"
            }
            $pyDir = Invoke-GuiInstall -ToolName 'Python' -ExeName 'python.exe' -DetectCommands @('py', 'python', 'python3') -LaunchExe $pkg -RecommendedDir (Get-RecommendedDir 'python') -ExtraDetect { Detect-PythonDir }
            if ($pyDir) {
                $script:ManualDirs['python'] = $pyDir
                Update-Manifest -Key 'python' -Version $ver -Path $pyDir -Method 'gui'
                Write-Ok "Python 安装完成（图形界面手动安装）: $pyDir"
            } else {
                Write-Warn "Python 路径未检测到（用户已强制继续），请自行确保 PATH 配置正确"
            }
            $pipUrl = Choose-PipMirror
            Set-PipMirror -IndexUrl $pipUrl
            return
        }
    }

    # 目标目录：优先用参数；交互模式弹框让用户选，全自动模式直接用建议目录
    if (-not $TargetDir) {
        if ($ver -eq 'custom') {
            $suggest = Join-Path $script:EnvRoot 'python\PythonManual'
        } else {
            $suggest = Join-Path $script:EnvRoot ("python\Python" + ($ver -replace '\.', ''))
        }
        if ($script:Interactive) {
            $TargetDir = Select-Folder -Description "请选择 Python 的安装目录（建议保持默认）" -Initial $suggest
        } else {
            $TargetDir = $suggest
            Write-Step "全自动：使用默认安装目录 $TargetDir"
        }
    }
    if (-not $TargetDir) { throw "未选择 Python 安装目录，已取消" }
    if (-not (Test-Path $TargetDir)) { New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null }

    Write-Step "静默安装 Python 到: $TargetDir（安装约需 10~60 秒，过程会持续提示进度）"
    # 记录安装前已有的 msiexec 进程，用来判断「安装器是否仍在后台干活」
    $msiBefore = @(Get-Process msiexec -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    # TargetDir 加引号，避免路径含空格时被拆成多个参数
    $p = Start-Process -FilePath $pkg -ArgumentList @(
        '/quiet', 'InstallAllUsers=0', "TargetDir=`"$TargetDir`"",
        'Include_pip=1', 'Include_launcher=0', 'PrependPath=0', 'Include_test=0', 'Shortcuts=0'
    ) -PassThru

    # 等待安装结果（不阻塞、每秒检查）：
    # - 每 5 秒打印一次进度，绝不会像卡死
    # - 前 15 秒无条件等待（正常安装 15 秒内通常已出现 python.exe）
    # - 15 秒后：只有安装进程（msiexec / 引导程序）仍在运行时才继续等（最多到 180 秒）；
    #            若安装进程都没了、python.exe 还没出现 → 立即停止等待，走兜底检测/报错
    $installedOk = $false
    $installerExit = $null
    for ($i = 0; $i -lt 180; $i++) {
        if (Test-Path (Join-Path $TargetDir 'python.exe')) { $installedOk = $true; break }
        if ($null -eq $installerExit -and $p) {
            try {
                if ($p.HasExited) {
                    $installerExit = $p.ExitCode
                    Write-Log "    Python 安装器退出码: $installerExit"
                }
            } catch { }
        }
        $elapsed = $i + 1
        if (($elapsed % 5) -eq 0) {
            if ($elapsed -le 15) {
                Write-Log "    正在安装 Python ... 已等待 $elapsed 秒" -Color DarkGray
            } else {
                Write-Log "    安装程序仍在运行，继续等待 ... 已等待 $elapsed 秒" -Color DarkGray
            }
        }
        if ($elapsed -ge 15) {
            $newMsi = @(Get-Process msiexec -ErrorAction SilentlyContinue | Where-Object { $msiBefore -notcontains $_.Id })
            $bootAlive = $false
            if ($p) { try { if (-not $p.HasExited) { $bootAlive = $true } } catch { } }
            if ($newMsi.Count -eq 0 -and -not $bootAlive) { break }
        }
        Start-Sleep -Seconds 1
    }
    if (-not $installedOk) {
        # 没出现在目标目录：自动找实际安装位置（注册表 / 常见目录 / Environment\python 下）
        $detected = Detect-PythonDir
        if (-not $detected) {
            $pyRoot = Join-Path $script:EnvRoot 'python'
            $local = @(Get-ChildItem $pyRoot -Directory -ErrorAction SilentlyContinue |
                Where-Object { Test-Path (Join-Path $_.FullName 'python.exe') } |
                Sort-Object LastWriteTime -Descending)
            if ($local.Count -gt 0) { $detected = $local[0].FullName }
        }
        if ($detected -and (Test-Path (Join-Path $detected 'python.exe'))) {
            Write-Warn "未在目标目录找到 python.exe，但检测到 Python 实际安装位置: $detected，改用该目录"
            $TargetDir = $detected.TrimEnd('\')
            $installedOk = $true
        }
    }
    if (-not $installedOk) {
        if ($installerExit -ne $null -and $installerExit -ne 0) {
            throw "Python 安装失败（安装器退出码 $installerExit）"
        }
        throw "Python 安装后未找到 python.exe（安装器退出码: $(if ($null -ne $installerExit) { $installerExit } else { '未返回' })，目标目录 $TargetDir）。可改用图形界面安装；或查看 %TEMP% 下 Python 安装日志确认原因"
    }

    # 记录手动选择的目录，供环境变量配置使用
    $script:ManualDirs['python'] = $TargetDir
    Update-Manifest -Key 'python' -Version $ver -Path $TargetDir -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })

    # 配置 pip 国内镜像源（加快装库速度）
    $pipUrl = if ($script:Interactive) { Choose-PipMirror } else { $script:PipMirrors['阿里云'] }
    Set-PipMirror -IndexUrl $pipUrl

    Write-Ok "Python 安装完成: $TargetDir"
}

# ---- C/C++ (MinGW-w64) ----
function Install-Mingw {
    param([string]$PackagePath, [string]$Version)
    $pkg = $PackagePath
    if ($pkg) {
        Write-Step "使用手动安装包: $pkg"
        if ($pkg -like '*.7z') {
            $sevenz = Get-Command 7z.exe -ErrorAction SilentlyContinue
            if (-not $sevenz) { throw "手动包是 .7z 格式，需要先安装 7-Zip（或改用 .zip 格式的包）" }
        }
    } else {
        if ($Version -and $Version -ne 'latest') {
            $dl = Get-VersionDownload -Key 'c' -VersionKey $Version
            if (-not $dl) { throw "未找到 MinGW-w64 版本 $Version 的下载链接" }
            $pkg = Join-Path $script:DownloadDir $dl.FileName
            Invoke-FileDownload -Url $dl.Url -OutFile $pkg -Mirrors $dl.Mirrors -Checksum $dl.Checksum
        } else {
            Write-Step "获取 MinGW-w64 (WinLibs) 最新版本 ..."
            $rel = Invoke-RestMethod -Headers $script:GitHubHeaders -Uri "https://api.github.com/repos/brechtsanders/winlibs_mingw/releases/latest"
            $asset = $rel.assets | Where-Object { $_.name -match '^winlibs-x86_64-posix-seh-.*\.zip$' -and $_.name -notmatch 'llvm' } | Select-Object -First 1
            if (-not $asset) { $asset = $rel.assets | Where-Object { $_.name -match '^winlibs-x86_64-.*\.zip$' -and $_.name -notmatch 'llvm' } | Select-Object -First 1 }
            if (-not $asset) { throw "未找到 MinGW-w64 下载包" }
            $pkg = Join-Path $script:DownloadDir $asset.name
            $mingwChecksum = Get-ChecksumFromFile -ChecksumUrl ($asset.browser_download_url + '.sha256') -FileName $asset.name
            Invoke-FileDownload -Url $asset.browser_download_url -OutFile $pkg -Checksum $mingwChecksum
        }
    }

    if ($script:DownloadOnly) {
        Write-Ok "已下载 MinGW-w64 安装包（未安装）: $pkg"
        return
    }

    $tmp = Join-Path $script:DownloadDir ("mingw_extract_" + [guid]::NewGuid().ToString('N'))
    if ($pkg -like '*.7z') {
        Write-Step "解压(7-Zip): $pkg"
        & 7z.exe x $pkg "-o$tmp" -y | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "7z 解压失败" }
    } else {
        Expand-ArchiveFile -Archive $pkg -Dest $tmp
    }

    $mingwDir = Join-Path $tmp 'mingw64'
    if (-not (Test-Path $mingwDir)) {
        $found = Get-ChildItem $tmp -Recurse -Directory -Filter 'bin' -ErrorAction SilentlyContinue |
            Where-Object { Test-Path (Join-Path $_.FullName 'gcc.exe') } | Select-Object -First 1
        if (-not $found) { throw "解压后未找到 gcc.exe" }
        $mingwDir = Split-Path $found.FullName
    }

    $dest = Join-Path $script:EnvRoot 'c\mingw64'
    if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
    Move-Item $mingwDir $dest
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    if (-not (Test-Path (Join-Path $dest 'bin\gcc.exe'))) { throw "MinGW 安装后未找到 gcc.exe" }
    $mingwVer = if ($PackagePath) { '' } elseif ($Version -and $Version -ne 'latest') { $Version } else { $asset.name }
    Update-Manifest -Key 'c' -Version $mingwVer -Path $dest -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })
    Write-Ok "MinGW-w64 安装完成: $dest"
}

# ---- Node.js（自带 npm） ----
function Install-Node {
    param([string]$PackagePath, [string]$Version)
    $pkg = $PackagePath
    $isMsi = $false
    $isExe = $false
    if ($pkg) {
        Write-Step "使用手动安装包: $pkg"
        if ($pkg -like '*.msi') { $isMsi = $true }
        elseif ($pkg -like '*.exe') { $isExe = $true }
    } else {
        # 交互模式下询问安装方式（静默 zip vs 图形 msi）
        $useGui = $false
        if ($script:Interactive -and -not $script:DownloadOnly) {
            $guiChoice = Read-Choice "请选择 [Node.js] 的安装方式:" @(
                '静默安装（下载 zip 解压，绿色免安装）',
                '图形界面安装（下载 msi，弹官方安装向导）'
            )
            $useGui = ($guiChoice -eq 2)
        }
        if ($useGui) {
            $msiUrl = ''; $msiName = ''; $msiChecksum = ''; $msiVer = ''
            if ($Version -and $Version -ne 'latest') {
                $dl = Get-VersionDownload -Key 'node' -VersionKey $Version
                if (-not $dl -or -not $dl.MsiUrl) { throw "该 Node.js 版本没有 msi 安装包，请改用静默安装" }
                $msiUrl = $dl.MsiUrl; $msiName = $dl.MsiName; $msiChecksum = $dl.MsiChecksum; $msiVer = $Version
            } else {
                $idx = Invoke-RestMethod -Uri "https://nodejs.org/dist/index.json"
                $lts = $idx | Where-Object { $_.lts -ne $false } | Select-Object -First 1
                $msiVer = $lts.version
                $msiName = "node-$msiVer-x64.msi"
                $msiUrl = "https://nodejs.org/dist/$msiVer/$msiName"
                $msiChecksum = Get-ChecksumFromFile -ChecksumUrl "https://nodejs.org/dist/$msiVer/SHASUMS256.txt" -FileName $msiName
            }
            $msiPkg = Join-Path $script:DownloadDir $msiName
            Invoke-FileDownload -Url $msiUrl -OutFile $msiPkg -Mirrors @(
                "https://registry.npmmirror.com/-/binary/node/$msiVer/$msiName",
                "https://mirrors.huaweicloud.com/nodejs/$msiVer/$msiName",
                "https://mirrors.cloud.tencent.com/nodejs-release/$msiVer/$msiName",
                "https://mirrors.aliyun.com/nodejs-release/$msiVer/$msiName"
            ) -Checksum $msiChecksum
            $dest = Invoke-GuiInstall -ToolName 'Node.js' -ExeName 'node.exe' -DetectCommands @('node') -LaunchExe 'msiexec.exe' -LaunchArgs @('/i', $msiPkg) -RecommendedDir (Get-RecommendedDir 'node')
            if ($dest) { $script:ManualDirs['node'] = $dest; Update-Manifest -Key 'node' -Version '' -Path $dest -Method 'gui' }
            Write-Ok "Node.js 图形界面安装完成"
            return
        }
        if ($Version -and $Version -ne 'latest') {
            $dl = Get-VersionDownload -Key 'node' -VersionKey $Version
            if (-not $dl) { throw "未找到 Node.js 版本 $Version 的下载链接" }
            $pkg = Join-Path $script:DownloadDir $dl.FileName
            Invoke-FileDownload -Url $dl.Url -OutFile $pkg -Mirrors $dl.Mirrors -Checksum $dl.Checksum
            $ver = $Version
        } else {
            Write-Step "获取 Node.js 最新 LTS 版本 ..."
            $idx = Invoke-RestMethod -Uri "https://nodejs.org/dist/index.json"
            $lts = $idx | Where-Object { $_.lts -ne $false } | Select-Object -First 1
            if (-not $lts) { throw "未找到 Node.js LTS 版本" }
            $ver = $lts.version
            $pkg = Join-Path $script:DownloadDir "node-$ver-win-x64.zip"
            $nodeChecksum = Get-ChecksumFromFile -ChecksumUrl "https://nodejs.org/dist/$ver/SHASUMS256.txt" -FileName "node-$ver-win-x64.zip"
            Invoke-FileDownload -Url "https://nodejs.org/dist/$ver/node-$ver-win-x64.zip" -OutFile $pkg -Mirrors @(
                "https://registry.npmmirror.com/-/binary/node/$ver/node-$ver-win-x64.zip",
                "https://mirrors.huaweicloud.com/nodejs/$ver/node-$ver-win-x64.zip",
                "https://mirrors.cloud.tencent.com/nodejs-release/$ver/node-$ver-win-x64.zip",
                "https://mirrors.aliyun.com/nodejs-release/$ver/node-$ver-win-x64.zip"
            ) -Checksum $nodeChecksum
        }
    }

    if ($script:DownloadOnly) {
        Write-Ok "已下载 Node.js 安装包（未安装）: $pkg"
        return
    }

    if ($isMsi) {
        if (Ask-ForGui 'Node.js') {
            $dest = Invoke-GuiInstall -ToolName 'Node.js' -ExeName 'node.exe' -DetectCommands @('node') -LaunchExe 'msiexec.exe' -LaunchArgs @('/i', $pkg) -RecommendedDir (Get-RecommendedDir 'node')
            if ($dest) { $script:ManualDirs['node'] = $dest }
        } else {
            $dest = Join-Path $script:EnvRoot 'node\node-manual'
            Write-Step "静默安装 Node MSI 到: $dest"
            $p = Start-Process msiexec.exe -ArgumentList @('/i', "`"$pkg`"", '/qn', "INSTALLDIR=$dest", '/norestart') -Wait -PassThru
            if ($p.ExitCode -ne 0) { throw "Node MSI 安装失败 (退出码 $($p.ExitCode))" }
        }
    } elseif ($isExe) {
        if (Ask-ForGui 'Node.js') {
            $dest = Invoke-GuiInstall -ToolName 'Node.js' -ExeName 'node.exe' -DetectCommands @('node') -LaunchExe $pkg -RecommendedDir (Get-RecommendedDir 'node')
            if ($dest) { $script:ManualDirs['node'] = $dest }
        } else {
            # exe 静默安装（Node 官方通常无 exe，此处兼容第三方 exe 安装器）
            Write-Step "静默运行 Node exe 安装器（装到默认目录）..."
            $p = Start-Process -FilePath $pkg -ArgumentList '/S' -Wait -PassThru
            if ($p.ExitCode -ne 0) { throw "Node exe 安装失败 (退出码 $($p.ExitCode))" }
            $sys = Get-SystemCommand @('node')
            if (-not $sys) { throw "exe 安装后未在系统检测到 node，请手动确认安装结果" }
            $dest = Split-Path $sys.Source
        }
    } else {
        $tmp = Join-Path $script:DownloadDir ("node_extract_" + [guid]::NewGuid().ToString('N'))
        Expand-ArchiveFile -Archive $pkg -Dest $tmp
        $inner = Get-ChildItem $tmp -Directory | Select-Object -First 1
        $name = $inner.Name
        $dest = Join-Path $script:EnvRoot ("node\$name")
        if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
        Move-Item $inner.FullName $dest
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($dest) {
        if (-not (Test-Path (Join-Path $dest 'node.exe'))) { throw "Node.js 安装后未找到 node.exe" }
        $nodeVer = if ($PackagePath) { '' } else { $ver }
        Update-Manifest -Key 'node' -Version $nodeVer -Path $dest -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })
        Write-Ok "Node.js 安装完成: $dest"
        Write-Ok "npm 随 Node.js 一起安装（位于 node 目录内）"
    } else {
        Write-Warn "Node.js 路径未检测到（用户已强制继续），请自行确保 PATH 配置正确"
    }
}

# ---- pnpm ----
function Install-Pnpm {
    param([string]$PackagePath, [string]$Version)
    $pkg = $PackagePath
    $pnpmVer = ''
    if ($pkg) {
        Write-Step "使用手动安装包: $pkg"
    } else {
        if ($Version -and $Version -ne 'latest') {
            $pnpmVer = ($Version -replace '^v', '')
        } else {
            Write-Step "获取 pnpm 最新版本 ..."
            # 版本号从 npmmirror 的 npm registry 拿（国内源，不依赖 GitHub）
            $pnpmVer = ''
            try {
                $meta = Invoke-RestMethod -Uri "https://registry.npmmirror.com/pnpm/latest"
                if ($meta.version) { $pnpmVer = "$($meta.version)" }
            } catch { }
            if (-not $pnpmVer) {
                $first = @(Get-AvailableVersions -Key 'pnpm') | Select-Object -First 1
                if ($first) { $pnpmVer = $first.Version }
            }
            if (-not $pnpmVer) { throw "未获取到 pnpm 最新版本号" }
        }
        $dl = Get-VersionDownload -Key 'pnpm' -VersionKey "v$pnpmVer"
        if (-not $dl) {
            # 兜底：取版本列表里第一个有可用二进制包的版本
            $first = @(Get-AvailableVersions -Key 'pnpm') | Select-Object -First 1
            if ($first) {
                $pnpmVer = $first.Version
                $dl = Get-VersionDownload -Key 'pnpm' -VersionKey $first.Key
            }
        }
        if (-not $dl) { throw "未找到 pnpm $pnpmVer 的下载链接" }
        $pkg = Join-Path $script:DownloadDir $dl.FileName
        Invoke-FileDownload -Url $dl.Url -OutFile $pkg -Mirrors $dl.Mirrors
    }

    if ($script:DownloadOnly) {
        Write-Ok "已下载 pnpm 安装包（未安装）: $pkg"
        return
    }

    $destDir = Join-Path $script:EnvRoot 'pnpm'
    Get-ChildItem $destDir -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
    if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }

    if ($pkg -like '*.exe') {
        # 老版本/手动选包：单文件 exe，直接复制，无需解压
        Copy-Item $pkg (Join-Path $destDir 'pnpm.exe') -Force
    } elseif ($pkg -like '*.zip') {
        # 手动选包：zip 压缩包（pnpm.exe 或 pnpm.cmd）
        $tmp = Join-Path $script:DownloadDir ("pnpm_extract_" + [guid]::NewGuid().ToString('N'))
        Expand-ArchiveFile -Archive $pkg -Dest $tmp
        $found = Get-ChildItem $tmp -Recurse -File -Include 'pnpm.exe', 'pnpm.cmd' -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $found) { throw "pnpm 包中未找到 pnpm.exe / pnpm.cmd" }
        Copy-Item $found.FullName (Join-Path $destDir $found.Name) -Force
        # 若是 npm 包结构（cmd 需要 bin 目录），整包一起拷过去
        if ($found.Name -eq 'pnpm.cmd' -and (Test-Path (Join-Path $found.DirectoryName 'bin'))) {
            Copy-Item (Join-Path $found.DirectoryName '*') $destDir -Recurse -Force
        }
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    } else {
        # npm 包 tgz（@pnpm/exe.win32-x64 或 @pnpm/win-x64）：解压出其中的 pnpm.exe
        $tmp = Join-Path $script:DownloadDir ("pnpm_extract_" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $tmp -Force | Out-Null
        $tarExe = Join-Path $env:SystemRoot 'System32\tar.exe'
        if (-not (Test-Path $tarExe)) { $tarExe = (Get-Command tar.exe -ErrorAction SilentlyContinue).Source }
        if (-not $tarExe) { throw "系统缺少 tar.exe（需要 Windows 10 1803 及以上）无法解压 pnpm 的 tgz 包" }
        & $tarExe -xzf $pkg -C $tmp
        if ($LASTEXITCODE -ne 0) { throw "解压 pnpm 包失败（tar 退出码 $LASTEXITCODE）" }
        $found = Get-ChildItem $tmp -Recurse -File -Include 'pnpm.exe', 'pnpm.cmd' -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $found) { throw "pnpm 包中未找到 pnpm.exe" }
        if ($found.Name -eq 'pnpm.exe') {
            Copy-Item $found.FullName (Join-Path $destDir 'pnpm.exe') -Force
        } else {
            # 老式 npm 包（纯 JS）：整包拷过去，保留 bin 目录相对结构
            Copy-Item (Join-Path $found.DirectoryName '*') $destDir -Recurse -Force
        }
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
    $pnpmCmd = Join-Path $destDir 'pnpm.cmd'
    $pnpmExe = Join-Path $destDir 'pnpm.exe'
    if (-not (Test-Path $pnpmCmd) -and -not (Test-Path $pnpmExe)) { throw "pnpm 安装后未找到 pnpm.cmd / pnpm.exe" }
    if (-not $pnpmVer) { $pnpmVer = '' }
    Update-Manifest -Key 'pnpm' -Version $pnpmVer -Path $destDir -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })
    # 配置 pnpm（以及 npm）使用国内镜像源，装库更快
    Set-NpmRegistry
    Write-Ok "pnpm 安装完成: $(if (Test-Path $pnpmExe) { $pnpmExe } else { $pnpmCmd })"
}

# ---- .NET SDK ----
function Install-Dotnet {
    param([string]$PackagePath, [string]$Version)
    $dest = Join-Path $script:EnvRoot 'net'
    $pkg = $PackagePath
    if ($pkg) {
        if (Ask-ForGui '.NET SDK') {
            $dest = Invoke-GuiInstall -ToolName '.NET SDK' -ExeName 'dotnet.exe' -DetectCommands @('dotnet') -LaunchExe $pkg -RecommendedDir (Get-RecommendedDir 'net')
            if ($dest) { $script:ManualDirs['net'] = $dest }
        } else {
            Write-Step "使用手动安装包: $pkg"
            Write-Step "静默安装 .NET SDK ..."
            $p = Start-Process -FilePath $pkg -ArgumentList @('/install', '/quiet', '/norestart') -Wait -PassThru
            if ($p.ExitCode -ne 0) { throw ".NET 安装失败 (退出码 $($p.ExitCode))" }
            # 官方 exe 安装器默认装到 Program Files\dotnet，兜底更新实际路径
            $real = Detect-InstalledDir -Key 'net'
            if ($real) { $dest = $real.TrimEnd('\'); $script:ManualDirs['net'] = $dest }
        }
    } else {
        Write-Step "下载 .NET 官方安装脚本 ..."
        $installer = Join-Path $script:DownloadDir 'dotnet-install.ps1'
        Invoke-WebRequest -Uri "https://dot.net/v1/dotnet-install.ps1" -OutFile $installer -UseBasicParsing
        # .NET 没有独立的离线安装包，只能靠该脚本在线安装；
        # 因此在「只下载」模式下也直接在线装好（脚本同时已缓存到 downloads）
        if ($Version -and $Version -ne 'latest') {
            Write-Step "安装 .NET SDK 版本 $Version 到: $dest"
            & $installer -Channel $Version -InstallDir $dest -NoPath
            if (-not (Test-Path (Join-Path $dest 'dotnet.exe'))) {
                Write-Warn "默认源安装失败或未生成文件，改用国内镜像源(世纪互联 Azure China)重试 ..."
                & $installer -Channel $Version -InstallDir $dest -NoPath -AzureFeed "https://dotnetcli.azure.cn/dotnet"
            }
        } else {
            Write-Step "安装 .NET SDK (最新 LTS) 到: $dest"
            & $installer -Channel 'LTS' -InstallDir $dest -NoPath
            if (-not (Test-Path (Join-Path $dest 'dotnet.exe'))) {
                Write-Warn "默认源安装失败或未生成文件，改用国内镜像源(世纪互联 Azure China)重试 ..."
                & $installer -Channel 'LTS' -InstallDir $dest -NoPath -AzureFeed "https://dotnetcli.azure.cn/dotnet"
            }
        }
    }
    if ($dest) {
        if (-not (Test-Path (Join-Path $dest 'dotnet.exe'))) { throw ".NET 安装后未找到 dotnet.exe" }
        $dotnetVer = ''
        try { $dotnetVer = (& (Join-Path $dest 'dotnet.exe') '--version' 2>&1 | Out-String).Trim() } catch { }
        Update-Manifest -Key 'net' -Version $dotnetVer -Path $dest -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })
        # 只下载模式下 .NET 已在线装好，直接配环境变量（其它工具只下载不装，.NET 是特例）
        if ($script:DownloadOnly) {
            Set-EnvValue 'DOTNET_ROOT' $dest
            Add-PathEntry $dest
        }
        Write-Ok ".NET SDK 安装完成: $dest"
    } else {
        Write-Warn ".NET SDK 路径未检测到（用户已强制继续），请自行确保 PATH 配置正确"
    }
}

# ---- Git ----
function Install-Git {
    param([string]$PackagePath, [string]$Version)
    $pkg = $PackagePath
    $ver = ''
    if ($pkg) {
        Write-Step "使用手动安装包: $pkg"
        $ver = 'manual'
    } else {
        if ($Version -and $Version -ne 'latest') {
            $ver = $Version
        } else {
            Write-Step "获取 Git 最新版本 ..."
            $tags = @(Get-AvailableVersions -Key 'git')
            if ($tags.Count -eq 0) { throw "未找到 Git 版本信息" }
            $ver = $tags[0].Key
        }
        $dl = Get-VersionDownload -Key 'git' -VersionKey $ver
        if (-not $dl) { throw "未找到 Git 版本 $ver 的下载链接" }
        $pkg = Join-Path $script:DownloadDir $dl.FileName
        Invoke-FileDownload -Url $dl.Url -OutFile $pkg -Mirrors $dl.Mirrors -Checksum $dl.Checksum
    }

    if ($script:DownloadOnly) {
        Write-Ok "已下载 Git 安装包（未安装）: $pkg"
        return
    }

    $dest = Join-Path $script:EnvRoot 'git'
    Write-Step "静默安装 Git 到: $dest"
    $p = Start-Process -FilePath $pkg -ArgumentList @('/VERYSILENT', '/NORESTART', '/SUPPRESSMSGBOXES', "/DIR=`"$dest`"") -Wait -PassThru
    if ($p.ExitCode -ne 0) { throw "Git 安装失败 (退出码 $($p.ExitCode))" }

    # 检测实际安装位置（/DIR 未生效时可能装到默认目录）
    $gitExe = Join-Path $dest 'cmd\git.exe'
    if (-not (Test-Path $gitExe)) {
        $real = Detect-InstalledDir -Key 'git'
        if ($real) { $dest = $real.TrimEnd('\') } else { Write-Warn "Git 安装后未在 $dest 找到 cmd\git.exe" }
    }
    if (Test-Path (Join-Path $dest 'cmd\git.exe')) {
        $script:ManualDirs['git'] = $dest
        Update-Manifest -Key 'git' -Version $ver -Path $dest -Method $(if ($PackagePath) { 'manual-package' } else { 'auto' })
        Add-PathEntry (Join-Path $dest 'cmd')
    }
    Write-Ok "Git 安装完成: $dest"
}

# 强制重装前清理本地目录
function Clear-ToolLocal {
    param([string]$Key)
    $root = $script:EnvRoot
    switch ($Key) {
        'java'   { Get-ChildItem (Join-Path $root 'java') -Directory -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force }
        'python' { Get-ChildItem (Join-Path $root 'python') -Directory -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force }
        'c'      { $d = Join-Path $root 'c\mingw64'; if (Test-Path $d) { Remove-Item $d -Recurse -Force } }
        'node'   { Get-ChildItem (Join-Path $root 'node') -Directory -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force }
        'pnpm'   { Get-ChildItem (Join-Path $root 'pnpm') -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force }
        'net'    { Get-ChildItem (Join-Path $root 'net') -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force }
        'git'    { $d = Join-Path $root 'git'; if (Test-Path $d) { Remove-Item $d -Recurse -Force } }
    }
    if ($script:ManualDirs.ContainsKey($Key)) { $script:ManualDirs.Remove($Key) }
}

# 取某个工具的「根目录」：优先手动指定，其次扫描 Environment
function Get-ToolDir {
    param([string]$Key)
    if ($script:ManualDirs.ContainsKey($Key)) { return $script:ManualDirs[$Key] }
    $root = $script:EnvRoot
    switch ($Key) {
        'java'   { $d = @(Get-ChildItem (Join-Path $root 'java') -Directory -ErrorAction SilentlyContinue | Where-Object { Test-Path (Join-Path $_.FullName 'bin\java.exe') } | Sort-Object Name -Descending); if ($d.Count) { return $d[0].FullName } }
        'python' { $d = @(Get-ChildItem (Join-Path $root 'python') -Directory -ErrorAction SilentlyContinue | Where-Object { Test-Path (Join-Path $_.FullName 'python.exe') } | Sort-Object Name -Descending); if ($d.Count) { return $d[0].FullName } }
        'c'      { $g = Join-Path $root 'c\mingw64'; if (Test-Path (Join-Path $g 'bin\gcc.exe')) { return $g } }
        'node'   { $d = @(Get-ChildItem (Join-Path $root 'node') -Directory -ErrorAction SilentlyContinue | Where-Object { Test-Path (Join-Path $_.FullName 'node.exe') } | Sort-Object Name -Descending); if ($d.Count) { return $d[0].FullName } }
        'pnpm'   { $p = Join-Path $root 'pnpm'; if ((Test-Path (Join-Path $p 'pnpm.exe')) -or (Test-Path (Join-Path $p 'pnpm.cmd'))) { return $p } }
        'net'    { $n = Join-Path $root 'net'; if (Test-Path (Join-Path $n 'dotnet.exe')) { return $n } }
        'git'    { $g = Join-Path $root 'git'; if ((Test-Path (Join-Path $g 'cmd\git.exe')) -or (Test-Path (Join-Path $g 'bin\git.exe'))) { return $g } }
    }
    return $null
}

# ---------------------------------------------------------------------------
# 4.5 一键安装 Python 常用库（pip 走国内镜像，逐包安装、失败隔离）
# ---------------------------------------------------------------------------
function Install-PythonLibs {
    param([string[]]$Groups = @())
    # 0) 先修复可能被旧版本写坏的 pip.ini（带 BOM 会导致 pip 所有命令报错）
    Repair-PipConfig
    # 0.5) 对 5 个 PyPI 国内镜像测速排序：先用最快的；后面某个库下载过慢/失败会自动换下一个镜像
    $rankedMirrors = @(Get-SortedPipMirrors)
    $mirrorUrls = @($rankedMirrors | ForEach-Object { $_.Url })
    if ($mirrorUrls.Count -eq 0) { $mirrorUrls = @($script:PipMirrors['阿里云']) }
    $script:PipLibMirror = $mirrorUrls[0]
    Set-PipMirror -IndexUrl $script:PipLibMirror   # 同步写回 pip.ini，之后手动 pip install 也走快源
    # 1) 定位 python 可执行文件
    $python = $null
    $st = Resolve-ToolStatus -Key 'python'
    if ($st.Status -eq 'Local' -and $st.LocalPath) {
        $p = Join-Path $st.LocalPath 'python.exe'
        if (Test-Path $p) { $python = $p }
    }
    if (-not $python) {
        $cmd = Get-Command python -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source -and $cmd.Source -notmatch 'WindowsApps') { $python = $cmd.Source }
    }
    if (-not $python) {
        $cmd = Get-Command py -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source) { $python = $cmd.Source }
    }
    if (-not $python) {
        Write-Warn "未检测到 Python。请先用菜单 [2]/[3] 安装 Python，再运行本模式装库。"
        return
    }
    Write-Ok "检测到 Python: $python"

    # 2) 组装全部包（去重）
    $allPkgs = @()
    foreach ($g in $script:PipLibGroups.Keys) {
        foreach ($p in $script:PipLibGroups[$g]) {
            if ($p -notin $allPkgs) { $allPkgs += $p }
        }
    }

    # 3) 选择安装范围
    $targets = @()
    if ($Groups -and $Groups.Count -gt 0) {
        # 指定了分组（Config 模式）：非交互，直接按分组装
        foreach ($gn in $Groups) {
            if ($script:PipLibGroups.Contains($gn)) {
                foreach ($p in $script:PipLibGroups[$gn]) { if ($p -notin $targets) { $targets += $p } }
            }
        }
        if ($targets.Count -eq 0) { Write-Warn "配置的 PipLibGroups 没有匹配到任何类别: $($Groups -join ', ')"; return }
    } elseif ($script:Interactive) {
        Write-Log ""
        Write-Log "===== 一键安装 Python 常用库（共 $($allPkgs.Count) 个）=====" -Color Magenta
        Write-Log "可选范围:" -Color White
        Write-Host "    [1] 全部安装（含 torch/tensorflow/PySide6 等大户，体积数 GB、耗时较长）"
        Write-Host "    [2] 轻量版（跳过 torch/tensorflow/PySide6 三大户）"
        Write-Host "    [3] 按类别选择（列出各类别，可多选）"
        Write-Host "    [0] 取消"
        while ($true) {
            $ans = Read-Host "    请输入序号"
            if ($ans -eq '0') { Write-Log "已取消。" -Color Yellow; return }
            if ($ans -eq '1') { $targets = @($allPkgs); break }
            if ($ans -eq '2') { $targets = @($allPkgs | Where-Object { $_ -notin @('torch', 'tensorflow', 'PySide6') }); break }
            if ($ans -eq '3') {
                $names = @($script:PipLibGroups.Keys)
                for ($i = 0; $i -lt $names.Count; $i++) {
                    Write-Host "    [$($i + 1)] $($names[$i])  ($(@($script:PipLibGroups[$names[$i]]).Count) 个)"
                }
                $sel = Read-Host "    请输入类别序号，多个用逗号分隔（如 1,3,5），直接回车=全部"
                if ([string]::IsNullOrWhiteSpace($sel)) { $targets = @($allPkgs); break }
                $picked = @($sel -split '[,，、\s]+' | Where-Object { $_ } | ForEach-Object {
                    $n = 0
                    if ([int]::TryParse($_, [ref]$n) -and $n -ge 1 -and $n -le $names.Count) { $names[$n - 1] }
                } | Where-Object { $_ } | Select-Object -Unique)
                if ($picked.Count -gt 0) {
                    $targets = @()
                    foreach ($gn in $picked) { foreach ($p in $script:PipLibGroups[$gn]) { if ($p -notin $targets) { $targets += $p } } }
                    break
                }
                Write-Warn "输入无效，请重新输入"
                continue
            }
            Write-Warn "输入无效，请输入 0-3"
        }
    } else {
        $targets = @($allPkgs)
    }

    if ($targets.Count -eq 0) { Write-Warn "未选择任何库，已跳过。"; return }

    # 4) 先检测已安装的库，跳过重复安装
    Write-Log ""
    Write-Step "检测已安装的库 ..."
    $installed = @{}
    try {
        $pipList = (& $python -m pip list --format=json 2>$null | Out-String).Trim()
        if ($pipList) {
            $items = $pipList | ConvertFrom-Json
            foreach ($it in @($items)) { if ($it.name) { $installed[$it.name.ToLower()] = $true } }
        }
    } catch { }

    $toInstall = @()
    $alreadyInstalled = @()
    foreach ($pkg in $targets) {
        if ($installed.ContainsKey($pkg.ToLower())) { $alreadyInstalled += $pkg }
        else { $toInstall += $pkg }
    }
    if ($alreadyInstalled.Count -gt 0) {
        Write-Ok "已安装（跳过 $($alreadyInstalled.Count) 个）: $($alreadyInstalled -join ', ')"
    }
    if ($toInstall.Count -eq 0) {
        Write-Ok "所选库全部已安装，无需操作！"
        return
    }

    # 5) 逐包安装（保留 pip 下载进度显示）
    Write-Log ""
    Write-Log "开始安装 $($toInstall.Count) 个库（走国内镜像 $($script:PipLibMirror)）..." -Color Yellow
    $okList = @()
    $failList = @()
    $total = $toInstall.Count
    $i = 0
    foreach ($pkg in $toInstall) {
        $i++
        $big = if ($pkg -in $script:PipLibBigPkgs) { "（较大，下载可能较慢，请耐心等待）" } else { "" }
        Write-Log ""
        Write-Log "[$i/$total] 安装 $pkg$big" -Color Cyan
        $res = @{ Ok = $false; Mirror = ''; Error = '' }
        try {
            $res = Invoke-PipInstallWithFallback -Python $python -Package $pkg -Mirrors $mirrorUrls
        } catch {
            Write-Fail "  pip 调用异常: $($_.Exception.Message)"
        }
        if ($res.Ok) {
            # 如果这个库是靠切换镜像才装成功的，后面就优先用这个镜像
            if ($res.Mirror -and $res.Mirror -ne $mirrorUrls[0]) {
                $mirrorUrls = @($res.Mirror) + @($mirrorUrls | Where-Object { $_ -ne $res.Mirror })
                $script:PipLibMirror = $res.Mirror
                Set-PipMirror -IndexUrl $res.Mirror
                Write-Log "  后续库将优先使用镜像: $($res.Mirror)" -Color Yellow
            }
            $okList += $pkg
            Write-Ok "[$i/$total] $pkg 安装成功"
        } else {
            $failList += $pkg
            Write-Fail "[$i/$total] $pkg 安装失败（所有镜像均过慢或失败）"
        }
    }

    # 6) 汇总
    Write-Log ""
    Write-Log "==============================================================" -Color Magenta
    Write-Log "  全部库安装完成" -Color Magenta
    Write-Log "==============================================================" -Color Magenta
    Write-Ok "本次安装成功: $($okList.Count) 个"
    if ($alreadyInstalled.Count -gt 0) { Write-Ok "原本已装（跳过）: $($alreadyInstalled.Count) 个" }
    if ($failList.Count -gt 0) {
        Write-Fail "安装失败: $($failList.Count) 个 -> $($failList -join ', ')"
        Write-Log "提示：失败的可重跑本模式（已装成功的会自动跳过），或单独执行 pip install <包名>。" -Color Yellow
    } else {
        Write-Ok "所有库均已成功安装，无失败！"
    }
}

# ---------------------------------------------------------------------------
# 5. 环境变量统一配置（幂等，已配好跳过）
# ---------------------------------------------------------------------------
function Configure-AllEnvVars {
    $root = $script:EnvRoot

    # Java: JAVA_HOME + bin
    $javaDir = Get-ToolDir 'java'
    if ($javaDir) {
        Set-EnvValue 'JAVA_HOME' $javaDir
        Add-PathEntry (Join-Path $javaDir 'bin')
    } elseif (-not (Get-ExistingEnvValue 'JAVA_HOME')) {
        # 系统里已有 java 但没配 JAVA_HOME，从命令路径推导补配
        $sys = Get-SystemCommand @('java')
        if ($sys) {
            $javaHome = Split-Path (Split-Path $sys.Source)
            Set-EnvValue 'JAVA_HOME' $javaHome
        }
    }

    # Python: 主目录 + Scripts
    $pyDir = Get-ToolDir 'python'
    if ($pyDir) {
        Add-PathEntry $pyDir
        $scripts = Join-Path $pyDir 'Scripts'
        if (Test-Path $scripts) { Add-PathEntry $scripts }
    }

    # C/C++: bin
    $cDir = Get-ToolDir 'c'
    if ($cDir) { Add-PathEntry (Join-Path $cDir 'bin') }

    # Node.js(含 npm)
    $nodeDir = Get-ToolDir 'node'
    if ($nodeDir) { Add-PathEntry $nodeDir }

    # pnpm
    $pnpmDir = Get-ToolDir 'pnpm'
    if ($pnpmDir) { Add-PathEntry $pnpmDir }

    # .NET: DOTNET_ROOT + 目录
    $netDir = Get-ToolDir 'net'
    if ($netDir) {
        Set-EnvValue 'DOTNET_ROOT' $netDir
        Add-PathEntry $netDir
    }

    # Git: cmd 目录
    $gitDir = Get-ToolDir 'git'
    if ($gitDir) {
        $gitCmd = Join-Path $gitDir 'cmd'
        if (Test-Path $gitCmd) { Add-PathEntry $gitCmd } else { Add-PathEntry $gitDir }
    }
}

# ---------------------------------------------------------------------------
# 5.5 安装清单与卸载
# ---------------------------------------------------------------------------

# 更新安装清单（记录每个工具的版本、路径、安装方式、时间）
function Update-Manifest {
    param([string]$Key, [string]$Version, [string]$Path, [string]$Method)
    $manifest = @{}
    if ($script:ManifestFile -and (Test-Path $script:ManifestFile)) {
        try {
            $obj = Get-Content $script:ManifestFile -Raw | ConvertFrom-Json
            foreach ($p in $obj.PSObject.Properties) { $manifest[$p.Name] = $p.Value }
        } catch { }
    }
    $manifest[$Key] = [pscustomobject]@{
        Version = $Version
        Path    = $Path
        Method  = $Method
        Time    = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    }
    if ($script:ManifestFile) {
        $manifest | ConvertTo-Json -Depth 4 | Set-Content -Path $script:ManifestFile -Encoding UTF8
    }
}

# 从 PATH（用户级+系统级）移除指定目录
function Remove-PathEntry {
    param([string]$Entry)
    $entryNorm = $Entry.TrimEnd('\')
    foreach ($scope in @('Machine', 'User')) {
        $cur = [Environment]::GetEnvironmentVariable('Path', $scope)
        if (-not $cur) { continue }
        $parts = @($cur -split ';' | Where-Object { $_ -and ($_.Trim().TrimEnd('\') -ine $entryNorm) })
        $new = $parts -join ';'
        if ($new -ne $cur) {
            [Environment]::SetEnvironmentVariable('Path', $new, $scope)
            Write-Ok "已从 PATH($scope) 移除 $entryNorm"
        }
    }
}

# 删除环境变量（仅删除指向 Environment 根目录的，避免误删用户手动配置的）
function Remove-EnvValue {
    param([string]$Name)
    foreach ($scope in @('Machine', 'User')) {
        $cur = [Environment]::GetEnvironmentVariable($Name, $scope)
        if (-not $cur) { continue }
        # 只在两种情况下删：值指向 Environment 根目录下，或该目录已经不存在（如卸载/删目录后留下的无效变量）
        $underRoot = $cur.TrimEnd('\').StartsWith($script:EnvRoot.TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase)
        $notExist  = -not (Test-Path $cur)
        if ($underRoot -or $notExist) {
            [Environment]::SetEnvironmentVariable($Name, $null, $scope)
            Write-Ok "已删除环境变量 $Name($scope) = $cur"
        }
    }
}

# 从 PATH（用户级+系统级）移除指定目录本身及其子目录的条目
function Remove-PathEntriesUnder {
    param([string]$Dir)
    if (-not $Dir) { return }
    $d = $Dir.TrimEnd('\')
    $dPrefix = $d + '\'
    foreach ($scope in @('Machine', 'User')) {
        $cur = [Environment]::GetEnvironmentVariable('Path', $scope)
        if (-not $cur) { continue }
        $kept = @()
        foreach ($seg in ($cur -split ';')) {
            if (-not $seg) { continue }
            $s = $seg.Trim().Trim('"').TrimEnd('\')
            if (($s -ieq $d) -or $s.StartsWith($dPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            $kept += $seg
        }
        $new = $kept -join ';'
        if ($new -ne $cur) {
            [Environment]::SetEnvironmentVariable('Path', $new, $scope)
            Write-Ok "已从 PATH($scope) 移除 $d 相关条目"
        }
    }
}

# 返回某工具当前"装在 Environment 之外"的安装目录（系统/其它位置）；没有、或就在 Environment 下则返回 $null
function Get-ExternalInstallLocation {
    param([string]$Key)
    if ($Key -eq 'pnpm') { return $null }   # npm 全局装的 pnpm 位于 npm 全局目录（里面还有其它全局包），不能整目录删
    $root = $script:EnvRoot.TrimEnd('\')
    $cand = $null
    $st = Resolve-ToolStatus -Key $Key
    if ($st.Status -eq 'System' -and $st.SystemSource) {
        $dir = Split-Path $st.SystemSource
        if ($Key -in @('java', 'c', 'git')) {
            $leaf = Split-Path $dir -Leaf
            if ($leaf -ieq 'bin' -or $leaf -ieq 'cmd') { $dir = Split-Path $dir }   # ...\bin\java.exe / ...\cmd\git.exe → 上一级才是安装根
        }
        $cand = $dir
    }
    if (-not $cand) { $cand = Detect-InstalledDir -Key $Key }
    if (-not $cand) { return $null }
    $cand = "$cand".TrimEnd('\')
    if ($cand.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) { return $null }
    if (-not (Test-Path $cand)) { return $null }
    return $cand
}

# 移除 PATH 里所有以 Environment 根目录开头的条目
function Remove-EnvRootPathEntries {
    $root = $script:EnvRoot
    foreach ($scope in @('Machine', 'User')) {
        $cur = [Environment]::GetEnvironmentVariable('Path', $scope)
        if (-not $cur) { continue }
        $parts = @($cur -split ';' | Where-Object { $_ -and -not ($_.Trim().StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) })
        $new = $parts -join ';'
        if ($new -ne $cur) {
            [Environment]::SetEnvironmentVariable('Path', $new, $scope)
            Write-Ok "已从 PATH($scope) 移除 Environment 相关条目"
        }
    }
}

# 从安装清单里移除某个工具条目
function Remove-ManifestEntry {
    param([string]$Key)
    if (-not ($script:ManifestFile -and (Test-Path $script:ManifestFile))) { return }
    try {
        $obj = Get-Content $script:ManifestFile -Raw | ConvertFrom-Json
        $manifest = @{}
        foreach ($p in $obj.PSObject.Properties) { $manifest[$p.Name] = $p.Value }
        if ($manifest.ContainsKey($Key)) { $manifest.Remove($Key) }
        $manifest | ConvertTo-Json -Depth 4 | Set-Content -Path $script:ManifestFile -Encoding UTF8
    } catch { }
}

# 移除 PATH 里以某工具 Environment 子目录开头的所有条目
function Remove-ToolPathEntries {
    param([string]$Key)
    $root = $script:EnvRoot
    $toolRoot = switch ($Key) {
        'java'   { Join-Path $root 'java' }
        'python' { Join-Path $root 'python' }
        'c'      { Join-Path $root 'c' }
        'node'   { Join-Path $root 'node' }
        'pnpm'   { Join-Path $root 'pnpm' }
        'net'    { Join-Path $root 'net' }
        'git'    { Join-Path $root 'git' }
    }
    foreach ($scope in @('Machine', 'User')) {
        $cur = [Environment]::GetEnvironmentVariable('Path', $scope)
        if (-not $cur) { continue }
        $parts = @($cur -split ';' | Where-Object { $_ -and -not ($_.Trim().StartsWith($toolRoot, [System.StringComparison]::OrdinalIgnoreCase)) })
        $new = $parts -join ';'
        if ($new -ne $cur) {
            [Environment]::SetEnvironmentVariable('Path', $new, $scope)
            Write-Ok "已从 PATH($scope) 移除 [$Key] 相关条目"
        }
    }
}

# 卸载单个工具（删目录 + 移除专属环境变量 + PATH 条目 + 清单条目）

# 调用 Windows 官方卸载程序卸载某工具（清除注册表、程序列表，避免 Python 安装器再进入"修改/修复"模式）
# 返回是否执行过至少一次官方卸载
function Invoke-OfficialUninstall {
    param([string]$Key)
    # 按 DisplayName 匹配该工具的卸载项（只匹配已知模式，避免误卸其它软件）
    $pattern = switch ($Key) {
        'python' { '^Python 3\.\d+\.\d+ \((64|32)-bit\)$' }   # 只匹配主程序条目，不匹配 Core Interpreter 等子组件
        'node'   { '^Node\.js' }
        'java'   { 'Eclipse Temurin|OpenJDK|^Java(TM)? (SE )?\d|^Java SE|^JDK \d' }
        'git'    { '^Git( version)?$' }
        default  { '' }
    }
    if (-not $pattern) { return $false }

    $roots = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    $items = @()
    foreach ($r in $roots) {
        $items += @(Get-ItemProperty $r -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -and $_.DisplayName -match $pattern })
    }
    if ($items.Count -eq 0) { return $false }

    $didAny = $false
    foreach ($it in $items) {
        $cmd = if ($it.QuietUninstallString) { $it.QuietUninstallString } else { $it.UninstallString }
        if (-not $cmd) { continue }
        Write-Step "调用官方卸载程序: $($it.DisplayName)"
        Write-Log "    卸载命令: $cmd" -Color DarkGray
        try {
            if ($cmd -match 'msiexec(\.exe)?["\s]+/[Ii]\s*"?(\{[0-9A-Fa-f\-]+\})') {
                # MSI 产品：用 /x /qn 静默卸载
                $code = $Matches[2]
                $pr = Start-Process -FilePath 'msiexec.exe' -ArgumentList @('/x', $code, '/qn', '/norestart') -PassThru -WindowStyle Hidden
            } else {
                # Bundle / exe 卸载器：按注册表给的命令行执行（外层再加一对引号，兼容带空格的路径）
                $pr = Start-Process -FilePath 'cmd.exe' -ArgumentList @('/c', "`"$cmd`"") -PassThru -WindowStyle Hidden
            }
            if ($pr) {
                if (-not $pr.WaitForExit(180000)) { Write-Warn "  官方卸载程序 180 秒未退出，可能仍在后台运行" }
                else { Write-Ok "  官方卸载完成（退出码 $($pr.ExitCode)）" }
            }
            $didAny = $true
        } catch {
            Write-Warn "  官方卸载调用失败: $($_.Exception.Message)"
        }
    }
    return $didAny
}

function Invoke-Uninstall-Tool {
    param([string]$Key, [string]$Name, [switch]$LocalOnly)   # -LocalOnly：只清理 Environment 目录+环境变量，不动外部安装

    $extBefore = $null
    if (-not $LocalOnly) {
        # 卸载前先记下"外部安装位置"（系统/其它位置），用于卸载后清 PATH 残留；Official 卸载卸不掉的（绿色版）则询问是否删目录
        $extBefore = Get-ExternalInstallLocation -Key $Key

        # 1) 官方卸载程序
        Write-Log "先尝试走官方卸载程序卸载 [$Name] ..." -Color Yellow
        if (Invoke-OfficialUninstall -Key $Key) {
            Write-Ok "已通过官方卸载程序卸载 [$Name]"
        } else {
            Write-Log "  未找到 [$Name] 的官方卸载项（可能是绿色解压版或非官方安装器装的）" -Color DarkGray
        }

        # 2) 官方卸载后外部仍存在（如解压版 JDK / MinGW）→ 询问是否直接删目录
        $ext = Get-ExternalInstallLocation -Key $Key
        if (-not $ext) { $ext = $extBefore }
        $rootNorm = $script:EnvRoot.TrimEnd('\')
        if ($ext -and (Test-Path $ext) -and (-not $ext.TrimEnd('\').StartsWith($rootNorm, [System.StringComparison]::OrdinalIgnoreCase))) {
            Write-Warn "检测到 [$Name] 仍安装在 $ext（官方卸载程序卸不掉：绿色版/解压版）"
            $ans = Read-Host "    是否直接删除该目录以完成卸载？[Y/N]"
            if ($ans -match '^[Yy]') {
                try {
                    Remove-Item $ext -Recurse -Force -ErrorAction Stop
                    Write-Ok "已删除目录 $ext"
                } catch {
                    Write-Warn "删除 $ext 失败（可能文件被占用）: $($_.Exception.Message)"
                }
            } else {
                Write-Log "  已跳过删除 $ext，仅清理环境变量与脚本目录" -Color DarkGray
            }
        }
    }

    # 3) 清理环境变量与配置：PATH 残留、JAVA_HOME / DOTNET_ROOT、脚本目录、安装清单
    if (-not $LocalOnly -and $extBefore -and -not (Test-Path $extBefore)) {
        # 外部目录已被卸载/删除 → 把 PATH 里指向它的条目也清掉
        Remove-PathEntriesUnder -Dir $extBefore
    }
    Remove-ToolPathEntries -Key $Key
    Clear-ToolLocal -Key $Key
    switch ($Key) {
        'java' { Remove-EnvValue 'JAVA_HOME' }
        'net'  { Remove-EnvValue 'DOTNET_ROOT' }
    }
    Remove-ManifestEntry -Key $Key
    Write-Ok "已卸载 [$Name]"
}

# 卸载全部工具
function Invoke-Uninstall-All {
    param([switch]$LocalOnly)   # -LocalOnly：只清理 Environment 目录 + 环境变量，不调用官方卸载、不删外部安装
    $toolDirs = @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')
    $toolNames = @('Java (JDK)', 'Python', 'C/C++ (MinGW-w64)', 'Node.js', 'pnpm', '.NET SDK', 'Git')
    for ($i = 0; $i -lt $toolDirs.Count; $i++) {
        Invoke-Uninstall-Tool -Key $toolDirs[$i] -Name $toolNames[$i] -LocalOnly:$LocalOnly
    }
    Remove-EnvValue 'JAVA_HOME'
    Remove-EnvValue 'DOTNET_ROOT'
    Remove-EnvRootPathEntries
    if ($script:ManifestFile -and (Test-Path $script:ManifestFile)) {
        Remove-Item $script:ManifestFile -Force
        Write-Ok "已删除安装清单 $script:ManifestFile"
    }
}

# 卸载入口：交互模式选单个/全部；非交互默认全部（含官方卸载）
function Invoke-Uninstall {
    $root = $script:EnvRoot
    Write-Log ""
    Write-Log "===== 卸载（清理）=====" -Color Magenta

    $toolList = @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')
    $toolNames = @('Java (JDK)', 'Python', 'C/C++ (MinGW-w64)', 'Node.js', 'pnpm', '.NET SDK', 'Git')

    if (-not $script:Interactive) {
        Invoke-Uninstall-All
        Write-Log "卸载完成。downloads（下载缓存）与 logs（日志）已保留。" -Color Yellow
        return
    }

    # 检测每个工具的现状：脚本目录里的 + 系统/其它位置已装的（用于"一起卸载"）
    Write-Log "各工具当前状态（含系统/其它位置已安装的）：" -Color Yellow
    $info = @{}
    for ($i = 0; $i -lt $toolList.Count; $i++) {
        $d = $toolList[$i]
        $p = Join-Path $root $d
        $count = @(Get-ChildItem $p -Force -ErrorAction SilentlyContinue).Count
        $st = Resolve-ToolStatus -Key $d
        $sysLoc = ''
        if ($st.Status -eq 'System') { $sysLoc = $st.SystemSource }
        elseif ($st.Status -eq 'Local') { $sysLoc = $st.LocalPath }
        else {
            $deep = Detect-InstalledDir -Key $d
            if ($deep) { $sysLoc = $deep }
        }
        $info[$d] = @{ Local = $count; Sys = $sysLoc; Status = $st.Status }
        $sysTxt = if ($sysLoc) { $sysLoc } else { '未检测到' }
        Write-Host ("    [$($i + 1)] {0,-18} 已安装: {1}  | 本目录: {2} 项" -f $toolNames[$i], $sysTxt, $count)
    }
    Write-Host ""
    Write-Log "可卸载的工具（可多选）:" -Color White
    for ($i = 0; $i -lt $toolList.Count; $i++) {
        Write-Host ("    [{0}] {1}" -f ($i + 1), $toolNames[$i])
    }
    Write-Host "    [$($toolList.Count + 1)] 全部卸载（含系统/其它位置已安装的：先走官方卸载，卸不掉的绿色版会询问是否删目录）"
    Write-Host "    [$($toolList.Count + 2)] 仅清理 Environment 目录 + 环境变量（不卸系统里已装的软件）"
    Write-Host "    [0] 取消"
    $ans = Read-Host "    请输入序号（可多选，如 2 或 2,4,6）"
    if ($ans -eq '0' -or [string]::IsNullOrWhiteSpace($ans)) { Write-Log "已取消卸载。" -Color Yellow; return }

    if ($ans -eq "$($toolList.Count + 1)") {
        $ansAll = Read-Host "    确认全部卸载？将先对每个工具调用官方卸载程序（包括系统/其它位置已装的），绿色版会询问是否删目录，再清理 Environment 目录并移除相关环境变量 [Y/N]"
        if ($ansAll -notmatch '^[Yy]') { Write-Log "已取消卸载。" -Color Yellow; return }
        Invoke-Uninstall-All
    } elseif ($ans -eq "$($toolList.Count + 2)") {
        $ansAll = Read-Host "    确认仅清理 Environment 目录 + 环境变量？不会卸载系统里已安装的 Java/Python/Git 等 [Y/N]"
        if ($ansAll -notmatch '^[Yy]') { Write-Log "已取消卸载。" -Color Yellow; return }
        Invoke-Uninstall-All -LocalOnly
    } else {
        # 支持单选 / 多选（1 / 2,4 / 2 4 等）
        $pickedKeys = @()
        foreach ($tok in ($ans -split '[,，、\s]+' | Where-Object { $_ })) {
            $n = 0
            if ([int]::TryParse($tok, [ref]$n) -and $n -ge 1 -and $n -le $toolList.Count) {
                $k = $toolList[$n - 1]
                if ($pickedKeys -notcontains $k) { $pickedKeys += $k }
            }
        }
        if ($pickedKeys.Count -eq 0) { Write-Warn "输入无效，已取消"; return }
        $pickedNames = @($pickedKeys | ForEach-Object { $toolNames[$toolList.IndexOf($_)] })
        $locLines = @()
        foreach ($k in $pickedKeys) {
            $wi = $info[$k]
            if ($wi.Sys) { $locLines += "        - $($toolNames[$toolList.IndexOf($k)])：已安装位置 $($wi.Sys)" }
            elseif ($wi.Local -gt 0) { $locLines += "        - $($toolNames[$toolList.IndexOf($k)])：仅 Environment 目录（$($wi.Local) 项）" }
            else { $locLines += "        - $($toolNames[$toolList.IndexOf($k)])：未检测到已安装" }
        }
        Write-Host "    将卸载: $($pickedNames -join ', ')"
        foreach ($l in $locLines) { Write-Host $l }
        $ansOne = Read-Host "    确认卸载以上 $($pickedKeys.Count) 个工具？将先调用官方卸载程序（若有），再清理目录并移除相关环境变量 [Y/N]"
        if ($ansOne -notmatch '^[Yy]') { Write-Log "已取消卸载。" -Color Yellow; return }
        foreach ($k in $pickedKeys) {
            Invoke-Uninstall-Tool -Key $k -Name $toolNames[$toolList.IndexOf($k)]
        }
    }

    Write-Log ""
    Write-Log "卸载完成。downloads（下载缓存）与 logs（日志）已保留，如需彻底清理可手动删除整个 $root 目录。" -Color Yellow
}

# ---------------------------------------------------------------------------
# 6. 交互辅助
# ---------------------------------------------------------------------------
function Read-Choice {
    param([string]$Prompt, [string[]]$Options)
    Write-Log $Prompt -Color White
    for ($i = 0; $i -lt $Options.Count; $i++) {
        Write-Host "    [$($i + 1)] $($Options[$i])"
    }
    while ($true) {
        $ans = Read-Host "    请输入序号"
        $n = 0
        if ([int]::TryParse($ans, [ref]$n) -and $n -ge 1 -and $n -le $Options.Count) {
            return $n
        }
        Write-Warn "输入无效，请输入 1-$($Options.Count)"
    }
}

# 交互式处理一个未装工具，返回是否已处理(装了或手动指定了目录)
function Invoke-InteractiveInstall {
    param([string]$Key, [string]$Name)
    $autoLabel = if ($Key -eq 'python') { "自动下载（可选版本，默认 $($script:PythonDefaultVersion) 系列）" } else { '自动下载（可选版本，默认最新）' }
    $choice = Read-Choice "请选择 [$Name] 的安装方式:" @(
        $autoLabel,
        '手动选择本地安装包',
        '手动指定已安装目录（环境已装好，选它所在的文件夹）',
        '跳过'
    )
    switch ($choice) {
        1 {
            $defVer = $(if ($Key -eq 'python') { $script:PythonDefaultVersion } else { '' })
            $ver = Choose-Version -Key $Key -ToolName $Name -DefaultVersion $defVer
            try { Invoke-ToolInstall -Key $Key -PackagePath '' -Version $ver } catch { Write-Fail "安装失败: $($_.Exception.Message)"; Write-Log $_.ScriptStackTrace -NoConsole }
        }
        2 {
            $filter = switch ($Key) {
                'java'   { '安装包 (*.zip;*.msi;*.exe)|*.zip;*.msi;*.exe' }
                'python' { '安装包 (*.exe)|*.exe' }
                'c'      { '压缩包 (*.zip;*.7z)|*.zip;*.7z' }
                'node'   { '安装包 (*.zip;*.msi;*.exe)|*.zip;*.msi;*.exe' }
                'pnpm'   { '安装包 (*.tgz;*.zip;*.exe)|*.tgz;*.zip;*.exe' }
                'net'    { '安装包 (*.exe)|*.exe' }
                'git'    { '安装包 (*.exe)|*.exe' }
            }
            $pkg = Select-File -Title "请选择 $Name 的安装包" -Filter $filter
            if (-not $pkg) { Write-Warn "未选择文件，已跳过"; return }
            try { Invoke-ToolInstall -Key $Key -PackagePath $pkg } catch { Write-Fail "安装失败: $($_.Exception.Message)"; Write-Log $_.ScriptStackTrace -NoConsole }
        }
        3 {
            $dir = Select-Folder -Description "请选择 $Name 已经安装好的文件夹（里面应有对应的程序，如 python.exe / java.exe / gcc.exe 等）" -Initial $script:EnvRoot
            if (-not $dir) { Write-Warn "未选择目录，已跳过"; return }
            if ($Key -eq 'c' -and (Test-Path (Join-Path $dir 'gcc.exe')) -and -not (Test-Path (Join-Path $dir 'bin\gcc.exe'))) {
                $dir = Split-Path $dir
            }
            if (Test-ToolDirValid -Key $Key -Dir $dir) {
                $script:ManualDirs[$Key] = $dir
                Update-Manifest -Key $Key -Version '' -Path $dir -Method 'manual-dir'
                Write-Ok "已记录 $Name 的手动目录: $dir（稍后统一配置环境变量）"
            } else {
                Write-Fail "目录 $dir 中未找到对应可执行文件，请确认选择的是安装根目录"
            }
        }
        4 { Write-Log "已跳过 [$Name]" -Color DarkGray }
    }
}

# 按 Key 分发到具体安装函数
function Invoke-ToolInstall {
    param([string]$Key, [string]$PackagePath, [string]$Version)
    switch ($Key) {
        'java'   { Install-Java -PackagePath $PackagePath -Version $Version }
        'python' { Install-Python -PackagePath $PackagePath -Version $Version }
        'c'      { Install-Mingw -PackagePath $PackagePath -Version $Version }
        'node'   { Install-Node -PackagePath $PackagePath -Version $Version }
        'pnpm'   { Install-Pnpm -PackagePath $PackagePath -Version $Version }
        'net'    { Install-Dotnet -PackagePath $PackagePath -Version $Version }
        'git'    { Install-Git -PackagePath $PackagePath -Version $Version }
    }
}

# 环境体检：检查各工具、PATH、环境变量、镜像配置，输出报告
function Invoke-Doctor {
    Write-Log ""
    Write-Log "===== 环境体检 =====" -Color Magenta
    $warnCount = 0

    # 1) 工具安装与 PATH
    Write-Log ""
    Write-Log "[1] 工具安装与 PATH 检查" -Color Cyan
    foreach ($k in @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')) {
        $r = Resolve-ToolStatus -Key $k
        if ($r.Status -eq 'Missing') {
            Write-Log "  [$($r.Name)] 未安装" -Color Yellow
            $warnCount++
            continue
        }
        $where = if ($r.Status -eq 'System') { $r.SystemSource } else { $r.LocalPath }
        Write-Log "  [$($r.Name)] 已安装($($r.Status))  $($r.Version)" -Color Green
        Write-Log "      位置: $where"
        $localDir = Get-ToolDir -Key $k
        if ($r.Status -eq 'System' -and $localDir) {
            $isEnv = $where -and $where.StartsWith($script:EnvRoot, [System.StringComparison]::OrdinalIgnoreCase)
            if (-not $isEnv) {
                Write-Log "      [提示] 系统里和 Environment 里各有一份，可能版本冲突（PATH 靠前的先生效）" -Color Yellow
                $warnCount++
            }
        }
    }

    # 2) 环境变量
    Write-Log ""
    Write-Log "[2] 环境变量检查" -Color Cyan
    foreach ($vn in @('JAVA_HOME', 'DOTNET_ROOT')) {
        $ev = Get-ExistingEnvValue -Name $vn
        if (-not $ev) {
            Write-Log "  $vn 未设置" -Color Yellow
            $warnCount++
        } elseif (-not (Test-Path $ev.Value)) {
            Write-Log "  $vn 指向的目录不存在: $($ev.Value)" -Color Red
            $warnCount++
        } else {
            Write-Log "  $vn = $($ev.Value)  ($($ev.Scope)级)" -Color Green
        }
    }

    # 3) PATH 无效条目
    Write-Log ""
    Write-Log "[3] PATH 无效条目检查" -Color Cyan
    $invalid = 0
    foreach ($scope in @('Machine', 'User')) {
        $p = [Environment]::GetEnvironmentVariable('Path', $scope)
        if (-not $p) { continue }
        foreach ($seg in ($p -split ';' | Where-Object { $_ -and $_.Trim() })) {
            $s = $seg.Trim()
            if ($s -like '%*%') { continue }
            if (-not (Test-Path $s)) {
                Write-Log "  [$scope] 无效目录: $s" -Color Yellow
                $invalid++
            }
        }
    }
    if ($invalid -eq 0) { Write-Log "  PATH 未发现无效目录" -Color Green } else { $warnCount += $invalid }

    # 4) 镜像配置
    Write-Log ""
    Write-Log "[4] 镜像源配置检查" -Color Cyan
    $pipIni = Join-Path $env:APPDATA 'pip\pip.ini'
    if (Test-Path $pipIni) {
        $cl = ((Get-Content $pipIni -ErrorAction SilentlyContinue) | Where-Object { $_ -match 'index-url' } | Select-Object -First 1)
        if ($cl) { Write-Log "  pip 镜像: $($cl.Trim())" -Color Green }
        else { Write-Log "  pip.ini 存在但未配置 index-url" -Color Yellow; $warnCount++ }
    } else {
        Write-Log "  pip 镜像未配置（未找到 $pipIni）" -Color Yellow
    }
    $npmrc = Join-Path $env:USERPROFILE '.npmrc'
    if (Test-Path $npmrc) {
        $cl = ((Get-Content $npmrc -ErrorAction SilentlyContinue) | Where-Object { $_ -match '^\s*registry\s*=' } | Select-Object -First 1)
        if ($cl) { Write-Log "  npm/pnpm registry: $($cl.Trim())" -Color Green }
        else { Write-Log "  .npmrc 存在但未配置 registry" -Color Yellow; $warnCount++ }
    } else {
        Write-Log "  npm/pnpm registry 未配置（未找到 $npmrc）" -Color Yellow
    }

    # 5) 汇总
    Write-Log ""
    Write-Log "==============================================================" -Color Magenta
    if ($warnCount -eq 0) {
        Write-Ok "体检完成：未发现问题，环境健康！"
    } else {
        Write-Log "体检完成：发现 $warnCount 项提示/问题，可对照上面逐条处理。" -Color Yellow
    }
    Write-Log "==============================================================" -Color Magenta
}

# 打包离线安装包：downloads + 脚本 + 说明 → Environment\offline-bundle
function Invoke-Bundle {
    $bundleDir = Join-Path $script:EnvRoot 'offline-bundle'
    Write-Log ""
    Write-Log "===== 打包离线安装包 =====" -Color Magenta

    $files = @(Get-ChildItem $script:DownloadDir -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notlike '*.done' -and $_.Name -notlike '*_extract_*' -and $_.Extension -ne '.ps1' })
    if ($files.Count -eq 0) {
        Write-Warn "downloads 目录为空，没有可打包的安装包。请先用菜单 [7]「只下载安装包」把安装包下载好。"
        return
    }

    if (Test-Path $bundleDir) { Remove-Item $bundleDir -Recurse -Force }
    New-Item -ItemType Directory -Path $bundleDir -Force | Out-Null
    $pkgDir = Join-Path $bundleDir 'downloads'
    New-Item -ItemType Directory -Path $pkgDir -Force | Out-Null

    $copied = 0
    foreach ($f in $files) {
        Copy-Item $f.FullName (Join-Path $pkgDir $f.Name) -Force
        $doneFile = $f.FullName + '.done'
        if (Test-Path $doneFile) { Copy-Item $doneFile (Join-Path $pkgDir ($f.Name + '.done')) -Force }
        $copied++
    }
    Write-Ok "已复制 $copied 个安装包"

    $scriptDir = $PSScriptRoot
    foreach ($fn in @('setup-environment.ps1', 'setup.bat')) {
        $src = Join-Path $scriptDir $fn
        if (Test-Path $src) { Copy-Item $src (Join-Path $bundleDir $fn) -Force }
    }

    $bat = "@echo off`r`ncd /d `"%~dp0`"`r`necho 离线包：请双击 setup.bat，进入菜单后选 [2] 交互式安装，再对每个工具选 [2] 手动选择本地安装包，从本目录的 downloads 里选。`r`npause`r`n"
    Set-Content -Path (Join-Path $bundleDir '离线使用提示.bat') -Value $bat -Encoding Default

    $readme = @"
离线安装包使用说明
================================

本目录包含：
  - downloads\            已下载的安装包
  - setup-environment.ps1 / setup.bat    部署脚本

在【没网】的机器上安装步骤：
  1. 把整个 offline-bundle 目录复制到目标机器
  2. 双击 setup.bat，选 [2] 交互式安装
  3. 对每个要装的工具，选 [2] 手动选择本地安装包，
     从本目录的 downloads 里选对应的安装包

说明：
  - 手动选本地安装包的方式不需要联网
  - .NET SDK 没有离线安装包（需在线脚本安装），离线环境装不了
  - 在联网机器上，downloads 里已有的安装包会被自动复用，不重复下载
"@
    Set-Content -Path (Join-Path $bundleDir '使用说明.txt') -Value $readme -Encoding UTF8

    Write-Ok "离线包已生成: $bundleDir"
    Write-Log "把这个目录整个拷到离线机器，按里面的《使用说明.txt》操作即可。" -Color Yellow
}

# ---------------------------------------------------------------------------
# 7. 主流程
# ---------------------------------------------------------------------------
try {
    # 初始化交互标志与下载标志（提前，因为选盘需要）
    $script:Interactive = ($Mode -eq 'Install' -or $Mode -eq 'Uninstall' -or $Mode -eq 'Download' -or $Mode -eq 'Single' -or $Mode -eq 'PipLibs')
    $script:DownloadOnly = ($Mode -eq 'Download')

    # 配置文件（Config 模式或显式指定 -ConfigFile）
    $cfg = $null
    if ($Mode -eq 'Config' -or $ConfigFile) {
        $cfgPath = $ConfigFile
        if (-not $cfgPath) { $cfgPath = Join-Path $PSScriptRoot 'config.json' }
        if (-not (Test-Path $cfgPath)) {
            if ($Mode -eq 'Config') {
                Write-Warn "找不到配置文件: $cfgPath"
                Write-SampleConfig -Path $cfgPath
                Write-Log "已生成示例配置，请按需修改后重新运行 Config 模式。" -Color Yellow
                return
            } else {
                Write-Warn "找不到配置文件: $cfgPath，已忽略（继续用默认设置）"
            }
        } else {
            $cfg = Read-AppConfig -Path $cfgPath
            if (-not $cfg) {
                Write-Fail "配置文件解析失败: $cfgPath（请检查 JSON 格式是否合法）"
                return
            }
        }
    }

    # 确定根目录：参数 > Auto(默认C盘) > 交互选盘 > 自动检测
    if ($EnvironmentRoot) {
        $script:EnvRoot = $EnvironmentRoot.TrimEnd('\')
    } elseif ($Mode -eq 'Auto' -or $Mode -eq 'Config') {
        # 全自动 / 配置模式：默认 C 盘
        $script:EnvRoot = 'C:\Environment'
    } elseif ($script:Interactive) {
        $script:EnvRoot = Choose-EnvRoot
    } else {
        $script:EnvRoot = Get-EnvRoot -UserRoot ''
    }

    Initialize-Environment -Root $script:EnvRoot
    $script:DownloadDir = Join-Path $script:EnvRoot 'downloads'
    $script:ManifestFile = Join-Path $script:EnvRoot 'install-manifest.json'
    $script:CacheDir    = Join-Path $script:EnvRoot 'cache'

    # 应用配置文件（覆盖默认值）
    if ($cfg) {
        if ($cfg.PythonVersion) { $script:PythonDefaultVersion = [string]$cfg.PythonVersion }
        if ($cfg.KeepLogDays -and [int]$cfg.KeepLogDays -gt 0) { $LogKeepDays = [int]$cfg.KeepLogDays }
        if ($cfg.Proxy -and -not $Proxy) { $Proxy = [string]$cfg.Proxy }
    }

    # 代理（-Proxy / 配置；未指定则自动读取系统代理）
    Initialize-Proxy -ProxyUrl $Proxy

    # 清理超过保留天数的旧日志
    Clear-OldLogs -KeepDays $LogKeepDays

    # 解析环境变量作用域
    switch ($EnvScope) {
        'User'    { $script:Scope = 'User' }
        'Machine' {
            if (-not (Test-Admin)) { throw "已指定 -EnvScope Machine，但当前不是管理员，无法写系统级环境变量" }
            $script:Scope = 'Machine'
        }
        default {
            if (Test-Admin) { $script:Scope = 'Machine' }
            else {
                $script:Scope = 'User'
                Write-Warn "当前不是管理员，环境变量将写入用户级（系统级已自动降级）"
            }
        }
    }

    Write-Log ""
    Write-Log "==============================================================" -Color Magenta
    Write-Log "  Windows 开发环境部署助手"
    Write-Log "  根目录        : $($script:EnvRoot)"
    Write-Log "  运行模式      : $Mode"
    Write-Log "  环境变量作用域: $(if ($script:Scope -eq 'Machine') { '系统级(需管理员)' } else { '用户级' })"
    Write-Log "  当前是否管理员: $(if (Test-Admin) { '是' } else { '否' })"
    Write-Log "==============================================================" -Color Magenta

    if ($Mode -eq 'Uninstall') {
        Invoke-Uninstall
        Write-Log "日志文件: $($script:LogFile)" -Color Gray
        return
    }

    if ($Mode -eq 'PipLibs') {
        Install-PythonLibs
        Write-Log "日志文件: $($script:LogFile)" -Color Gray
        return
    }

    if ($Mode -eq 'Doctor') {
        Invoke-Doctor
        Write-Log "日志文件: $($script:LogFile)" -Color Gray
        return
    }

    if ($Mode -eq 'Bundle') {
        Invoke-Bundle
        Write-Log "日志文件: $($script:LogFile)" -Color Gray
        return
    }

    $toolKeys = @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')
    if ($cfg -and $cfg.Tools -and @($cfg.Tools).Count -gt 0) {
        $validToolKeys = @('java', 'python', 'c', 'node', 'npm', 'pnpm', 'net', 'git')
        $cfgTools = @($cfg.Tools | ForEach-Object { "$_".Trim().ToLower() } | Where-Object { $_ -in $validToolKeys } | Select-Object -Unique)
        if ($cfgTools.Count -eq 0) {
            throw "配置文件 Tools 中没有有效工具名（可选: $($validToolKeys -join ', ')）"
        }
        $toolKeys = $cfgTools
    }
    if ($OnlyTools) {
        $all = @('java', 'python', 'c', 'node', 'npm', 'pnpm', 'net', 'git')
        $toolKeys = @($OnlyTools | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ -in $all })
        if ($toolKeys.Count -eq 0) { throw "OnlyTools 参数无效，可选值: java,python,c,node,npm,pnpm,net,git" }
    }

    # Single 模式：让用户单独选一个工具
    if ($Mode -eq 'Single') {
        $toolList = @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')
        $toolNames = @('Java (JDK)', 'Python', 'C/C++ (MinGW-w64)', 'Node.js', 'pnpm', '.NET SDK', 'Git')
        $choice = Read-Choice "请选择要单独安装的工具:" $toolNames
        $toolKeys = @($toolList[$choice - 1])
    }

    # Force 模式：让用户多选要强制重装/更新的工具；-Force 开关：全部强制（命令行兼容）
    $effectiveMode = $Mode
    if ($Mode -eq 'Config') { $effectiveMode = 'Auto' }
    $forceKeys = @()
    if ($Mode -eq 'Force') {
        $forceAll = @('java', 'python', 'c', 'node', 'pnpm', 'net', 'git')
        $forceNames = @('Java (JDK)', 'Python', 'C/C++ (MinGW-w64)', 'Node.js', 'pnpm', '.NET SDK', 'Git')
        Write-Log ""
        Write-Log "===== 选择要强制重装/更新的工具 =====" -Color Magenta
        for ($i = 0; $i -lt $forceAll.Count; $i++) {
            $st = Resolve-ToolStatus -Key $forceAll[$i]
            $stTxt = if ($st.Status -eq 'System') { '已安装(系统)' } elseif ($st.Status -eq 'Local') { '已安装(本目录)' } else { '未安装' }
            Write-Host "    [$($i + 1)] $($forceNames[$i])   (当前: $stTxt)"
        }
        Write-Host "    [0] 取消"
        while ($true) {
            $ans = Read-Host "    请输入要重装的序号，多个用逗号分隔（如 1,3,5），直接回车=全部"
            if ($ans -eq '0') { Write-Log "已取消强制重装。" -Color Yellow; return }
            if ([string]::IsNullOrWhiteSpace($ans)) { $forceKeys = @($forceAll); break }
            $picked = @($ans -split '[,，、\s]+' | Where-Object { $_ } | ForEach-Object {
                $n = 0
                if ([int]::TryParse($_, [ref]$n) -and $n -ge 1 -and $n -le $forceAll.Count) { $forceAll[$n - 1] }
            } | Where-Object { $_ } | Select-Object -Unique)
            if ($picked.Count -gt 0) { $forceKeys = @($picked); break }
            Write-Warn "输入无效，请重新输入"
        }
        $toolKeys = @($forceKeys)
        $effectiveMode = 'Auto'
    } elseif ($Force) {
        $forceKeys = @($toolKeys)
    }

    # ---- 先统一检测 ----
    $report = @()
    foreach ($k in $toolKeys) { $report += Resolve-ToolStatus -Key $k }

    if ($Mode -eq 'Check') {
        Write-Log ""
        Write-Log "===== 检测结果 =====" -Color Magenta
        foreach ($r in $report) {
            $ver = if ($r.Version) { "  版本: $($r.Version)" } else { "" }
            switch ($r.Status) {
                'System' { Write-Log "[$($r.Name)] 已安装(系统)  位置: $($r.SystemSource)$ver" -Color Green }
                'Local'  { Write-Log "[$($r.Name)] 已安装(本目录) 位置: $($r.LocalPath)$ver" -Color Green }
                default  { Write-Log "[$($r.Name)] 未安装" -Color Red }
            }
        }
        Write-Log ""
        Write-Log "提示：检查模式不会做任何改动。要安装缺失项，运行 -Mode Install 或 -Mode Auto。" -Color Yellow
        Write-Log "日志文件: $($script:LogFile)" -Color Gray
        return
    }

    # ---- 安装 / 检测处理 ----
    $total = @($report | Where-Object { $_.Key -ne 'npm' }).Count
    $idx = 0
    foreach ($r in $report) {
        if ($r.Key -eq 'npm') {
            Write-Warn "npm 随 Node.js 一起安装，无需单独处理（如需安装请选择 Node.js）"
            continue
        }
        $idx++

        Write-Log ""
        Write-Log "----- [$idx/$total] 处理: $($r.Name) -----" -Color Magenta

        $isForced = ($forceKeys -contains $r.Key)

        $already = ($r.Status -eq 'System') -or ($r.Status -eq 'Local')
        if ($already -and -not $isForced -and $effectiveMode -ne 'Download') {
            $loc = if ($r.SystemSource) { $r.SystemSource } else { $r.LocalPath }
            Write-Ok "已安装，跳过安装（状态=$($r.Status)，位置=$loc）"
            continue
        }

        # 深检测：已安装但未加入 PATH/Environment 的环境（如图形界面装好但没加环境变量）
        if (-not $isForced -and $effectiveMode -ne 'Download' -and $r.Status -eq 'Missing') {
            $deepDir = Detect-InstalledDir -Key $r.Key
            if ($deepDir -and (Test-ToolDirValid -Key $r.Key -Dir $deepDir)) {
                $script:ManualDirs[$r.Key] = $deepDir
                Update-Manifest -Key $r.Key -Version '' -Path $deepDir -Method 'detected'
                Write-Ok "检测到 [$($r.Name)] 已安装（未加入 PATH）: $deepDir，将自动配置环境变量"
                continue
            }
        }

        if ($isForced -and $effectiveMode -ne 'Download') {
            Write-Step "强制模式：清理 [$($r.Name)] 本地旧目录"
            Clear-ToolLocal -Key $r.Key
        }

        switch ($effectiveMode) {
            'Download' {
                # Python 未指定版本时走默认 3.12 系列（空 Version）；其他工具走 latest
                $ver = $(if ($r.Key -eq 'python') { '' } else { 'latest' })
                if ($script:Interactive) {
                    $defVer = $(if ($r.Key -eq 'python') { $script:PythonDefaultVersion } else { '' })
                    $ver = Choose-Version -Key $r.Key -ToolName $r.Name -DefaultVersion $defVer
                }
                try { Invoke-ToolInstall -Key $r.Key -PackagePath '' -Version $ver } catch { Write-Fail "下载失败: $($_.Exception.Message)"; Write-Log $_.ScriptStackTrace -NoConsole }
            }
            'Auto' {
                try { Invoke-ToolInstall -Key $r.Key -PackagePath '' } catch { Write-Fail "安装失败: $($_.Exception.Message)"; Write-Log $_.ScriptStackTrace -NoConsole }
            }
            'Manual' {
                Write-Warn "纯手动模式：不自动下载。请手动安装 [$($r.Name)]，装完后重新运行本脚本配置环境变量；或用 -Mode Install 选《手动指定已安装目录》"
            }
            default {
                Invoke-InteractiveInstall -Key $r.Key -Name $r.Name
            }
        }
    }

    # ---- 配置环境变量 ----
    if ($Mode -eq 'Download') {
        Write-Log ""
        Write-Log "===== 下载完成 =====" -Color Magenta
        Write-Log "安装包已下载到: $($script:DownloadDir)" -Color Yellow
        Write-Log "其中 .NET 无离线安装包，已直接在线安装并配好环境变量。" -Color Yellow
        Write-Log "其它工具可稍后运行 -Mode Install 或 -Mode Auto 进行安装。" -Color Yellow
        Write-Log "日志文件: $($script:LogFile)" -Color Gray
        return
    }

    if ($SkipEnvVar) {
        Write-Warn "已跳过环境变量配置（-SkipEnvVar）"
    } else {
        Write-Log ""
        Write-Log "===== 配置环境变量 =====" -Color Magenta
        Configure-AllEnvVars
    }

    # ---- Config 模式：按配置装 Python 库 ----
    if ($Mode -eq 'Config' -and $cfg -and $cfg.PipLibGroups -and @($cfg.PipLibGroups).Count -gt 0) {
        Write-Log ""
        Write-Log "===== 按配置安装 Python 常用库 =====" -Color Magenta
        Install-PythonLibs -Groups @($cfg.PipLibGroups)
    }

    # ---- 最终状态 ----
    Write-Log ""
    Write-Log "===== 最终状态 =====" -Color Magenta
    foreach ($k in $toolKeys) {
        if ($k -eq 'npm') { continue }
        $st = Resolve-ToolStatus -Key $k
        if ($st.Status -ne 'Missing') {
            Write-Log "[$($st.Name)] 可用  $($st.Version)" -Color Green
        } else {
            Write-Log "[$($st.Name)] 未安装" -Color Red
        }
    }

    Write-Log ""
    $stillMissing = @($toolKeys | Where-Object { $_ -ne 'npm' -and (Resolve-ToolStatus -Key $_).Status -eq 'Missing' })
    if ($stillMissing.Count -gt 0) {
        Write-Warn "仍有未成功安装的工具: $($stillMissing -join ', ')。可重新运行脚本重试，或用 -Mode Install 手动指定安装包/目录。"
    } else {
        Write-Log "全部工具处理完成。" -Color Yellow
    }
    Write-Log "请重新打开一个终端窗口（或注销/重新登录）让 PATH 生效。" -Color Yellow
    Write-Log "日志文件: $($script:LogFile)" -Color Gray
}
catch {
    Write-Fail "脚本异常终止: $($_.Exception.Message)"
    if ($script:LogFile) { Add-Content -Path $script:LogFile -Value "异常终止: $($_.Exception.Message)" -Encoding UTF8 }
    exit 1
}
