# ==========================================
# MinerU Pro PDF & PPTX Auto-Parsing Tool (vLLM 常驻模式)
# 环境: mineru_win | 后端: vlm-http-client
# 说明: 检查 vLLM，若未运行则启动；解析后不关闭 vLLM
# ==========================================
$ErrorActionPreference = "Stop"
$hasError = $false

# ===== 配置 =====
$EnvName      = "mineru_win"
$VllmPort     = 8000
$ApiUrl       = "http://127.0.0.1:$VllmPort/v1"
$VllmModel    = "opendatalab/MinerU2.5-Pro-2605-1.2B"
$MaxWaitSec   = 90
$WslEnvName   = "mineru"
$VllmLog      = "/tmp/mineru_vllm.log"
$VllmScript   = "/root/start_vllm.sh"
# ↓ 改成你自己的 pysitehook 目录（没有就留空，脚本会跳过注入）
#   pysitehook 用来在 mineru 的 python 里注入 NO_PROXY 净化钩子，解决 httpx InvalidURL
$PythonHook   = "D:\workingzone\OCR管线\pysitehook"

# staging 排队锁（2026-08-07）: 与 Convert-CasePdfs.ps1 共用 "MinerUCaseConvertQueue"，
# 独立调用（拖拽/扫描）时抢锁，防止多案件并发清空/占用 chopshop staging 互相误删产物；
# 被 Convert 调用时（环境变量 MINERU_QUEUE_LOCK_HELD=1）跳过，避免父子进程死锁。
$caseMutex = $null
$hasCaseLock = $false

# ----- Conda 路径检测 -----
if (Test-Path "C:\ProgramData\miniconda3\Scripts\conda.exe") {
    $CondaPath = "C:\ProgramData\miniconda3\Scripts\conda.exe"
} elseif (Get-Command "conda" -ErrorAction SilentlyContinue) {
    $CondaPath = "conda"
} else {
    Write-Host "[Error] Conda not found. Please check installation." -ForegroundColor Red
    exit 1
}

try {
    # ---------- 0. 抢 staging 排队锁（独立调用时） ----------
    if ($env:MINERU_QUEUE_LOCK_HELD -ne "1") {
        $caseMutex = New-Object System.Threading.Mutex($false, "MinerUCaseConvertQueue")
        $hasCaseLock = $caseMutex.WaitOne(1800000)
        if (-not $hasCaseLock) { throw "排队等待其他案件的 MinerU 转换锁超时（1800s）" }
        Write-Host "[queue] acquired case convert lock" -ForegroundColor DarkGray
    }

    # ---------- 1. 检查 vLLM 是否已在运行（排队锁：并发拉起时一次只处理一个） ----------
    Write-Host "[1/4] Checking vLLM service..." -ForegroundColor Cyan
    $vllmMutex = New-Object System.Threading.Mutex($false, "MinerUVllmStartupQueue")
    $hasVllmLock = $false
    try {
        # 抢启动队列锁：多进程同时调用时只有一个执行"检查→拉起→等待就绪"，其余排队
        $hasVllmLock = $vllmMutex.WaitOne(180000)
        if (-not $hasVllmLock) { throw "排队等待 vLLM 启动锁超时（180s），可能有其他进程卡在拉起流程" }

        $ready = $false
        try {
            $resp = Invoke-RestMethod -Uri "http://127.0.0.1:$VllmPort/v1/models" -TimeoutSec 3
            if ($resp.data.Count -gt 0) { $ready = $true }
        } catch {
            # 服务未运行，继续往下走
        }

        if (-not $ready) {
            Write-Host "  -> vLLM not running. Starting via WSL2 script..." -ForegroundColor Yellow
            & wsl -e bash $VllmScript | Out-Null

            # ---------- 2. 等待 vLLM 就绪 ----------
            Write-Host "[2/4] Waiting for vLLM (max ${MaxWaitSec}s)..." -ForegroundColor Magenta
            $ready = $false
            for ($i = 0; $i -lt ([math]::Ceiling($MaxWaitSec / 2)); $i++) {
                Start-Sleep -Seconds 2
                try {
                    $resp = Invoke-RestMethod -Uri "http://127.0.0.1:$VllmPort/v1/models" -TimeoutSec 3
                    if ($resp.data.Count -gt 0) {
                        $ready = $true
                        break
                    }
                } catch {
                    # 继续等待
                }
            }

            if (-not $ready) {
                Write-Host "[Error] vLLM failed to start. WSL2 log:" -ForegroundColor Red
                & wsl -e bash -c "tail -50 $VllmLog"
                throw "vLLM startup timeout."
            }
            Write-Host "  -> vLLM started successfully!" -ForegroundColor Green
        } else {
            Write-Host "  -> vLLM already running. Reusing existing service." -ForegroundColor Green
        }
    } finally {
        if ($hasVllmLock) { $vllmMutex.ReleaseMutex() }
        $vllmMutex.Dispose()
    }

    # ---------- 3. 文件收集 ----------
    $ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $BaseDir = Split-Path $ScriptDir -Parent
    $InputDir  = $BaseDir
    $OutputDir = Join-Path $BaseDir "0_0"

    if (!(Test-Path $InputDir))  { New-Item -ItemType Directory -Path $InputDir  | Out-Null }
    if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

    $Files = @()
    if ($args.Count -gt 0) {
        Write-Host "[Start] Drag-and-drop detected..." -ForegroundColor Cyan
        $Files = $args | Get-Item | Where-Object { $_.Extension -match "\.(pdf|pptx?|docx|xlsx)$" }
    } else {
        Write-Host "[Start] Scanning for supported files in $InputDir..." -ForegroundColor Cyan
        $Files = Get-ChildItem -Path $InputDir -File -Recurse | Where-Object { $_.Extension -match "\.(pdf|pptx?|docx|xlsx)$" }
    }

    if ($Files.Count -eq 0) {
        Write-Host "[Info] No files found. (Supported: .pdf .ppt .pptx .docx .xlsx)" -ForegroundColor Yellow
        exit
    }

    # ---------- 3.5 环境净化：修复 NO_PROXY 含方括号 IPv6 条目致 httpx 崩溃 ----------
    # 症状（2026-02-12 定谳）：mineru 报 "[Warning] xxx parsing failed"，根部为
    #   httpx.InvalidURL: Invalid port: ':1]'，**与显存/vLLM/中文路径均无关**。
    #
    # 根因：DSH（dsh-http-proxy）在**每次创建子进程时**向环境块注入带方括号的回环条目：
    #     no_proxy = localhost,127.0.0.1,::1,...,.opencode.ai,[::1]
    #   该注入是有意且正确的（同一字符串也交给 Node 侧 undici，而 undici 把裸 "::1" 读成
    #   host=":" port="1"，只有 "[::1]" 能正确旁路回环）。但继承进 Python 后，httpx /
    #   OpenAI SDK 把每个 NO_PROXY 条目交给 urlparse 当 URL pattern 解析，"[::1]" 落入
    #   port 位 → 抛 InvalidURL，**在建连之前**即崩。
    #
    # ★ 为什么不能只在本脚本（PowerShell 层）修 —— 已实证无效：
    #   ① DSH 在每次 spawn 时重新注入，父进程怎么改都会被覆盖；
    #   ② Windows 环境块里 NO_PROXY / no_proxy 是**两个独立条目**，而 .NET 的
    #      SetEnvironmentVariable 大小写不敏感，**无法单独改写小写实体**；而 httpx 优先读小写。
    #   实测：父进程净化后子进程仍读到 "[::1]"。此处保留净化（无害的第一道），
    #   但真正生效的是下面注入的 PYTHONPATH 钩子。
    #
    # ★ 真正的修法：注入 PYTHONPATH 指向 pysitehook 目录，其中 sitecustomize.py 由 site
    #   模块在解释器启动时自动导入，**早于任何第三方包（含 httpx）**，在进程内净化环境变量。
    #   不需要管理员权限（ProgramData 下写 sitecustomize 会被拒），且随 OCR 管线走。
    # ⚠️ 循环变量禁用 $envName —— 本脚本第 10 行已有 $EnvName="mineru_win"（PowerShell 变量名
    #    大小写不敏感，$envName 会把 $EnvName 覆盖成 "no_proxy"，致 conda run -n 报
    #    EnvironmentLocationNotFound。此坑已实证。）
    foreach ($proxyVar in @('NO_PROXY', 'no_proxy')) {
        $raw = [Environment]::GetEnvironmentVariable($proxyVar, 'Process')
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $cleaned = ($raw -split ',' |
            ForEach-Object { $_.Trim() } |
            Where-Object { $_ -and ($_ -notmatch '^\[.*\]$') }) -join ','
        if ($cleaned -ne $raw) {
            [Environment]::SetEnvironmentVariable($proxyVar, $cleaned, 'Process')
        }
    }
    $pythonHook = $PythonHook
    if (Test-Path -LiteralPath (Join-Path $pythonHook 'sitecustomize.py')) {
        $env:PYTHONPATH = $pythonHook
        Write-Host "[Env] 已注入 NO_PROXY 净化钩子: $pythonHook" -ForegroundColor DarkGray
    } else {
        Write-Host "[Env][警告] 未找到净化钩子 $pythonHook\sitecustomize.py —— mineru 可能因 httpx InvalidURL 失败" -ForegroundColor Yellow
    }

    # ---------- 4. 逐文件解析 ----------
    Write-Host "[3/4] Starting parsing (Backend: vlm-http-client)..." -ForegroundColor Green
    foreach ($file in $Files) {
        Write-Host "------------------------------------------"
        Write-Host "Parsing: $($file.Name)" -ForegroundColor Yellow

        & $CondaPath run -n $EnvName --no-capture-output mineru `
            -p $file.FullName `
            -o $OutputDir `
            -b vlm-http-client `
            -u $ApiUrl

        if ($LASTEXITCODE -ne 0) {
            $hasError = $true
            Write-Host "[Warning] $($file.Name) parsing failed." -ForegroundColor Red
        } else {
            Write-Host "  -> Done." -ForegroundColor Green
        }
    }

} catch {
    $hasError = $true
    Write-Host "`n[Fatal Error] Script interrupted:" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
} finally {
    # 释放 staging 排队锁（独立调用时）
    if ($hasCaseLock) {
        try { $caseMutex.ReleaseMutex() } catch {}
    }
    if ($caseMutex) { $caseMutex.Dispose() }
}

# ---------- 结束提示（不关闭 vLLM） ----------
if ($hasError) {
    Write-Host "`n[Finished] Warnings/errors occurred. See above." -ForegroundColor Red
    Write-Host "Window will close in 8 seconds..." -ForegroundColor Yellow
    Start-Sleep -Seconds 8
} else {
    Write-Host "`n[Success] All files parsed! Window closing..." -ForegroundColor Green
    Start-Sleep -Seconds 3
}