# ==========================================
# MinerU Pro PDF & PPTX Auto-Parsing Tool (No Preprocessing)
# 环境: mineru2607 | 后端: hybrid-engine | GPU: 4070 Ti (ID=0)
# 适用场景: 纯文字 / 标准 PDF，不转图片直接解析
# ==========================================
$ErrorActionPreference = "Stop"
$hasError = $false

try {
    # 1. 路径与基础配置
    $ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $BaseDir = Split-Path $ScriptDir -Parent  

    $InputDir = $BaseDir
    $OutputDir = Join-Path $BaseDir "0_0"

    # Conda 路径
    if (Test-Path "C:\ProgramData\miniconda3\Scripts\conda.exe") {
        $CondaPath = "C:\ProgramData\miniconda3\Scripts\conda.exe"
    } elseif (Get-Command "conda" -ErrorAction SilentlyContinue) {
        $CondaPath = "conda" 
    } else {
        $CondaPath = "C:\ProgramData\miniconda3\Scripts\conda.exe" 
    }

    $EnvName = "mineru2607"
    $env:MINERU_MODEL_SOURCE = "modelscope"   # 可选，国内网络建议保留

    # GPU 绑定到 4070 Ti (nvidia-smi 显示为 GPU 0)
    $env:CUDA_VISIBLE_DEVICES = "0"
    $env:OMP_NUM_THREADS = "1"

    # 创建必要目录
    if (!(Test-Path $InputDir))  { New-Item -ItemType Directory -Path $InputDir | Out-Null }
    if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

    # 2. 收集文件（拖拽或自动扫描）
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

    Write-Host "[1/2] Verifying conda environment '$EnvName'..." -ForegroundColor Magenta
    & $CondaPath run -n $EnvName --no-capture-output python -c "import torch; assert torch.cuda.is_available(), 'CUDA not available'"
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[Error] Environment check failed. Aborting." -ForegroundColor Red
        exit 1
    }

    Write-Host "[2/2] Starting parsing (Backend: hybrid-engine, no preprocessing)..." -ForegroundColor Green

    # 3. 逐文件处理
    foreach ($file in $Files) {
        Write-Host "------------------------------------------"
        Write-Host "Parsing: $($file.Name)" -ForegroundColor Yellow
        
        $TargetFile = $file.FullName

        # ===== 核心解析（无预处理）=====
        $MineruArgs = @(
            "run", "-n", $EnvName,
            "--no-capture-output",
            "mineru",
            "-p", $TargetFile,
            "-o", $OutputDir,
            "-b", "hybrid-engine"
        )
        & $CondaPath $MineruArgs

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
}

# 4. 结束提示
if ($hasError) {
    Write-Host "`n[Finished] Warnings/errors occurred. See above." -ForegroundColor Red
    Write-Host "Window will close in 8 seconds..." -ForegroundColor Yellow
    Start-Sleep -Seconds 8
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[Success] All files parsed! Window closing..." -ForegroundColor Green
    Start-Sleep -Seconds 3
}