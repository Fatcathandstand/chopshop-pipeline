# ==========================================
# MinerU Pro PDF & PPTX Auto-Parsing Tool
# 环境: mineru2607 | 后端: hybrid-engine | GPU: 4070 Ti (ID=0)
# 策略: 先转图片 PDF 再解析，避免复杂 PDF 崩溃
# ==========================================
$ErrorActionPreference = "Stop"
$hasError = $false

try {
    # 1. 路径与基础配置
    $ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $BaseDir = Split-Path $ScriptDir -Parent  

    $InputDir = $BaseDir
    $OutputDir = Join-Path $BaseDir "0_0"
    $TempDir = Join-Path $BaseDir "temp"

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
    if (!(Test-Path $TempDir))   { New-Item -ItemType Directory -Path $TempDir | Out-Null }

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

    Write-Host "[2/2] Starting parsing (Backend: hybrid-engine)..." -ForegroundColor Green

    # 3. 逐文件处理
    foreach ($file in $Files) {
        Write-Host "------------------------------------------"
        Write-Host "Parsing: $($file.Name)" -ForegroundColor Yellow
        
        $TargetFile = $file.FullName
        $IsTempFile = $false

        # ===== PDF 图片预处理（解决复杂 PDF 崩溃问题）=====
        if ($file.Extension -match "\.pdf$") {
            Write-Host "  -> Preprocessing PDF to Image-PDF (300 DPI)..." -ForegroundColor Cyan
            $TempPdf = Join-Path $TempDir $file.Name
            $LogFile = Join-Path $TempDir "py_error.log"
            if (Test-Path $LogFile) { Remove-Item $LogFile -Force }

            $SafeTarget = $TargetFile.Replace("\", "\\")
            $SafeTemp = $TempPdf.Replace("\", "\\")
            $SafeLog = $LogFile.Replace("\", "\\")

            $PythonCode = @"
import sys, traceback, codecs
log_file = r"$SafeLog"
def write_error(msg):
    with codecs.open(log_file, 'w', 'utf-8') as f: f.write(msg)

try:
    import fitz
except ImportError:
    write_error("ImportError: PyMuPDF not installed. Run: pip install PyMuPDF")
    sys.exit(1)

try:
    doc = fitz.open(r"$SafeTarget")
    out_doc = fitz.open()
    for page in doc:
        pix = page.get_pixmap(dpi=300)
        out_page = out_doc.new_page(width=page.rect.width, height=page.rect.height)
        out_page.insert_image(out_page.rect, stream=pix.tobytes("png"))
    out_doc.save(r"$SafeTemp")
    out_doc.close()
    doc.close()
except Exception as e:
    write_error("Python crash:\n" + traceback.format_exc())
    sys.exit(1)
"@
            $PreprocessScriptPath = Join-Path $TempDir "pdf_to_img.py"
            [System.IO.File]::WriteAllText($PreprocessScriptPath, $PythonCode, [System.Text.Encoding]::UTF8)

            & $CondaPath run -n $EnvName --no-capture-output python $PreprocessScriptPath

            if (Test-Path $LogFile) {
                Write-Host "`n！！！ Python Error ！！！" -ForegroundColor Red
                Get-Content $LogFile | Write-Host -ForegroundColor Red
                Remove-Item $LogFile -Force
            }

            if ($LASTEXITCODE -eq 0 -and (Test-Path $TempPdf)) {
                $TargetFile = $TempPdf
                $IsTempFile = $true
                Write-Host "  -> Preprocessing successful." -ForegroundColor Green
            } else {
                Write-Host "  -> [Warning] Preprocessing failed. Using original file." -ForegroundColor DarkYellow
            }
        }

        # ===== 核心解析 =====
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

        # 清理临时图片 PDF
        if ($IsTempFile -and (Test-Path $TargetFile)) {
            Remove-Item -Path $TargetFile -Force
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