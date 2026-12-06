# ==========================================
# Pandoc Word-to-Markdown Inverse Extraction Script (Portable Edition)
# ==========================================

$hasError = $false # 【新增】设立报错标记
$WordApp = $null   # 【新增】初始化 Word COM 对象变量

# 1. Environment and Path Configuration (Portable Mode using $PSScriptRoot)
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$BaseDir = Split-Path $ScriptDir -Parent    
    
$InputDir = $BaseDir
$OutputDir = Join-Path $BaseDir "0_0"

$RelativePandoc = Join-Path $BaseDir "Tools\pandoc.exe"
if (Test-Path $RelativePandoc) {
    $Pandoc = $RelativePandoc
} elseif (Get-Command "pandoc" -ErrorAction SilentlyContinue) {
    $Pandoc = "pandoc" 
} else {
    $Pandoc = $RelativePandoc 
}

if (!(Test-Path $InputDir))  { New-Item -ItemType Directory -Path $InputDir | Out-Null }
if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

# 2. Logic: Drag & Drop vs. Batch Scanning
$Files = @()
if ($args.Count -gt 0) {
    # 【修改】拖拽时过滤出 .doc 和 .docx 文件
    $Files = $args | Get-Item | Where-Object { $_.Extension -match '^\.docx?$' }
    Write-Host "[START] Processing $($Files.Count) dragged Word files..." -ForegroundColor Cyan
} else {
    # 【修改】改为扫描同时支持 .doc 和 .docx
    Write-Host "[START] Scanning $InputDir for .doc and .docx files..." -ForegroundColor Cyan
    $Files = Get-ChildItem -Path $InputDir | Where-Object { $_.Extension -match '^\.docx?$' }
}

if ($Files.Count -eq 0) {
    Write-Host "[INFO] No Word files (.doc/.docx) found in $InputDir ." -ForegroundColor Yellow
    Start-Sleep -Seconds 1
    exit
}

# 3. Execution Loop
try {
    foreach ($file in $Files) {
        $isTempDocx = $false
        $currentFile = $file

        # 【新增】如果是老的 .doc 文件，自动转为 .docx
        if ($file.Extension -eq ".doc") {
            Write-Host "------------------------------------------"
            Write-Host "Converting legacy .doc to .docx: $($file.Name)" -ForegroundColor Magenta
            
            # 采用延迟加载机制：只有遇到 .doc 时才在后台打开 Word，避免纯 .docx 运行时浪费资源
            if ($null -eq $WordApp) {
                $WordApp = New-Object -ComObject Word.Application
                $WordApp.Visible = $false
            }
            
            # 计算生成的 .docx 路径
            $DocxPath = [System.IO.Path]::ChangeExtension($file.FullName, ".docx")
            
            # 调用 Word 静默转换
            $doc = $WordApp.Documents.Open($file.FullName)
            $doc.SaveAs($DocxPath, 16) # 16 代表 wdFormatXMLDocument (即标准 docx)
            $doc.Close()
            
            # 将当前处理指针转向新生成的 .docx
            $currentFile = Get-Item $DocxPath
            $isTempDocx = $true
        }

        # 后续针对 docx 的提取逻辑不变
        $FileBaseName = $currentFile.BaseName
        $TargetFolder = Join-Path $OutputDir $FileBaseName
        
        if (!(Test-Path $TargetFolder)) { New-Item -ItemType Directory -Path $TargetFolder | Out-Null }
        
        $OutputMD = Join-Path $TargetFolder ($FileBaseName + ".md")

        Write-Host "------------------------------------------"
        Write-Host "Extracting: $($currentFile.Name)" -ForegroundColor Yellow
        
        & $Pandoc -f docx -t markdown --extract-media="$TargetFolder" "`"$($currentFile.FullName)`"" -o "`"$OutputMD`""
        
        if ($LASTEXITCODE -ne 0 -and $LASTEXITCODE -ne $null) {
            throw "Pandoc 转换失败，错误代码: $LASTEXITCODE"
        }

        # 【新增】如果这个 .docx 是我们临时转出来的，提取完就把它删掉，不留垃圾
        if ($isTempDocx -and (Test-Path $currentFile.FullName)) {
            Remove-Item $currentFile.FullName -Force
            Write-Host "Cleaned up temporary .docx file." -ForegroundColor DarkGray
        }
    }
} catch {
    $hasError = $true 
    Write-Host "`n[ERROR] Extraction failed:" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
} finally {
    # 【新增】确保无论成功还是报错，都在最后彻底关闭 Word 后台进程，防止内存泄漏
    if ($null -ne $WordApp) {
        $WordApp.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($WordApp) | Out-Null
        Remove-Variable WordApp -ErrorAction SilentlyContinue
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

# ==========================================
# 智能退出逻辑判断
# ==========================================
if ($hasError) {
    Read-Host "`n请查看上方报错，按回车键关闭窗口..."
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[成功] Word 提取完成！窗口将在 1 秒后自动关闭..." -ForegroundColor Green
    Write-Host "Packages saved to: $OutputDir"
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 1
}