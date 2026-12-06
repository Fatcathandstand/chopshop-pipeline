# ==========================================
# ChopShop Atomic Pipeline - Step 1: MD to DOCX Converter
# 纯净版：自动优先选取 _fixed.md，转为 docx 并输出
# ==========================================

# 【新增修复】强制控制台和 PowerShell 管道使用 UTF-8 编码，防止 Pandoc 输出中文路径时崩溃
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$hasError = $false

# 1. 环境与路径配置
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }

# 【修改1】获取上一级目录
$ParentDir = Split-Path $ScriptDir -Parent

# 【修改2】设定工作目录（寻找MD文件和输出DOCX的地方）
# 假设你的意思：MD文件直接放在上一级目录中
$WorkDir = $ParentDir
# 如果你的意思是：上一级目录里还有一个专门叫 "MD" 的文件夹存放文件，请在前面加个 # 注释掉上一行，并取消下面这行的注释：
# $WorkDir = Join-Path $ParentDir "MD"

# 【修改3】锁定 pandoc.exe 在脚本自身所在的目录寻找
$RelativePandoc = Join-Path $ScriptDir "pandoc.exe"

if (Test-Path $RelativePandoc) {
    $Pandoc = $RelativePandoc
} elseif (Get-Command "pandoc" -ErrorAction SilentlyContinue) {
    $Pandoc = "pandoc" 
} else {
    Write-Host "[ERROR] Pandoc not found! Checked path: $RelativePandoc" -ForegroundColor Red
    Read-Host "Press Enter to exit..."
    exit
}

# 2. 文件筛选
$FilesToProcess = New-Object System.Collections.ArrayList

if ($args.Count -gt 0) {
    Write-Host "[START] Processing dragged files..." -ForegroundColor Cyan
    foreach ($arg in $args) {
        $item = Get-Item $arg
        if ($item.Extension -eq '.md') {
            $FilesToProcess.Add($item) | Out-Null
        }
    }
} else {
    # 检查工作目录是否存在
    if (-not (Test-Path $WorkDir)) {
        Write-Host "[ERROR] Target directory does not exist: $WorkDir" -ForegroundColor Red
        Read-Host "Press Enter to exit..."
        exit
    }

    Write-Host "[START] Scanning for valid markdown files in: $WorkDir" -ForegroundColor Cyan
    
    # 扫描指定工作目录的 md 文件
    $AllMdFiles = Get-ChildItem -Path $WorkDir -Filter "*.md" -Depth 0
    
    # 收集所有包含 _fixed 版本的基名，用于后续排除原文件
    $fixedBaseNames = @()
    foreach ($f in $AllMdFiles) {
        if ($f.Name -match "_fixed\.md$") {
            $fixedBaseNames += ($f.Name -replace "_fixed\.md$", "")
        }
    }

    foreach ($f in $AllMdFiles) {
        # 跳过可能遗留的过渡文件
        if ($f.Name -match "_(washed|prewashed)\.md$") { continue }
        
        if ($f.Name -match "_fixed\.md$") {
            # 如果是 fix 文件，直接加入处理队列
            $FilesToProcess.Add($f) | Out-Null
        } else {
            # 如果是普通 md 文件，检查它是否有对应的 _fixed 版本
            $baseName = $f.BaseName
            if ($fixedBaseNames -notcontains $baseName) {
                # 没有对应的 fix 版本，才处理原版
                $FilesToProcess.Add($f) | Out-Null
            } else {
                Write-Host "  -> Skipping original [$($f.Name)] because _fixed version exists." -ForegroundColor DarkGray
            }
        }
    }
}

if ($FilesToProcess.Count -eq 0) {
    Write-Host "[WARN] No valid markdown files found in $WorkDir!" -ForegroundColor Yellow
    Start-Sleep -Seconds 2
    exit
}

# ==========================================
# 3. Pandoc 转换阶段
# ==========================================
foreach ($file in $FilesToProcess) {
    
    $cleanBaseName = $file.BaseName -replace "_fixed$", ""
    
    # 【修改4】将生成的 DOCX 输出到 MD 文件所在的那个工作目录
    $outName = Join-Path $WorkDir ($cleanBaseName + ".docx")
    
    Write-Host "------------------------------------------"
    Write-Host "[PROCESS] Converting: $($file.Name)" -ForegroundColor Cyan
    
    Set-Location -LiteralPath $file.DirectoryName
    
    Write-Host "  -> Running Pandoc..." -ForegroundColor DarkGray
    
    # 【新增修复】在 -f 参数中加入 -yaml_metadata_block，强制忽略 --- 导致的解析错误
    $pandocArgs = @(
        $file.FullName,
        "-f", "markdown-yaml_metadata_block+hard_line_breaks",
        "--columns=10000",
        "-o", $outName
    )
    
    & $Pandoc @pandocArgs
    
    if ($?) {
        Write-Host "  -> Pandoc Success! Saved to: $(Split-Path $outName -Parent)" -ForegroundColor Green
        
        # ==========================================
        # 【新增功能】通过本机 Word COM 对象为表格添加边线及修复表格宽度
        # ==========================================
        Write-Host "  -> Formatting tables via MS Word..." -ForegroundColor DarkGray
        try {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false # 保持后台静默运行
            
            # 获取绝对路径，COM 对象需要完整的绝对路径才能正确打开文件
            $absOutName = (Resolve-Path $outName).Path
            $doc = $word.Documents.Open($absOutName)
            
            if ($doc.Tables.Count -gt 0) {
                foreach ($table in $doc.Tables) {
                    # 1. 开启表格的默认边框线（网格线）
                    $table.Borders.Enable = 1
                    
                    # 2. 【核心修复】解决表格列宽变窄挤成一列的问题
                    # 开启允许表格自动调整大小
                    $table.AllowAutoFit = $true
                    
                    # 调用 AutoFitBehavior(2) 对应 wdAutoFitWindow，使表格自动铺满页面宽度
                    # (注：如果希望表格只包裹文字，可将其改为 AutoFitBehavior(1) 对应 wdAutoFitContent)
                    $table.AutoFitBehavior(2)
                }
                Write-Host "  -> Applied borders and fixed widths to $($doc.Tables.Count) table(s)." -ForegroundColor Green
            }
            
            $doc.Save()
            $doc.Close()
            $word.Quit()
            
            # 释放 COM 对象句柄，防止后台残留 WINWORD.EXE 进程
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        } catch {
            Write-Host "  -> [WARN] Failed to apply MS Word formatting. Make sure Word is installed and not locking the file." -ForegroundColor Yellow
            if ($word) { 
                try { $word.Quit() } catch {} 
            }
        }
        # ==========================================

    } else {
        $hasError = $true 
        Write-Host "  -> [ERROR] Pandoc failed for $($file.Name)." -ForegroundColor Red
    }
}

# 4. 结束反馈
if ($hasError) {
    Read-Host "`n[WARN] Completed with errors. Check the logs above. Press Enter to close..."
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[SUCCESS] Step 1: MD to DOCX completed successfully!" -ForegroundColor Green
    Write-Host "Output Directory: $WorkDir"
    Write-Host "Closing in 1 second..." -ForegroundColor Green
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 1
}