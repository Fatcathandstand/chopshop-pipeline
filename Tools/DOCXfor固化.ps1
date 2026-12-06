# ==========================================
# ChopShop Pipeline: DOCX Comments & Revisions to Inline Text -> MD (AI 终极喂料版)
# ==========================================

$hasError = $false 

# 1. Environment and Path Configuration
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$BaseDir = Split-Path $ScriptDir -Parent  
$InputDir = $BaseDir
$OutputDir = Join-Path $BaseDir "0_0"

if (!(Test-Path $InputDir))  { New-Item -ItemType Directory -Path $InputDir | Out-Null }
if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

# 2. File Selection (排除 ~$ 开头的 Word 临时锁死文件)
if ($args.Count -gt 0) {
    $Files = $args | Get-Item | Where-Object { $_.Name -notmatch '^\~\$' -and $_.Extension -match '^\.docx?$' }
    Write-Host "[START] Processing $($Files.Count) dragged files..." -ForegroundColor Cyan
} else {
    Write-Host "[START] Scanning directory: $InputDir" -ForegroundColor Cyan
    $Files = Get-ChildItem -Path $InputDir -File | Where-Object { $_.Name -notmatch '^\~\$' -and $_.Extension -match '^\.docx?$' }
}

if ($Files.Count -eq 0) {
    Write-Host "[WARN] No valid Word files (.doc / .docx) found! (Ignored hidden temp files)" -ForegroundColor Yellow
    Start-Sleep -Seconds 2
    exit
}

# ==========================================
# 智能探测 Pandoc 
# ==========================================
$hasPandoc = $false
$pandocLocalPath = Join-Path $ScriptDir "pandoc.exe"
$PandocCmd = ""

if (Test-Path -LiteralPath $pandocLocalPath) {
    $hasPandoc = $true
    $PandocCmd = $pandocLocalPath
    Write-Host "[INFO] 探测到便携版 Pandoc: $pandocLocalPath" -ForegroundColor Green
} elseif (Get-Command "pandoc" -ErrorAction SilentlyContinue) {
    $hasPandoc = $true
    $PandocCmd = "pandoc"
    Write-Host "[INFO] 探测到系统全局 Pandoc" -ForegroundColor Green
} else {
    Write-Host "`n[警告] 未检测到 Pandoc！" -ForegroundColor Red
    Write-Host "无法将文档转为 Markdown。脚本将降级输出带有标签的 DOCX 文件。" -ForegroundColor Yellow
}

# ==========================================
# PHASE A: Word COM Automation 
# ==========================================
Write-Host "`n------------------------------------------"
Write-Host "[START] Booting Word Application..." -ForegroundColor Cyan

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0 
    $word.Options.BackgroundSave = $false 
    $word.Options.WarnBeforeSavingPrintingSendingMarkup = $false

    foreach ($file in $Files) {
        Write-Host "------------------------------------------"
        Write-Host "[PROCESS] File: $($file.Name)"
        
        $outDocxName = $file.BaseName + "-固化中间件.docx"
        $outDocxPath = Join-Path $OutputDir $outDocxName
        
        if (Test-Path $outDocxPath) { Remove-Item $outDocxPath -Force -ErrorAction Stop }
        
        $tempSandbox = Join-Path $OutputDir ("~temp_" + $file.Name)
        Copy-Item $file.FullName -Destination $tempSandbox -Force -ErrorAction Stop
        
        Write-Host "  -> Opening file in background sandbox..." -ForegroundColor DarkGray
        if ($file.Extension -eq ".doc") {
            Write-Host "  -> 识别到老旧 .doc 格式，提取后将自动升级为标准 .docx 交给 Pandoc..." -ForegroundColor Magenta
        }

        $doc = $word.Documents.Open($tempSandbox)
        $doc.TrackRevisions = $false

        # ==========================================
        # [Task 1: Process and Freeze Tracked Changes/Revisions]
        # ==========================================
        $revsCount = $doc.Revisions.Count
        if ($revsCount -gt 0) {
            Write-Host "  -> [开始] 准备固化 $revsCount 个修订记录..." -ForegroundColor Yellow
            
            for ($i = $revsCount; $i -ge 1; $i--) {
                Write-Host "     - 处理修订 [$i / $revsCount]..." -NoNewline -ForegroundColor DarkGray
                try {
                    $rev = $doc.Revisions.Item($i)
                    if ($rev.Type -eq 1) { 
                        $rng = $rev.Range
                        $rev.Accept() 
                        $rng.InsertBefore("〖INSERT: ")
                        $rng.InsertAfter("〗")
                        Write-Host " OK (Insert)" -ForegroundColor Green
                    } 
                    elseif ($rev.Type -eq 2) { 
                        $text = $rev.Range.Text
                        if ([string]::IsNullOrWhiteSpace($text)) { $text = "[复杂对象删除]" }
                        $startIdx = $rev.Range.Start
                        $rev.Reject() 
                        $rng = $doc.Range($startIdx, $startIdx + $text.Length)
                        $rng.Text = "〖DELETE: " + $text + "〗"
                        Write-Host " OK (Delete)" -ForegroundColor Green
                    } 
                    else {
                        $type = $rev.Type
                        $rev.Accept() 
                        Write-Host " OK (Type: $type)" -ForegroundColor Green
                    }
                    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rev) | Out-Null
                } catch {
                    Write-Host " FAIL: $($_.Exception.Message)" -ForegroundColor Red
                    $hasError = $true
                }
            }
            Write-Host "  -> [完成] 修订固化结束。" -ForegroundColor Cyan
        }

        # ==========================================
        # [Task 2: Process and Inline Comments]
        # ==========================================
        Write-Host "  -> [探针] 正在扫描文档批注..." -ForegroundColor DarkGray
        $commentsCount = $doc.Comments.Count
        if ($commentsCount -gt 0) {
            Write-Host "  -> [开始] 准备固化 $commentsCount 个批注..." -ForegroundColor Yellow
            for ($i = $commentsCount; $i -ge 1; $i--) {
                Write-Host "     - 处理批注 [$i / $commentsCount]..." -NoNewline -ForegroundColor DarkGray
                try {
                    $cmt = $doc.Comments.Item($i)
                    $text = $cmt.Range.Text -replace "`r", " " -replace "`n", ""
                    $rng = $cmt.Scope
                    $rng.Collapse(0) 
                    $rng.InsertAfter("〔COMMENT: $text〕")
                    $len = ("〔COMMENT: $text〕").Length
                    $rng.MoveEnd(1, $len) 
                    $cmt.Delete() 
                    Write-Host " OK" -ForegroundColor Green
                    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($cmt) | Out-Null
                } catch {
                    Write-Host " FAIL: $($_.Exception.Message)" -ForegroundColor Red
                    $hasError = $true
                }
            }
            Write-Host "  -> [完成] 批注固化结束。" -ForegroundColor Cyan
        } else {
            Write-Host "  -> [完成] 本文档无批注，跳过处理。" -ForegroundColor Cyan
        }

        # ==========================================
        # 安全退出沙箱与强力清理（绕过 SaveAs 死亡陷阱）
        # ==========================================
        if ($file.Extension -match "\.docx$") {
            Write-Host "  -> [探针] 原文件为标准 DOCX，使用绝对安全的直接保存 (Save) 以避开另存为死锁..." -ForegroundColor DarkGray
            $doc.Save()
        } else {
            Write-Host "  -> [探针] 原文件为老旧 DOC，正尝试通过 SaveAs2 升级格式..." -ForegroundColor DarkGray
            $doc.SaveAs2($outDocxPath, 16)
        }
        
        Write-Host "  -> [探针] 写入成功，准备执行 Close 关闭沙箱..." -ForegroundColor DarkGray
        $doc.Close(0)
        
        Write-Host "  -> [探针] 文档已关闭，正在释放内存与文件句柄..." -ForegroundColor DarkGray
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null
        $doc = $null
        Start-Sleep -Milliseconds 800 
        
        Write-Host "  -> [探针] 正在处理临时沙箱文件映射..." -ForegroundColor DarkGray
        if ($file.Extension -match "\.docx$") {
            # 因为是直接保存，沙箱文件本体就是处理好的结果。直接将其重命名为中间件名称。
            Rename-Item -Path $tempSandbox -NewName $outDocxName -Force -ErrorAction Stop
        } else {
            # 如果是 .doc，另存为已经产生了新的中间件，直接删除老旧的临时沙箱即可。
            if (Test-Path $tempSandbox) { Remove-Item $tempSandbox -Force -ErrorAction Stop }
        }
        Write-Host "  -> [探针] 文件结构映射完毕！" -ForegroundColor DarkGray
        
        # ==========================================
        # PHASE B: 赛博转译 (Pandoc DOCX -> MD) 带图片提取
        # ==========================================
        if ($hasPandoc) {
            $mdName = $file.BaseName + "-固化.md"
            $mdPath = Join-Path $OutputDir $mdName
            $mediaDir = Join-Path $OutputDir ($file.BaseName + "-附图")
            
            Write-Host "  -> [Pandoc] 正在提取纯文本与附图，转译为 Markdown..." -ForegroundColor Magenta
            
            $pandocArgs = @(
                $outDocxPath,
                "-f", "docx",
                "-t", "markdown",
                "--wrap=none",
                "--extract-media=$mediaDir",
                "-o", $mdPath
            )
            & $PandocCmd $pandocArgs
            
            if ($LASTEXITCODE -eq 0 -and (Test-Path $mdPath)) {
                Remove-Item $outDocxPath -Force -ErrorAction Stop
                Write-Host "  -> 成功！已生成极客投喂版: $mdName" -ForegroundColor Green
            } else {
                Write-Host "  -> [报错] Pandoc 转换失败，已保留原 DOCX 文件以供排查。" -ForegroundColor Red
                $hasError = $true
            }
        } else {
            $finalDocxName = $file.BaseName + "-固化.docx"
            $finalDocxPath = Join-Path $OutputDir $finalDocxName
            if (Test-Path $finalDocxPath) { Remove-Item $finalDocxPath -Force -ErrorAction Stop }
            Rename-Item -Path $outDocxPath -NewName $finalDocxName -Force -ErrorAction Stop
            Write-Host "  -> 无 Pandoc，降级固化完成！已保存为: $finalDocxName" -ForegroundColor Green
        }
    }
} catch {
    $hasError = $true 
    Write-Host "`n[ERROR] 自动化流程发生致命异常:" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
} finally {
    if ($word -ne $null) {
        $word.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
        $word = $null
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# ==========================================
# 智能退出逻辑判断
# ==========================================
if ($hasError) {
    Write-Host "`n==========================================" -ForegroundColor Red
    Write-Host "[警告] 处理过程中出现异常或产生了无法清理的缓存文件！" -ForegroundColor Red
    Write-Host "==========================================" -ForegroundColor Red
    Read-Host "请向上滚动查看具体的红色报错信息，按 [Enter] 键关闭窗口..."
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[成功] 降维转换完美结束！没有留下任何临时文件垃圾。" -ForegroundColor Green
    Write-Host "窗口将在 5 秒后自动关闭..." -ForegroundColor Green
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 5
}