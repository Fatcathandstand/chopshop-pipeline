# ==========================================
# 专利审查意见 AI 预处理：极简扁平化、防套娃图床链接自修复 (v8.7 根目录真身提取版)
# + 后台静默防卡死补丁
# + 原版 PDF 跨目录劫持与移动归档
# ==========================================
$ErrorActionPreference = "Stop"
$hasError = $false

try {
    # 1. 路径初始化
    $ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    
    # 判断当前执行位置以锁定根目录 (BaseDir)
    if (Test-Path (Join-Path $ScriptDir "0_0")) {
        $BaseDir = $ScriptDir
    } else {
        $BaseDir = Split-Path $ScriptDir -Parent
    }
    
    $SourceDir = Join-Path $BaseDir "0_0"
    $OutMdDir  = Join-Path $SourceDir "MD"
    $OutPdfDir = Join-Path $SourceDir "PDF"

    if (!(Test-Path $SourceDir)) {
        throw "未找到 0_0 文件夹！请确认文件已经过 MinerU 解析并存放在 0_0 目录中。"
    }

    if (!(Test-Path $OutMdDir))  { New-Item -ItemType Directory -Path $OutMdDir -Force | Out-Null }
    if (!(Test-Path $OutPdfDir)) { New-Item -ItemType Directory -Path $OutPdfDir -Force | Out-Null }

    Write-Host "==========================================" -ForegroundColor Cyan
    Write-Host "开始执行专利文档重命名与双轨归档整理 (指向根目录原版PDF)..." -ForegroundColor Cyan
    Write-Host "根目录: $BaseDir" -ForegroundColor Cyan
    Write-Host "工作目录: $SourceDir" -ForegroundColor Cyan

    # ==========================================
    # 2. 预扫描构建映射链 (跨目录匹配 PDF)
    # ==========================================
    $AllMds  = Get-ChildItem -Path $SourceDir -Filter "*.md" -Recurse -File | Where-Object { 
        $_.FullName -notmatch "\\MD\\" -and $_.FullName -notmatch "\\PDF\\" 
    }

    if ($AllMds.Count -eq 0) {
        Write-Host "`n[Info] 0_0 目录中未检测到任何待处理的新 .md 文件。" -ForegroundColor Yellow
        Start-Sleep -Seconds 2
        exit
    }

    $DocList = @()
    foreach ($md in $AllMds) {
        # 【核心修改点】直接去根目录寻找与 MD 同名的真实原版 PDF
        $expectedPdfPath = Join-Path $BaseDir ($md.BaseName + ".pdf")
        
        if (Test-Path $expectedPdfPath) {
            $pdfFile = Get-Item $expectedPdfPath
        } else {
            # 兼容处理：万一 MinerU 给 md 加了 _origin 后缀
            $cleanName = $md.BaseName -replace "_origin$", ""
            $expectedPdfPathFallback = Join-Path $BaseDir ($cleanName + ".pdf")
            if (Test-Path $expectedPdfPathFallback) {
                $pdfFile = Get-Item $expectedPdfPathFallback
            } else {
                $pdfFile = $null
                Write-Host "[警告] 未能在根目录找到与 $($md.Name) 对应的原始 PDF！" -ForegroundColor Yellow
            }
        }

        $content = Get-Content -Path $md.FullName -Raw -Encoding UTF8
        
        $DocList += [PSCustomObject]@{
            MdFile  = $md
            PdfFile = $pdfFile
            Content = $content
            NewBase = $null
        }
    }

    # ==========================================
    # 3. 核心提取与语素化命名逻辑
    # ==========================================
    foreach ($doc in $DocList) {
        $RawBase = $doc.MdFile.BaseName -replace "^\d{2}\.(本申请_|D\d+_)?", "" -replace "_origin$", ""
        
        if ($doc.MdFile.Name -match "审查意见|驳回决定|复审通知书") {
            $doc.NewBase = "01." + $RawBase
            Write-Host "[匹配] 已定位主审查文档: $($doc.NewBase)" -ForegroundColor Green
        }
    }

    $MainDoc = $DocList | Where-Object { $_.NewBase -like "01.*" } | Select-Object -First 1
    
    if ($MainDoc) {
        $AppNumRegex = "申请号\s*[:：]?\s*([a-zA-Z0-9\.]{8,16})"
        if ($MainDoc.Content -match $AppNumRegex) {
            $AppNum = $matches[1]
            $CleanAppNum = $AppNum -replace "\.", ""
            $CoreAppNum = if ($CleanAppNum.Length -ge 10) { $CleanAppNum.Substring(0,10) } else { $CleanAppNum }
            Write-Host "[解析] 提取到本案申请号特征: $CoreAppNum" -ForegroundColor Yellow

            foreach ($doc in $DocList) {
                if ($null -eq $doc.NewBase) {
                    $cleanContent = $doc.Content -replace "\.", ""
                    if ($doc.MdFile.Name -match "本申请" -or $cleanContent -match $CoreAppNum) {
                        $RawBase = $doc.MdFile.BaseName -replace "^\d{2}\.(本申请_|D\d+_)?", "" -replace "_origin$", ""
                        $CleanName = $RawBase -replace "本申请", "" -replace "^[\s_]+", ""
                        $doc.NewBase = "02.本申请_" + $CleanName
                        Write-Host "        已标记本申请文档: $($doc.NewBase)" -ForegroundColor Green
                    }
                }
            }
        }

        $DRegex = "(?:对比文件|D)\s*(\d+)[^A-Za-z0-9]*([A-Za-z]{2}\s*[0-9]+\s*[A-Za-z0-9]*)"
        $MatchesD = [regex]::Matches($MainDoc.Content, $DRegex)
        $ContrastIndex = 3
        $FoundPubNums = @{}

        foreach ($m in $MatchesD) {
            $PubNum = $m.Groups[2].Value -replace "\s", ""
            if (-not $FoundPubNums.ContainsKey($PubNum)) {
                $FoundPubNums[$PubNum] = $true
                Write-Host "[解析] 提取到对比文件公开号: $PubNum" -ForegroundColor Yellow

                foreach ($doc in $DocList) {
                    if ($null -eq $doc.NewBase) {
                        if ($doc.MdFile.Name -match $PubNum) {
                            $RawBase = $doc.MdFile.BaseName -replace "^\d{2}\.(本申请_|D\d+_)?", "" -replace "_origin$", ""
                            $CleanName = $RawBase -replace "^D\d+[\s_]*", ""
                            $DxNum = $ContrastIndex - 2
                            $doc.NewBase = ("{0:D2}.D{1}_" -f $ContrastIndex, $DxNum) + $CleanName
                            Write-Host "        已标记对比文件: $($doc.NewBase)" -ForegroundColor Green
                            $ContrastIndex++
                        }
                    }
                }
            }
        }
    }

    foreach ($doc in $DocList) {
        if ($null -eq $doc.NewBase) {
            $RawBase = $doc.MdFile.BaseName -replace "^\d{2}\.(本申请_|D\d+_)?", "" -replace "_origin$", ""
            $doc.NewBase = $RawBase
        }
    }

    # ==========================================
    # 4. 执行原版 PDF 移动、图片同级平铺与 Markdown 链接修复
    # ==========================================
    Write-Host "`n[执行] 开始双轨分流处理 (移动根目录PDF) 与图床链接自修复..." -ForegroundColor Cyan
    $MdCount  = 0
    $PdfCount = 0

    foreach ($doc in $DocList) {
        $MdContent = $doc.Content
        
        # --- 解析 MD 内容，提取并建立【图片 Hash】对应【图号】的字典 ---
        $FigMap = @{}
        $RegexFig = '(?s)!\[[^\]]*\]\(([^)]+)\)\s*(?:<details>(?:(?!<\/details>).)*<\/details>\s*)?图\s*(\d+)'
        $MatchesFig = [regex]::Matches($MdContent, $RegexFig)

        foreach ($m in $MatchesFig) {
            $imgPath = $m.Groups[1].Value
            $figNum = [int]$m.Groups[2].Value
            
            $imgFileName = Split-Path $imgPath -Leaf
            if ($imgFileName -match "([a-fA-F0-9]{32,}\.(jpg|png|jpeg))$") {
                $hashKey = $matches[1]
            } else {
                $hashKey = $imgFileName
            }
            $FigMap[$hashKey] = "{0:D2}" -f $figNum
        }
        
        # 【核心修改点】使用 Move-Item 将根目录的真实 PDF 移动进来并改名
        if ($doc.PdfFile) {
            $TargetPdfName = $doc.NewBase + ".pdf"
            Move-Item -Path $doc.PdfFile.FullName -Destination (Join-Path $OutPdfDir $TargetPdfName) -Force
            $PdfCount++
        }

        $Images = Get-ChildItem -Path $doc.MdFile.DirectoryName -Include "*.png", "*.jpg", "*.jpeg" -Recurse -File | Where-Object { 
            $_.FullName -notmatch "\\MD\\" -and $_.FullName -notmatch "\\PDF\\" 
        }
        
        foreach ($img in $Images) {
            if (Test-Path $img.FullName) {
                $CleanImgName = $img.Name
                if ($CleanImgName -match "([a-fA-F0-9]{32,}\.(jpg|png|jpeg))$") {
                    $CleanImgName = $matches[1]
                }
                
                if ($FigMap.ContainsKey($CleanImgName)) {
                    $FigStr = "_图" + $FigMap[$CleanImgName]
                } else {
                    $FigStr = "" 
                }
                
                $NewImgName = $doc.NewBase + $FigStr + "_" + $CleanImgName
                
                Copy-Item -Path $img.FullName -Destination (Join-Path $OutMdDir $NewImgName) -Force
                
                $CleanEscaped = [regex]::Escape($CleanImgName)
                $MdPattern = "!\[([^\]]*)\]\([^)]*$CleanEscaped\)"
                $MdContent = [regex]::Replace($MdContent, $MdPattern, "![`$1]($NewImgName)")
                
                $HtmlPattern = "(<img[^>]+src=`")[^`"]*$CleanEscaped(`"[^>]*>)"
                $MdContent = [regex]::Replace($MdContent, $HtmlPattern, "`${1}$NewImgName`$2")
            }
        }
        
        $TargetMdName = $doc.NewBase + ".md"
        $TargetMdPath = Join-Path $OutMdDir $TargetMdName
        [System.IO.File]::WriteAllText($TargetMdPath, $MdContent, [System.Text.Encoding]::UTF8)
        $MdCount++
    }

    Write-Host "分流完成: 提取并链接修复 $MdCount 个 Markdown -> 0_0\MD\" -ForegroundColor Green
    Write-Host "        移动并排序 $PdfCount 个原版 PDF  -> 0_0\PDF\" -ForegroundColor Green

    # ==========================================
    # 5. 安全清理
    # ==========================================
    Write-Host "`n[清理] 正在排查并清理 MinerU 碎片，安全的归档将被保留..." -ForegroundColor Cyan
    
    Add-Type -AssemblyName Microsoft.VisualBasic
    
    # 仅清理 0_0 目录下的冗余内容，完美避开 MD 和 PDF 文件夹
    $ItemsToClean = Get-ChildItem -Path $SourceDir | Where-Object { $_.Name -ne "MD" -and $_.Name -ne "PDF" }
    
    foreach ($item in $ItemsToClean) {
        if ($item.PSIsContainer) {
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($item.FullName, [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs, [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
        } else {
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($item.FullName, [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs, [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
        }
    }
    
    Write-Host "清理完成: 案发现场已转移至回收站，0_0 目录现已完全纯净！" -ForegroundColor Green

} catch {
    $hasError = $true
    Write-Host "`n[严重错误] 脚本执行中断:" -ForegroundColor Red 
    Write-Host $_.Exception.Message -ForegroundColor Red 
}

# ==========================================
# 结尾处理
# ==========================================
if ($hasError) {
    Write-Host "`n[处理结束] 执行中出现报错，请查看上方红色日志。" -ForegroundColor Red
    Write-Host "为了保证主控台流水线不中断，窗口将在 8 秒后自动放行..." -ForegroundColor Yellow
    Start-Sleep -Seconds 8
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[成功] 根目录 PDF 移动与重命名、图床自愈、彻底清理全部完成！" -ForegroundColor Green
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 2
}