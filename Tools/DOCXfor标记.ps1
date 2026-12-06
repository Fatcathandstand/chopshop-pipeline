# ==========================================
# ChopShop Pipeline: DOCX Auto Reference Signs (专利附图自动标记)
# ==========================================

$hasError = $false

# 1. 基础环境设置
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$BaseDir = Split-Path $ScriptDir -Parent  
$InputDir = $BaseDir
$OutputDir = Join-Path $BaseDir "0_0"

if (!(Test-Path $InputDir))  { New-Item -ItemType Directory -Path $InputDir | Out-Null }
if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

if ($args.Count -gt 0) {
    $Files = $args | Get-Item | Where-Object { $_.Extension -match '^\.docx?$' }
    Write-Host "[START] Processing $($Files.Count) dragged files..." -ForegroundColor Cyan
} else {
    Write-Host "[START] Scanning directory: $InputDir" -ForegroundColor Cyan
    $Files = Get-ChildItem -Path $InputDir -File | Where-Object { $_.Extension -match '^\.docx?$' }
}

if ($Files.Count -eq 0) {
    Write-Host "[WARN] No Word files (.doc / .docx) found!" -ForegroundColor Yellow
    Start-Sleep -Seconds 1
    exit
}

$wshell = New-Object -ComObject Wscript.Shell

Write-Host "`n------------------------------------------"
Write-Host "[START] Booting Word Application..." -ForegroundColor Cyan

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false 
    $word.DisplayAlerts = 0 
    
    # 【镇狱手段 1】：强制关闭一切可能引起卡顿的后台驻留服务
    $word.Options.CheckSpellingAsYouType = $false
    $word.Options.CheckGrammarAsYouType = $false
    $word.Options.BackgroundSave = $false

    foreach ($file in $Files) {
        Write-Host "------------------------------------------"
        Write-Host "[PROCESS] File: $($file.Name)"
        
        $outDocxName = $file.BaseName + "-自动标号.docx"
        $outPath = Join-Path $OutputDir $outDocxName
        
        if (Test-Path $outPath) { Remove-Item $outPath -Force }
        
        $tempPath = Join-Path $OutputDir ("~temp_" + $file.Name)
        Copy-Item $file.FullName -Destination $tempPath -Force
        
        Write-Host "  -> 正在后台打开文件..." -ForegroundColor DarkGray

        $doc = $word.Documents.Open($tempPath)
        
        $pClaimsStart = $null; $pClaimsEnd = $null
        $pMarkStart = $null; $pDescStart = $null; $pDescEnd = $null
        
        foreach ($p in $doc.Paragraphs) {
            $t = $p.Range.Text -replace "\s+",""
            if ($t -match "权利要求书$") { $pClaimsStart = $p }
            elseif ($t -match "^说明书$") { $pClaimsEnd = $p }
            elseif ($t -match "附图标记说明") { $pMarkStart = $p }
            elseif ($t -match "^具体实施方式") { $pDescStart = $p }
            elseif ($t -match "^说明书附图") { $pDescEnd = $p }
        }

        if (-not $pMarkStart) {
            Write-Host "  [跳过] 未找到“附图标记说明”章节！请确认文档格式。" -ForegroundColor Yellow
            $doc.Close(0)
            if (Test-Path $tempPath) { Remove-Item $tempPath -Force }
            continue
        }

        $doc.Bookmarks.Add("BmClaimsStart", $pClaimsStart.Range) | Out-Null
        $doc.Bookmarks.Add("BmClaimsEnd", $pClaimsEnd.Range) | Out-Null
        $doc.Bookmarks.Add("BmMarkStart", $pMarkStart.Range) | Out-Null
        $doc.Bookmarks.Add("BmDescStart", $pDescStart.Range) | Out-Null
        
        if ($pDescEnd) {
            $doc.Bookmarks.Add("BmDescEnd", $pDescEnd.Range) | Out-Null
        } else {
            $doc.Bookmarks.Add("BmDescEnd", $doc.Paragraphs.Last.Range) | Out-Null
        }

        Write-Host "  -> 正在解析标记字典..." -ForegroundColor DarkGray
        $markRange = $doc.Range($doc.Bookmarks.Item("BmMarkStart").Range.End, $doc.Bookmarks.Item("BmDescStart").Range.Start)
        $markText = $markRange.Text
        
        $matches = [regex]::Matches($markText, '([a-zA-Z0-9]+)[、\-]\s*([^；。\s\r\n]+)')
        
        $marks = @()
        foreach ($m in $matches) {
            $marks += [PSCustomObject]@{
                Mark = $m.Groups[1].Value.Trim()
                Name = $m.Groups[2].Value.Trim()
            }
        }
        $marks = $marks | Sort-Object -Property @{Expression={$_.Name.Length}; Descending=$true} | Select-Object -Unique -Property Name, Mark

        $claimsText = $doc.Range($doc.Bookmarks.Item("BmClaimsStart").Range.End, $doc.Bookmarks.Item("BmClaimsEnd").Range.Start).Text
        $descText = $doc.Range($doc.Bookmarks.Item("BmDescStart").Range.End, $doc.Bookmarks.Item("BmDescEnd").Range.Start).Text
        $existCount = 0

        foreach ($item in $marks) {
            $existCount += ([regex]::Matches($claimsText, [regex]::Escape($item.Name) + "[（\(]" + [regex]::Escape($item.Mark) + "[）\)]")).Count
            $existCount += ([regex]::Matches($descText, [regex]::Escape($item.Name) + [regex]::Escape($item.Mark) + "[^0-9a-zA-Z]")).Count
        }

        if ($existCount -gt 5) {
            Write-Host "  -> 触发预检警告：检测到已有 $existCount 个标记。" -ForegroundColor Yellow
            $ans = $wshell.Popup("文件 $($file.Name) 中已检测到 $existCount 个有效标记。`n这可能是你之前手动标注的。`n`n是否强行继续，由程序帮你补全剩下的漏标项？", 0, "发现现有标记", 4 + 48)
            if ($ans -eq 7) { 
                $doc.Close(0)
                if (Test-Path $tempPath) { Remove-Item $tempPath -Force }
                continue
            }
        }

        $doc.TrackRevisions = $true

        Write-Host "  -> 正在执行标记植入 (已开启修订模式)..." -ForegroundColor Yellow
        
        $totalMarks = $marks.Count
        $currentIdx = 1

        foreach ($item in $marks) {
            $name = $item.Name
            $mark = $item.Mark

            Write-Host "    >>> [$currentIdx/$totalMarks] 正在扫描并植入: $name ($mark)" -ForegroundColor DarkCyan
            $currentIdx++

            # --- A. 权利要求书 ---
            if ($pClaimsStart -and $pClaimsEnd) {
                $currentStart = $doc.Bookmarks.Item("BmClaimsStart").Range.End
                $loopLimit = 0
                
                while ($true) {
                    $loopLimit++
                    if ($loopLimit -gt 1000) {
                        Write-Host "    [!] 触发硬性断路器：$name 在权书中替换超过1000次，强制跳出！" -ForegroundColor Red
                        break
                    }

                    $currentEnd = $doc.Bookmarks.Item("BmClaimsEnd").Range.Start
                    if ($currentStart -ge $currentEnd) { break }

                    $prevStart = $currentStart 

                    $searchRange = $doc.Range($currentStart, $currentEnd)
                    $find = $searchRange.Find
                    $find.ClearFormatting()
                    $find.Text = $name
                    $find.Forward = $true
                    $find.Wrap = 0 

                    if (-not $find.Execute()) { break }

                    if ($searchRange.Start -lt $prevStart) {
                        $currentStart = $prevStart + 1
                        continue
                    }
                    if ($searchRange.Start -ge $currentEnd) { break }

                    $checkRng = $doc.Range($searchRange.End, [math]::Min($searchRange.End + 15, $doc.Content.End))
                    if ($checkRng.Text -notmatch "^[（\(][a-zA-Z0-9]+[）\)]") {
                        # 【已修改】：这里原本是中文括号 "（$mark）"，现已修改为英文括号 "($mark)"
                        $searchRange.InsertAfter("($mark)")
                    }

                    $currentStart = $searchRange.End 

                    if ($currentStart -le $prevStart) {
                        $currentStart = $prevStart + 1
                    }
                }
            }

            # --- B. 具体实施方式 ---
            if ($pDescStart) {
                $currentStart = $doc.Bookmarks.Item("BmDescStart").Range.End
                $loopLimit = 0
                
                while ($true) {
                    $loopLimit++
                    if ($loopLimit -gt 1000) {
                        Write-Host "    [!] 触发硬性断路器：$name 在说明书中替换超过1000次，强制跳出！" -ForegroundColor Red
                        break
                    }

                    $currentEnd = $doc.Bookmarks.Item("BmDescEnd").Range.Start
                    if ($currentStart -ge $currentEnd) { break }

                    $prevStart = $currentStart 

                    $searchRange = $doc.Range($currentStart, $currentEnd)
                    $find = $searchRange.Find
                    $find.ClearFormatting()
                    $find.Text = $name
                    $find.Forward = $true
                    $find.Wrap = 0

                    if (-not $find.Execute()) { break }

                    if ($searchRange.Start -lt $prevStart) {
                        $currentStart = $prevStart + 1
                        continue
                    }
                    if ($searchRange.Start -ge $currentEnd) { break }

                    $checkRng = $doc.Range($searchRange.End, [math]::Min($searchRange.End + 10, $doc.Content.End))
                    if ($checkRng.Text -notmatch "^[a-zA-Z0-9]+") {
                        $searchRange.InsertAfter("$mark")
                    }

                    $currentStart = $searchRange.End

                    if ($currentStart -le $prevStart) {
                        $currentStart = $prevStart + 1
                    }
                }
            }
        }

        Write-Host "  -> 所有词条处理完毕，正在保存文件..." -ForegroundColor Magenta

        # 1. 关掉可能引发死锁的个人信息检查（防止带修订保存时卡住）
        $doc.RemovePersonalInformation = $false 
        
        # 2. 原地保存临时文件（避开 SaveAs 的所有弹窗坑）
        $doc.Save()
        
        Write-Host "  -> 原地保存成功，正在关闭文档..." -ForegroundColor DarkGray
        $doc.Close(0) 
        
        # 3. 偷天换日：用系统命令直接移动文件，Word 根本管不着！
        Write-Host "  -> 正在生成最终文件..." -ForegroundColor DarkGray
        Move-Item -Path $tempPath -Destination $outPath -Force

        Write-Host "  -> 标记植入成功！已保存至：$outDocxName" -ForegroundColor Green
    }
} catch {
    $hasError = $true 
    Write-Host "`n[ERROR] Word Automation failed:" -ForegroundColor Red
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

if ($hasError) {
    Read-Host "`n请查看上方报错，按回车键关闭窗口..."
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[成功] 自动标号任务完美结束！窗口将在 2 秒后自动关闭..." -ForegroundColor Green
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 2
}