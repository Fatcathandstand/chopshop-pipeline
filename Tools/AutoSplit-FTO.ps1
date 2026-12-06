# =================================================================
# FTO Auto-Split Script V5 (Memory Parse - Ultimate Fix + Ghost Row Prevention)
# =================================================================

trap {
    Write-Host "`n[Fatal Error]: $_" -ForegroundColor Red
    Write-Host "Location: $($_.InvocationInfo.PositionMessage)" -ForegroundColor Yellow
    break
}

$BatchSize = 10  

$scriptDir = $PSScriptRoot
if (-not $scriptDir) { $scriptDir = (Get-Location).Path }

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "Working Directory: $scriptDir" -ForegroundColor Yellow

$files = Get-ChildItem -Path $scriptDir | Where-Object { 
    ($_.Extension -match "^\.(xlsx|csv)$") -and ($_.Name -notmatch "^\~\$") 
}

if ($files.Count -eq 0) {
    Write-Host "No xlsx or csv files found." -ForegroundColor Red
    return
}

try {
    Write-Host "Starting Excel Engine..." -ForegroundColor Cyan
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
} catch {
    throw "Cannot start Excel. Please ensure Microsoft Office is installed."
}

try {
    foreach ($file in $files) {
        Write-Host "--------------------------------------------------" -ForegroundColor Cyan
        Write-Host "Processing file: $($file.Name)" -ForegroundColor Green
        
        $tempPath = Join-Path $scriptDir "temp_FTO_conversion.tsv"
        if (Test-Path $tempPath) { Remove-Item $tempPath -Force }
        
        $wb = $excel.Workbooks.Open($file.FullName)
        # 42 = xlUnicodeText (Tab separated, UTF-16), 导出时会自动用引号包裹带换行的单元格
        $wb.SaveAs($tempPath, 42)
        $wb.Close($false)
        
        Write-Host "Extracting data into memory..." -ForegroundColor DarkGray
        
        # 将原始数据全部读入内存
        $rawData = Import-Csv -Path $tempPath -Delimiter "`t" -Encoding Unicode
        
        if (-not $rawData -or $rawData.Count -eq 0) {
            Write-Host "File is empty or contains only headers." -ForegroundColor Yellow
            Remove-Item -Path $tempPath -Force
            continue
        }

        # ==========================================
        # 新增核心黑科技：智能截断Excel幽灵行
        # ==========================================
        Write-Host "Checking for ghost rows..." -ForegroundColor DarkGray
        $data = [System.Collections.Generic.List[psobject]]::new()
        $consecutiveEmptyRows = 0

        foreach ($row in $rawData) {
            $isRowEmpty = $true
            # 检查当前行内的每一个单元格是否都为空或全空格
            foreach ($prop in $row.psobject.properties) {
                if (-not [string]::IsNullOrWhiteSpace($prop.Value)) {
                    $isRowEmpty = $false
                    break # 只要有一个单元格有真实内容，这行就不是空行
                }
            }

            if ($isRowEmpty) {
                $consecutiveEmptyRows++
                if ($consecutiveEmptyRows -ge 2) {
                    Write-Host "-> 检测到连续2行全空，判断为数据尾部，截断后续无用数据。" -ForegroundColor Yellow
                    # 删除之前暂存的第一行空行，保持数据绝对干净
                    if ($data.Count -gt 0) {
                        $data.RemoveAt($data.Count - 1)
                    }
                    break # 直接跳出循环，后面的几万行都不看了
                }
                $data.Add($row)
            } else {
                $consecutiveEmptyRows = 0
                $data.Add($row)
            }
        }
        # ==========================================
        
        if ($data.Count -eq 0) {
            Write-Host "No valid data found after filtering." -ForegroundColor Yellow
            Remove-Item -Path $tempPath -Force
            continue
        }

        $totalRows = $data.Count
        $totalBatches = [math]::Ceiling($totalRows / $BatchSize)
        
        Write-Host "Success! Found exactly $totalRows valid patents." -ForegroundColor Yellow
        Write-Host "Replacing newlines and splitting into $totalBatches files..." -ForegroundColor Yellow
        
        $headers = $data[0].psobject.properties.Name -join "`t"
        
        for ($i = 0; $i -lt $totalBatches; $i++) {
            $startRow = ($i * $BatchSize) + 1
            $endRow = [math]::Min(($i + 1) * $BatchSize, $totalRows)
            
            $chunk = $data | Select-Object -Skip ($i * $BatchSize) -First $BatchSize
            
            $outLines = [System.Collections.Generic.List[string]]::new()
            $outLines.Add($headers)
            
            foreach ($item in $chunk) {
                $rowArr = foreach ($prop in $item.psobject.properties) {
                    $val = $prop.Value
                    if ($null -ne $val) {
                        # 将内存中的单元格回车全部替换为 AI 易读的 <br>，并清除非法Tab
                        $val = $val -replace "`r`n|`n|`r", " <br> "
                        $val = $val -replace "`t", " "
                    }
                    $val
                }
                $outLines.Add(($rowArr -join "`t"))
            }
            
            $outName = "$($file.BaseName)-$startRow-$endRow.txt"
            $outPath = Join-Path $scriptDir $outName
            
            # 强制输出为最干净的 UTF-8 纯文本
            Set-Content -Path $outPath -Value $outLines -Encoding UTF8
            
            Write-Host "  -> Generated: $outName" -ForegroundColor White
        }
        
        Remove-Item -Path $tempPath -Force
    }
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
}

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "All tasks completed successfully!" -ForegroundColor Green