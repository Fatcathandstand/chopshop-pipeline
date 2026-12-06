# ==============================================================
# ChopShop Pipeline - PRE-STEP: Math Block Sanitizer
# 功能：专为 Pandoc hard_line_breaks 准备，强制压平多行公式并建立空行隔离带
# 修复版：已修正 PowerShell 双引号对 $$ 符号的误解析问题
# ==============================================================

$hasError = $false 

$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$BaseDir = Split-Path $ScriptDir -Parent  
$InputDir = $BaseDir
$OutputDir = $BaseDir

if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

Write-Host "==========================================" -ForegroundColor Cyan
Write-Host "[START] Markdown Math Block Sanitizer (Pure Edition)" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Cyan

$Files = Get-ChildItem -Path $InputDir -Filter "*.md" -Recurse
if ($Files.Count -eq 0) {
    Write-Host "[WARN] No markdown files found in $InputDir !" -ForegroundColor Yellow
    Start-Sleep -Seconds 1
    exit
}

$utf8NoBom = New-Object System.Text.UTF8Encoding $false

# ==============================================================
# 主执行循环
# ==============================================================
foreach ($file in $Files) {
    # 忽略已经处理过的文件，避免无限套娃
    if ($file.Name -match "_fixed\.md$") { continue }
    if ($file.Name -match "_(prewashed|washed)\.md$") { continue } 
    
    Write-Host "------------------------------------------"
    Write-Host "[PROCESS] Sanitizing Math Blocks in: $($file.Name)"
    try {
        $content = [System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8)
        $originalContent = $content

        # ==============================================================
        # 核心处理器：多行公式压平与空行隔离 (已安全处理字符串转义)
        # ==============================================================
        $evalFormatBlockMath = [System.Text.RegularExpressions.MatchEvaluator] {
            param($match)
            # 提取公式本体
            $inner = $match.Groups[1].Value.Trim()
            
            # 将公式内部的所有换行符（\r\n, \n, \r）替换为空格
            # 这一步彻底消灭软回车导致的 Pandoc 解析断裂
            $inner = $inner -replace "`r`n|`n|`r", " "
            
            # 【关键修复】使用单引号 '+' 连接，彻底杜绝 PowerShell 对 $$ 的变量误解析
            return "`r`n`r`n" + '$$' + "`r`n" + $inner + "`r`n" + '$$' + "`r`n`r`n"
        }
        
        # 正则匹配 $$...$$ 或者 \[...\] 格式的块级公式
        $content = [System.Text.RegularExpressions.Regex]::Replace($content, '(?s)(?:\$\$|\\\[)\s*(.*?)\s*(?:\$\$|\\\])', $evalFormatBlockMath)
        
        # 清理由于强加空行可能产生的过多连续空白行（将4个及以上换行压缩为3个）
        $content = [System.Text.RegularExpressions.Regex]::Replace($content, '(\r?\n){4,}', "`r`n`r`n`r`n")
        # ==============================================================
        
        if ($originalContent -ne $content) {
            Write-Host "  -> [FIXED] Math blocks flattened and isolated." -ForegroundColor Green
        } else {
            Write-Host "  -> [PASS] No math block issues found." -ForegroundColor DarkGray
        }

        $fixedName = $file.BaseName + "_fixed.md"
        $fixedPath = Join-Path $OutputDir $fixedName
        [System.IO.File]::WriteAllText($fixedPath, $content, $utf8NoBom)
        Write-Host "  -> Generated: $fixedName" -ForegroundColor Gray
        
    } catch {
        $hasError = $true
        Write-Host "  -> [ERROR] Failed to process file: $_" -ForegroundColor Red
    }
}

if ($hasError) {
    Read-Host "`n[WARN] Check errors above. Press Enter to close..."
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[SUCCESS] Math Sanitization complete! Files generated in $OutputDir" -ForegroundColor Green
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 1
}