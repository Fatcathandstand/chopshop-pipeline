# ==========================================
# ChopShop Atomic Pipeline - Step 2: Word COM Formatter
# 纯净版：读取根目录的 DOCX，排版后输出到 0_0 文件夹
# ==========================================

$hasError = $false

# 1. 环境与路径配置
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
# 自动定位根目录（支持脚本放在 Tools 文件夹或根目录）
$BaseDir = if ($ScriptDir -match "Tools$") { Split-Path $ScriptDir -Parent } else { $ScriptDir }
$OutputDir = Join-Path $BaseDir "0_0"

# 确保 0_0 输出目录存在
if (!(Test-Path $OutputDir)) { 
    New-Item -ItemType Directory -Path $OutputDir | Out-Null 
    Write-Host "[INFO] Created output directory: 0_0" -ForegroundColor DarkGray
}

Write-Host "[START] Scanning for DOCX files in Root: $BaseDir" -ForegroundColor Cyan

# 仅获取根目录下的 DOCX（排除正在打开的 ~$ 临时文件）
$DocxFiles = Get-ChildItem -Path $BaseDir -Filter "*.docx" -Depth 0 | Where-Object { $_.Name -notmatch "^\~\$" }

if ($DocxFiles.Count -eq 0) {
    Write-Host "[WARN] No DOCX files found in the root directory!" -ForegroundColor Yellow
    Start-Sleep -Seconds 2
    exit
}

# ==========================================
# 2. 转移文件并进行 Word COM 排版
# ==========================================
Write-Host "------------------------------------------"
Write-Host "[PROCESS] Starting Word Automation..." -ForegroundColor Cyan

try {
    # 启动 Word 应用程序 (后台静默运行)
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    
    foreach ($file in $DocxFiles) {
        $targetPath = Join-Path $OutputDir $file.Name
        
        Write-Host "  -> Processing: $($file.Name)" -ForegroundColor DarkGray
        
        # 将文件移动到 0_0 文件夹（如果想保留根目录原文件，请将 Move-Item 改为 Copy-Item）
        Move-Item -Path $file.FullName -Destination $targetPath -Force
        
        # 打开移动到 0_0 后的文档进行排版
        $doc = $word.Documents.Open($targetPath)
        
        # ----------------------------------------------------
        # 1. (优先执行) 将自动编号转换为纯文本
        # 防止后续的缩进清零或换行替换导致原有编号结构错乱
        # ----------------------------------------------------
        try {
            $doc.ConvertNumbersToText()
        } catch { Write-Host "     [WARN] ConvertNumbersToText failed for $($file.Name)." -ForegroundColor Yellow }

        # 2. 段落缩进与间距清零
        $doc.Content.ParagraphFormat.LeftIndent = 0
        $doc.Content.ParagraphFormat.RightIndent = 0
        $doc.Content.ParagraphFormat.FirstLineIndent = 0
        $doc.Content.ParagraphFormat.CharacterUnitLeftIndent = 0
        $doc.Content.ParagraphFormat.CharacterUnitFirstLineIndent = 0
        
        $doc.Content.ParagraphFormat.LineSpacingRule = 1 # 单倍行距
        $doc.Content.ParagraphFormat.SpaceBefore = 0
        $doc.Content.ParagraphFormat.SpaceAfter = 0

        # 3. 表格边框设置
        try {
            foreach ($table in $doc.Tables) {
                $table.Borders.InsideLineStyle = 1  
                $table.Borders.OutsideLineStyle = 1 
            }
        } catch { Write-Host "     [WARN] Table borders failed for $($file.Name)." -ForegroundColor Yellow }
        
        # 4. 软回车 (^l) 替换为硬回车 (^p)
        try {
            $wdReplaceAll = 2
            foreach ($story in $doc.StoryRanges) {
                $find = $story.Find
                $find.ClearFormatting()
                $find.Replacement.ClearFormatting()
                $find.Text = "^l"
                $find.Replacement.Text = "^p"
                $find.Wrap = 1 
                
                $null = $find.Execute([Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, $wdReplaceAll)
            }
        } catch { Write-Host "     [WARN] Soft return cleanup failed for $($file.Name)." -ForegroundColor Yellow }
        
        # 5. 字体设置
        try {
            $doc.Content.Font.Name = "Times New Roman"
            $doc.Content.Font.NameFarEast = "SimSun"
        } catch { Write-Host "     [WARN] Font setup failed for $($file.Name)." -ForegroundColor Yellow }
        
        # 保存并关闭当前文档
        $doc.Save()
        $doc.Close()
        Write-Host "  -> Formatted and saved to 0_0 successfully!" -ForegroundColor Green
    }
} catch {
    $hasError = $true 
    Write-Host "  -> [ERROR] Word Automation failed: $_" -ForegroundColor Red
} finally {
    # 3. 彻底清理 COM 对象，防止后台残留
    if ($word -ne $null) {
        $word.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
        $word = $null
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# 4. 结束反馈
if ($hasError) {
    Read-Host "`n[WARN] Completed with errors. Check the logs above. Press Enter to close..."
} else {
    Write-Host "`n==========================================" -ForegroundColor Green
    Write-Host "[SUCCESS] Step 2: DOCX Formatting completed successfully!" -ForegroundColor Green
    Write-Host "Output Directory: $OutputDir"
    Write-Host "Closing in 1 second..." -ForegroundColor DarkGray
    Write-Host "==========================================" -ForegroundColor Green
    Start-Sleep -Seconds 1
}