# ==========================================
# ChopShop 终极视觉总控面板 V3.0 (vLLM 集成)
# ==========================================

# 1. 隐藏蓝色后台窗口
$showWindowAsync = Add-Type -MemberDefinition @"
[DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
"@ -Name "Win32ShowWindowAsync" -Namespace "Win32Functions" -PassThru
$showWindowAsync::ShowWindowAsync($showWindowAsync::GetConsoleWindow(), 0) | Out-Null

# 2. 基础环境
$BaseDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# 3. 硬件探测
$HasCUDA = $false
if ((Get-Command "nvidia-smi" -ErrorAction SilentlyContinue) -or (Test-Path "C:\Windows\System32\nvidia-smi.exe")) {
    $HasCUDA = $true
}
$HeavyScript = if ($HasCUDA) { "PDF_PPTfor拆解CUDA版.ps1" } else { "PDF&PPTfor拆解CPU版.ps1" }

# ==========================================
# vLLM 管理模块
# ==========================================
$script:vllmPort = 8000
# ↓ 改成你自己的：WSL 里启动 vLLM 的脚本路径（GUI 的「▶ 启动 vLLM」按钮会用）
$script:VllmScript = "/root/start_vllm.sh"
$script:vllmRunning = $false
$script:vllmStatusText = "未知"

function Test-VllmRunning {
    try {
        $resp = Invoke-RestMethod -Uri "http://127.0.0.1:$script:vllmPort/v1/models" -TimeoutSec 2
        if ($resp.data.Count -gt 0) { return $true }
    } catch { }
    return $false
}

function Start-VllmService {
    Log-Msg "[vLLM] 正在启动 vLLM 服务..."
    & wsl -e bash $script:VllmScript | Out-Null
    $ready = $false
    for ($i = 0; $i -lt 45; $i++) {
        Start-Sleep -Seconds 2
        if (Test-VllmRunning) { $ready = $true; break }
    }
    if ($ready) {
        $script:vllmRunning = $true
        Log-Msg "[vLLM] 启动成功！" -ForegroundColor Green
    } else {
        Log-Msg "[vLLM] 启动失败！请检查 WSL2 日志。" -ForegroundColor Red
        $script:vllmRunning = $false
    }
    Update-VllmStatus
}

function Stop-VllmService {
    Log-Msg "[vLLM] 正在停止 vLLM 服务..."
    & wsl -e bash -c "pkill -f 'vllm serve' 2>/dev/null; echo stopped" | Out-Null
    Start-Sleep -Seconds 2
    $script:vllmRunning = Test-VllmRunning
    if (-not $script:vllmRunning) {
        Log-Msg "[vLLM] 已停止。" -ForegroundColor Green
    } else {
        Log-Msg "[vLLM] 停止失败或仍在运行。" -ForegroundColor Yellow
    }
    Update-VllmStatus
}

function Update-VllmStatus {
    $script:vllmRunning = Test-VllmRunning
    if ($script:vllmRunning) {
        $script:vllmStatusText = "运行中"
        $vllmStatusLabel.Text = "vLLM: 运行中"
        $vllmStatusLabel.ForeColor = [System.Drawing.Color]::LimeGreen
    } else {
        $script:vllmStatusText = "已停止"
        $vllmStatusLabel.Text = "vLLM: 已停止"
        $vllmStatusLabel.ForeColor = [System.Drawing.Color]::OrangeRed
    }
}

# ==========================================
# 核心引擎：智能路由
# ==========================================
function Log-Msg ($text) {
    $logBox.AppendText("`r`n$text")
    $logBox.SelectionStart = $logBox.Text.Length
    $logBox.ScrollToCaret()
}

function Process-Tasks ([array]$filesToProcess) {
    if ($filesToProcess.Count -eq 0) { return }
    Log-Msg "`n[系统] 收到 $($filesToProcess.Count) 个文件，正在进行路由诊断..."
    
    $heavyFiles = @()
    $lightFiles = @()
    $mdTasks = @()
    $autoManagedVllm = $false

    foreach ($file in $filesToProcess) {
        $ext = $file.Extension.ToLower()
        $baseName = $file.BaseName

        if ($file.Name -match "^\~\$") {
            Log-Msg "   -> [忽略] $($file.Name) (临时锁定文件)"
            continue
        }
        if ($baseName -match "_washed$") { 
            Log-Msg "   -> [忽略] $($file.Name) (中间过渡文件)"
            continue 
        }

        if ($ext -match "\.(pdf|pptx?)$") {
            $heavyFiles += $file
        } 
        elseif ($ext -match "\.docx?$") {
            $lightFiles += $file
        }
        elseif ($ext -match "\.md$") {
            $needsWordFormat = ($baseName -match "说明书|实施例|意见|陈述|OA")
            $mdTasks += [PSCustomObject]@{ File = $file; NeedsWordFormat = $needsWordFormat }
        }
    }

    # 状态侦测
    $pdfCount = $heavyFiles.Count
    $hasOADoc = @($heavyFiles | Where-Object { $_.BaseName -match "驳回决定|审查意见|复审通知" }).Count -gt 0
    $NeedsAutoSort = ($hasOADoc -and $pdfCount -ge 3)

    if ($hasOADoc) {
        if ($NeedsAutoSort) {
            Log-Msg "  [⚡ 连招预定] 检测到审查意见且 PDF >= 3，已挂载双轨排序后处理机制。"
        } else {
            Log-Msg "  [⚠️ 条件未满] 检测到审查意见，但 PDF 数量不足 3 件。"
        }
    }

    # 发射轻量任务 (Word)
    $launchType = if ($lightFiles.Count -gt 1) { "并发发射" } else { "单发处理" }
    foreach ($file in $lightFiles) {
        $baseName = $file.BaseName
        $targetScript = $null
        if ($baseName -match "反馈|回复|修订|修改|批注") { $targetScript = "DOCXfor固化.ps1" } 
        elseif ($baseName -match "第一稿|第1稿|初稿") { $targetScript = "DOCXfor标记.ps1" } 
        else { $targetScript = "DOCXfor扒皮.ps1" }

        if ($targetScript) {
            $scriptPath = Join-Path $BaseDir "Tools\$targetScript"
            if (Test-Path $scriptPath) {
                Log-Msg "  -> [$launchType] $($file.Name) => $targetScript"
                Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$scriptPath`" `"$($file.FullName)`""
            } else {
                Log-Msg "  [错误] 找不到脚本: $targetScript"
            }
        }
    }

    # 串行异步核心
    $cmdLines = New-Object System.Collections.ArrayList

    # 1. PDF/PPT 重型任务
    if ($heavyFiles.Count -gt 0) {
        $heavyScriptPath = Join-Path $BaseDir "Tools\$HeavyScript"
        if (Test-Path $heavyScriptPath) {
            # ---------- 自动管理 vLLM：如果未运行，启动 ----------
            if (-not (Test-VllmRunning)) {
                Log-Msg "  [vLLM] 检测到 PDF/PPT 任务，自动启动 vLLM..."
                Start-VllmService
                $autoManagedVllm = $true
            } else {
                Log-Msg "  [vLLM] 服务已在运行，直接复用。"
                $autoManagedVllm = $false
            }

            Log-Msg "  -> [重载入列] 共 $($heavyFiles.Count) 个重型文件开始线性阻断排队"
            $heavyCmd = "& `"$heavyScriptPath`""
            foreach ($f in $heavyFiles) { $heavyCmd += " `"$($f.FullName)`"" }
            $cmdLines.Add($heavyCmd) | Out-Null
        } else {
            Log-Msg "  [错误] 找不到重型脚本: $HeavyScript"
        }
    }

    # 2. Markdown 串行流水链
    if ($mdTasks.Count -gt 0) {
        $toDocxScriptPath = Join-Path $BaseDir "Tools\MDtoDOCX.ps1"
        $formatScriptPath = Join-Path $BaseDir "Tools\DOCXfor清洗SP&OA.ps1"

        foreach ($task in $mdTasks) {
            Log-Msg "  -> [串行入列] MD转DOCX链式拦截: $($task.File.Name)"
            if (Test-Path $toDocxScriptPath) {
                $cmdLines.Add("& `"$toDocxScriptPath`" `"$($task.File.FullName)`"") | Out-Null
            } else { Log-Msg "  [错误] 找不到脚本: MDtoDOCX.ps1" }
            if ($task.NeedsWordFormat -and (Test-Path $formatScriptPath)) {
                $cmdLines.Add("& `"$formatScriptPath`"") | Out-Null
            }
        }
    }

    # ---------- 如果本次任务由我们自动启用了 vLLM，则在队列末尾停止它 ----------
    if ($autoManagedVllm) {
        Log-Msg "  [vLLM] 任务结束，将在队列完成后自动停止 vLLM..."
        $cmdLines.Add("Write-Host '[vLLM] 自动停止服务...'; wsl -e pkill -f vllm") | Out-Null
    }

    # 统一打包交付独立后台进程
    if ($cmdLines.Count -gt 0) {
        $disableQuickEdit = @"
`$qemu = Add-Type -MemberDefinition '[DllImport("kernel32.dll")] public static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode); [DllImport("kernel32.dll")] public static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode); [DllImport("kernel32.dll")] public static extern IntPtr GetStdHandle(int nStdHandle);' -Name 'DisableQuickEdit' -Namespace 'Win32' -PassThru;
`$handle = `$qemu::GetStdHandle(-10);
`$mode = 0;
`$qemu::GetConsoleMode(`$handle, [ref]`$mode) | Out-Null;
`$mode = `$mode -band (-bnot 0x0040);
`$qemu::SetConsoleMode(`$handle, `$mode) | Out-Null;
"@
        $finalCmdStr = $disableQuickEdit + "; " + ($cmdLines -join "; ")

        if ($NeedsAutoSort) {
            $sortScriptPath = Join-Path $BaseDir "Tools\MD排序.ps1"
            $finalCmdStr += "; Write-Host '`n[🌀 自动连招触发] 队列完毕，3秒后启动 MD排序...' -ForegroundColor Cyan; Start-Sleep 3; & `"$sortScriptPath`""
        }
        $finalCmdStr += "; Write-Host '`n[✅ 队列清空] 任务处理完毕，5秒后自动关闭...' -ForegroundColor Green; Start-Sleep 5"

        $encodedCmd = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($finalCmdStr))
        Log-Msg "  => [启动排队引擎] 重载与串行流水线已安全接入独立演算核心..."
        Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -EncodedCommand $encodedCmd"
    } elseif ($lightFiles.Count -eq 0) {
        Log-Msg "  [完成] 未生成任何排队任务。"
    }
    
    Log-Msg "================================================"
    # 刷新 vLLM 状态
    Update-VllmStatus
}

# ==========================================
# 界面构建 (重构美化版)
# ==========================================
$form = New-Object System.Windows.Forms.Form
$form.Text = "ChopShop Pipeline V3.0 (vLLM 集成)"
$form.ClientSize = New-Object System.Drawing.Size(630, 700) # 使用 ClientSize 确保内部可用面积精确
$form.StartPosition = "CenterScreen"
$form.BackColor = [System.Drawing.Color]::FromArgb(255, 30, 30, 32) # 优化背景深色调，更现代
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

# 标题
$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = "ChopShop 总控"
$titleLabel.Font = New-Object System.Drawing.Font("Microsoft YaHei", 18, [System.Drawing.FontStyle]::Bold)
$titleLabel.ForeColor = [System.Drawing.Color]::FromArgb(255, 0, 210, 255)
$titleLabel.AutoSize = $true
$titleLabel.Location = New-Object System.Drawing.Point(25, 20)
$form.Controls.Add($titleLabel)

# 硬件状态
$hwLabel = New-Object System.Windows.Forms.Label
$hwLabel.Font = New-Object System.Drawing.Font("Microsoft YaHei", 9.5)
if ($HasCUDA) {
    $hwLabel.Text = "Hardware: CUDA GPU [Online]"
    $hwLabel.ForeColor = [System.Drawing.Color]::LimeGreen
} else {
    $hwLabel.Text = "Hardware: CPU 降级模式"
    $hwLabel.ForeColor = [System.Drawing.Color]::Orange
}
$hwLabel.AutoSize = $true
$hwLabel.Location = New-Object System.Drawing.Point(25, 55)
$form.Controls.Add($hwLabel)

# vLLM 状态标签
$vllmStatusLabel = New-Object System.Windows.Forms.Label
$vllmStatusLabel.Font = New-Object System.Drawing.Font("Microsoft YaHei", 10.5, [System.Drawing.FontStyle]::Bold)
$vllmStatusLabel.Text = "vLLM: 检测中..."
$vllmStatusLabel.AutoSize = $true
$vllmStatusLabel.Location = New-Object System.Drawing.Point(25, 78)
$form.Controls.Add($vllmStatusLabel)
Update-VllmStatus

# 日志区 (完美居中，宽580)
$logBox = New-Object System.Windows.Forms.TextBox
$logBox.Multiline = $true
$logBox.ScrollBars = "Vertical"
$logBox.ReadOnly = $true
$logBox.BackColor = [System.Drawing.Color]::FromArgb(255, 15, 15, 15)
$logBox.ForeColor = [System.Drawing.Color]::FromArgb(255, 200, 200, 200)
$logBox.Font = New-Object System.Drawing.Font("Consolas", 9.5)
$logBox.Size = New-Object System.Drawing.Size(580, 200)
$logBox.Location = New-Object System.Drawing.Point(25, 105)
$logBox.Text = "等待数据注入...`r`n支持将批量的 PDF / Word / MD 【直接拖拽到此黑框内】进行智能分发。`r`n------------------------------------------------"
$logBox.AllowDrop = $true
$form.Controls.Add($logBox)

$logBox.Add_DragEnter({
    if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
    }
})
$logBox.Add_DragDrop({
    $paths = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
    $droppedFiles = @($paths | Get-Item | Where-Object { $_ -is [System.IO.FileInfo] })
    if ($droppedFiles.Count -gt 0) { Process-Tasks $droppedFiles }
})

# 按钮样式 (新增字体与粗细控制，彻底消灭默认丑字体)
function Style-Button($btn, $baseColor, $hoverColor, $fontSize = 10, $isBold = $false) {
    $btn.BackColor = $baseColor
    $btn.ForeColor = [System.Drawing.Color]::White
    $btn.FlatStyle = "Flat"
    $btn.FlatAppearance.BorderSize = 0
    $btn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $fontStyle = if ($isBold) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }
    $btn.Font = New-Object System.Drawing.Font("Microsoft YaHei", $fontSize, $fontStyle)
    $btn.Add_MouseEnter({ $this.BackColor = $hoverColor }.GetNewClosure())
    $btn.Add_MouseLeave({ $this.BackColor = $baseColor }.GetNewClosure())
}

# 颜色配置优化 (提升明度，避免视觉沉闷)
$colorAutoBase   = [System.Drawing.Color]::FromArgb(255, 32, 160, 120)
$colorAutoHover  = [System.Drawing.Color]::FromArgb(255, 40, 180, 140)
$colorWordBase   = [System.Drawing.Color]::FromArgb(255, 50, 100, 180)
$colorWordHover  = [System.Drawing.Color]::FromArgb(255, 70, 120, 200)
$colorMdBase     = [System.Drawing.Color]::FromArgb(255, 60, 60, 65)
$colorMdHover    = [System.Drawing.Color]::FromArgb(255, 80, 80, 85)
$colorHeavyBase  = [System.Drawing.Color]::FromArgb(255, 110, 50, 130)
$colorHeavyHover = [System.Drawing.Color]::FromArgb(255, 130, 70, 150)
$colorVllmBase   = [System.Drawing.Color]::FromArgb(255, 0, 100, 160)
$colorVllmHover  = [System.Drawing.Color]::FromArgb(255, 0, 120, 180)

# ========== 按钮布局 (严格网格系统，总宽 580px) ==========

# 一键扫描 (拉通全宽以突出主功能)
$btnAuto = New-Object System.Windows.Forms.Button
$btnAuto.Text = "一键扫描并智能路由"
$btnAuto.Size = New-Object System.Drawing.Size(580, 45)
$btnAuto.Location = New-Object System.Drawing.Point(25, 320)
Style-Button $btnAuto $colorAutoBase $colorAutoHover 12 $true
$form.Controls.Add($btnAuto)
$btnAuto.Add_Click({
    $validExtensions = "\.(pdf|pptx?|docx?|md)$"
    $scanFiles = @(Get-ChildItem -Path $BaseDir -File | Where-Object { $_.Extension -match $validExtensions })
    if ($scanFiles.Count -gt 0) { Process-Tasks $scanFiles } else { Log-Msg "根目录下未找到目标文件。" }
})

# vLLM 控制区域
$vllmGroup = New-Object System.Windows.Forms.GroupBox
$vllmGroup.Text = " vLLM 服务控制 "
$vllmGroup.Font = New-Object System.Drawing.Font("Microsoft YaHei", 10)
$vllmGroup.ForeColor = [System.Drawing.Color]::White
$vllmGroup.Size = New-Object System.Drawing.Size(580, 110)
$vllmGroup.Location = New-Object System.Drawing.Point(25, 380)
$form.Controls.Add($vllmGroup)

# 启动按钮
$btnVllmStart = New-Object System.Windows.Forms.Button
$btnVllmStart.Text = "▶ 启动 vLLM"
$btnVllmStart.Size = New-Object System.Drawing.Size(170, 38)
$btnVllmStart.Location = New-Object System.Drawing.Point(20, 32)
Style-Button $btnVllmStart $colorVllmBase $colorVllmHover 10 $true
$vllmGroup.Controls.Add($btnVllmStart)
$btnVllmStart.Add_Click({
    if (Test-VllmRunning) {
        Log-Msg "[vLLM] 服务已在运行。"
    } else {
        Start-VllmService
    }
})

# 停止按钮
$btnVllmStop = New-Object System.Windows.Forms.Button
$btnVllmStop.Text = "■ 停止 vLLM"
$btnVllmStop.Size = New-Object System.Drawing.Size(170, 38)
$btnVllmStop.Location = New-Object System.Drawing.Point(205, 32)
Style-Button $btnVllmStop $colorHeavyBase $colorHeavyHover 10 $true
$vllmGroup.Controls.Add($btnVllmStop)
$btnVllmStop.Add_Click({
    if (Test-VllmRunning) {
        Stop-VllmService
    } else {
        Log-Msg "[vLLM] 服务当前已停止。"
    }
})

# 刷新状态按钮
$btnVllmRefresh = New-Object System.Windows.Forms.Button
$btnVllmRefresh.Text = "🔄 刷新状态"
$btnVllmRefresh.Size = New-Object System.Drawing.Size(170, 38)
$btnVllmRefresh.Location = New-Object System.Drawing.Point(390, 32)
Style-Button $btnVllmRefresh $colorMdBase $colorMdHover 10 $false
$vllmGroup.Controls.Add($btnVllmRefresh)
$btnVllmRefresh.Add_Click({
    Update-VllmStatus
    Log-Msg "[vLLM] 状态: $($script:vllmStatusText)"
})

# 说明文字 (对其进行缩进优化)
$vllmHint = New-Object System.Windows.Forms.Label
$vllmHint.Text = "注意: 一键分发 PDF/PPT 时，会自动管理 vLLM。手动启动后需手动关闭。"
$vllmHint.Font = New-Object System.Drawing.Font("Microsoft YaHei", 8.5)
$vllmHint.ForeColor = [System.Drawing.Color]::FromArgb(255, 255, 180, 100)
$vllmHint.AutoSize = $true
$vllmHint.Location = New-Object System.Drawing.Point(18, 80)
$vllmGroup.Controls.Add($vllmHint)

# ========== 下方原有按钮 ==========

# 第一排 (Word) - 宽度均分3份 (180*3 = 540 + 2个间隙(20) = 580)
$btnWord = New-Object System.Windows.Forms.Button
$btnWord.Text = "Word 扒皮"
$btnWord.Size = New-Object System.Drawing.Size(180, 42)
$btnWord.Location = New-Object System.Drawing.Point(25, 505)
Style-Button $btnWord $colorWordBase $colorWordHover 10 $false
$form.Controls.Add($btnWord)
$btnWord.Add_Click({
    $files = Select-Files "Word (*.doc;*.docx)|*.doc;*.docx"
    if ($files) {
        $sp = Join-Path $BaseDir "Tools\DOCXfor扒皮.ps1"
        foreach ($f in $files) { Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$sp`" `"$($f.FullName)`"" }
    }
})

$btnWordFix = New-Object System.Windows.Forms.Button
$btnWordFix.Text = "Word 固化"
$btnWordFix.Size = New-Object System.Drawing.Size(180, 42)
$btnWordFix.Location = New-Object System.Drawing.Point(225, 505)
Style-Button $btnWordFix $colorWordBase $colorWordHover 10 $false
$form.Controls.Add($btnWordFix)
$btnWordFix.Add_Click({
    $files = Select-Files "Word (*.doc;*.docx)|*.doc;*.docx"
    if ($files) {
        $sp = Join-Path $BaseDir "Tools\DOCXfor固化.ps1"
        foreach ($f in $files) { Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$sp`" `"$($f.FullName)`"" }
    }
})

$btnMark = New-Object System.Windows.Forms.Button
$btnMark.Text = "Word 标号"
$btnMark.Size = New-Object System.Drawing.Size(180, 42)
$btnMark.Location = New-Object System.Drawing.Point(425, 505)
Style-Button $btnMark $colorWordBase $colorWordHover 10 $false
$form.Controls.Add($btnMark)
$btnMark.Add_Click({
    $files = Select-Files "Word (*.doc;*.docx)|*.doc;*.docx"
    if ($files) {
        $sp = Join-Path $BaseDir "Tools\DOCXfor标记.ps1"
        foreach ($f in $files) { Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$sp`" `"$($f.FullName)`"" }
    }
})

# 第二排 (MD与清洗) - 宽度均分2份 (280*2 = 560 + 1个间隙(20) = 580)
$btnMDtoDOCX = New-Object System.Windows.Forms.Button
$btnMDtoDOCX.Text = "MD 转 DOCX"
$btnMDtoDOCX.Size = New-Object System.Drawing.Size(280, 42)
$btnMDtoDOCX.Location = New-Object System.Drawing.Point(25, 562)
Style-Button $btnMDtoDOCX $colorMdBase $colorMdHover 10 $false
$form.Controls.Add($btnMDtoDOCX)
$btnMDtoDOCX.Add_Click({
    $files = Select-Files "Markdown (*.md)|*.md"
    if ($files) {
        $spRun = Join-Path $BaseDir "Tools\MDtoDOCX.ps1"
        foreach ($f in $files) { Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$spRun`" `"$($f.FullName)`"" }
    }
})

$btnWordClean = New-Object System.Windows.Forms.Button
$btnWordClean.Text = "Word 清洗排版"
$btnWordClean.Size = New-Object System.Drawing.Size(280, 42)
$btnWordClean.Location = New-Object System.Drawing.Point(325, 562)
Style-Button $btnWordClean $colorWordBase $colorWordHover 10 $false
$form.Controls.Add($btnWordClean)
$btnWordClean.Add_Click({
    Log-Msg "[手动] 执行 Word清洗排版..."
    $spRun = Join-Path $BaseDir "Tools\DOCXfor清洗SP&OA.ps1"
    if (Test-Path $spRun) {
        Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$spRun`""
    } else {
        Log-Msg "  [错误] 找不到脚本: Tools\DOCXfor清洗SP&OA.ps1"
    }
})

# 第三排 (重型) - 宽度均分2份
$btnHeavy = New-Object System.Windows.Forms.Button
$btnHeavy.Text = "PDF/PPT 拆解"
$btnHeavy.Size = New-Object System.Drawing.Size(280, 42)
$btnHeavy.Location = New-Object System.Drawing.Point(25, 619)
Style-Button $btnHeavy $colorHeavyBase $colorHeavyHover 10 $false
$form.Controls.Add($btnHeavy)
$btnHeavy.Add_Click({
    $files = Select-Files "PDF & PPT (*.pdf;*.ppt*)|*.pdf;*.ppt;*.pptx"
    if ($files) { 
        Log-Msg "[手动] 唤醒重型装载机线性处理...(将自动管理 vLLM)"
        $heavyArgs = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$(Join-Path $BaseDir "Tools\$HeavyScript")`"")
        foreach ($f in $files) { $heavyArgs += "`"$($f.FullName)`"" }
        Start-Process powershell.exe -ArgumentList $heavyArgs
    }
})

$btnSort = New-Object System.Windows.Forms.Button
$btnSort.Text = "OA 排序"
$btnSort.Size = New-Object System.Drawing.Size(280, 42)
$btnSort.Location = New-Object System.Drawing.Point(325, 619)
Style-Button $btnSort $colorHeavyBase $colorHeavyHover 10 $false
$form.Controls.Add($btnSort)
$btnSort.Add_Click({
    Log-Msg "[手动] 唤醒 OA 排序与归档核心..."
    $sp = Join-Path $BaseDir "Tools\MD排序.ps1"
    if (Test-Path $sp) {
        Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$sp`""
    } else {
        Log-Msg "  [错误] 找不到脚本: Tools\MD排序.ps1"
    }
})

# 定时器：每 10 秒自动刷新 vLLM 状态
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 10000
$timer.Add_Tick({ Update-VllmStatus })
$timer.Start()

# 辅助函数 Select-Files
function Select-Files($Filter) {
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.InitialDirectory = $BaseDir
    $ofd.Filter = $Filter
    $ofd.Multiselect = $true
    if ($ofd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return @($ofd.FileNames | Get-Item) }
    return $null
}

# 展示窗口
$form.ShowDialog() | Out-Null