# -*- coding: utf-8 -*-
# 听写台 —— 输入一句话或下拉选择，按单元报听写
# 词表来自同目录本地 vocab.json（结构见 vocab.template.json），脚本本身不含任何教材内容。
# 依赖：Windows 自带 System.Speech（语音合成 + 中文语音识别），无需联网、无需安装任何东西
param(
    [switch]$SelfTest,
    [string]$Command = "",
    [switch]$AutoStart
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Speech

# 双击启动时隐藏背后那个黑色控制台窗口
try {
    Add-Type -Namespace Native -Name Win -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
'@
    $ch = [Native.Win]::GetConsoleWindow()
    if ($ch -ne [IntPtr]::Zero) { [void][Native.Win]::ShowWindow($ch, 0) }
} catch { }

$script:root = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $script:root) { $script:root = (Get-Location).Path }

# ---------------- 运行日志（排查问题用） ----------------
$script:logPath = Join-Path $env:TEMP "tingxie.log"
try {
    if ((Test-Path -LiteralPath $script:logPath) -and ((Get-Item -LiteralPath $script:logPath).Length -gt 400000)) {
        Remove-Item -LiteralPath $script:logPath -Force
    }
} catch { }
function Log([string]$m) {
    try { Add-Content -LiteralPath $script:logPath -Value ("{0:MM-dd HH:mm:ss.fff} {1}" -f (Get-Date), $m) -Encoding UTF8 } catch { }
}
Log "==== 启动 ===="

$script:vocabPath = Join-Path $script:root "vocab.json"
if (-not (Test-Path -LiteralPath $script:vocabPath)) {
    [System.Windows.Forms.MessageBox]::Show("找不到词表文件 vocab.json，请确认它和本程序在同一个文件夹。", "小学听写台")
    exit 1
}
$script:vocab = Get-Content -Raw -Encoding UTF8 -LiteralPath $script:vocabPath | ConvertFrom-Json

# ---------------- 状态 ----------------
$script:state        = "idle"     # idle / reading / waiting / paused / done
$script:queue        = @()
$script:idx          = -1
$script:deadline     = $null
$script:waitStart    = $null
$script:speakAt      = $null
$script:skipFlag     = $false
$script:pauseAt      = $null
$script:pauseMode    = "wait"
$script:bookKey      = ""
$script:unitKey      = "1"
$script:activeSynth  = $null
$script:lastAsr      = ""
$script:lastAsrAt    = (Get-Date).AddMinutes(-5)
$script:micTestOn    = $false
$script:micTestEnd   = $null
$script:micTestHit   = ""
$script:micPeak      = 0
$script:needAsrResume = $false
$script:bootCheck    = $false
$script:bootEnd      = $null

# ---------------- 语音合成 ----------------
$script:synth = New-Object System.Speech.Synthesis.SpeechSynthesizer
$script:synth.Volume = 100
$script:cnVoice = ""
try { $script:cnVoice = $script:synth.Voice.Name } catch { }
try { $script:synth.SelectVoice("Microsoft Huihui Desktop"); $script:cnVoice = $script:synth.Voice.Name } catch { Log "VOICE cn fail: $($_.Exception.Message)" }
if (-not $script:cnVoice) { try { $script:cnVoice = $script:synth.Voice.Name } catch { } }
$script:synthEn = $null
try {
    $script:synthEn = New-Object System.Speech.Synthesis.SpeechSynthesizer
    $script:synthEn.Volume = 100
    $script:synthEn.SelectVoice("Microsoft Zira Desktop")
} catch {
    $script:synthEn = $script:synth
    Log "VOICE en fallback"
}
$script:activeSynth = $script:synth
Log "VOICE cn=[$($script:cnVoice)] en=[$(try { $script:synthEn.Voice.Name } catch { 'same' })]"

# ---------------- 自然语音（edge-tts + 本地缓存） ----------------
# 生成一次即落盘，之后离线播放；生成失败自动退回上面的系统语音
$script:engine    = "edge"
$script:voiceCn   = "zh-CN-XiaoxiaoNeural"
$script:voiceEn   = "en-US-AriaNeural"
$script:appDir    = if ($PSScriptRoot) { $PSScriptRoot } elseif ($PSCommandPath) { Split-Path -Parent $PSCommandPath } else { (Get-Location).Path }
$script:cacheDir  = Join-Path $script:appDir "voice_cache"
$script:pyExe     = "python"
$script:edgeReady = $false
$script:wmp       = $null
$script:playList  = @()
$script:playPos   = 0
$script:playedOk  = $false

if (-not (Test-Path $script:cacheDir)) { New-Item -ItemType Directory -Force $script:cacheDir | Out-Null }
try {
    $script:wmp = New-Object -ComObject WMPlayer.OCX
    $script:wmp.settings.volume = 100
    $script:edgeReady = $true
    Log "EDGE ready"
} catch {
    $script:engine = "sapi"
    Log "EDGE init fail: $($_.Exception.Message)"
}

function Get-TtsKey([string]$text, [string]$voice, [int]$ratePct) {
    $md5 = [System.Security.Cryptography.MD5]::Create()
    $b = [System.Text.Encoding]::UTF8.GetBytes("$voice|$ratePct|$text")
    $h = [BitConverter]::ToString($md5.ComputeHash($b)) -replace "-", ""
    $md5.Dispose()
    $h.Substring(0, 24).ToLower()
}

function Get-TtsFile([string]$text, [string]$voice, [int]$ratePct) {
    if (-not $script:edgeReady -or -not $text) { return $null }
    $mp3 = Join-Path $script:cacheDir ("{0}.mp3" -f (Get-TtsKey $text $voice $ratePct))
    if ((Test-Path $mp3) -and (Get-Item $mp3).Length -gt 1000) { return $mp3 }
    $rateStr = if ($ratePct -ge 0) { "+$ratePct%" } else { "$ratePct%" }
    # 临时文件名带进程号，避免和后台预生成进程撞车
    $tmp = "$mp3.$PID.part"
    try {
        $env:PYTHONIOENCODING = "utf-8"
        & $script:pyExe -m edge_tts --voice $voice "--rate=$rateStr" --text $text --write-media $tmp 2>$null | Out-Null
        if ((Test-Path $tmp) -and (Get-Item $tmp).Length -gt 1000) {
            Move-Item -LiteralPath $tmp -Destination $mp3 -Force
            return $mp3
        }
    } catch { }
    if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
    return $null
}

function Play-SpeechFiles([string[]]$files) {
    $script:playList = @($files | Where-Object { $_ })
    $script:playPos = 0
    $script:playedOk = $false
    if ($script:playList.Count -eq 0) { return $false }
    try {
        $script:wmp.URL = $script:playList[0]
        $script:wmp.controls.play()
        return $true
    } catch {
        Log "PLAY fail: $($_.Exception.Message)"
        return $false
    }
}

function Stop-AllAudio {
    try { $script:synth.SpeakAsyncCancelAll() } catch { }
    if ($script:synthEn -ne $script:synth) { try { $script:synthEn.SpeakAsyncCancelAll() } catch { } }
    try { if ($script:wmp) { $script:wmp.controls.stop() } } catch { }
    $script:playList = @()
    $script:playPos = 0
    $script:playedOk = $false
}

# 后台把整组词的音频先合成好，播放时就不用等
function Start-Pregen {
    if ($script:engine -ne "edge" -or -not $script:edgeReady) { return }
    $rep = Get-Reps
    $isEn = ($script:vocab.books.$script:bookKey.type -eq "en")
    $jobs = New-Object System.Collections.ArrayList
    $i = 0
    foreach ($w in $script:queue) {
        $i++
        if ($isEn) {
            if ($chkZh.Checked -and $w.zh) {
                $t1 = "第 $i 个，$($w.zh)"
                [void]$jobs.Add([pscustomobject]@{
                    text  = $t1; voice = $script:voiceCn; rate = "-10%"
                    out   = (Join-Path $script:cacheDir ("{0}.mp3" -f (Get-TtsKey $t1 $script:voiceCn -10)))
                })
            }
            $t2 = (("$($w.text). ") * $rep).Trim()
            [void]$jobs.Add([pscustomobject]@{
                text  = $t2; voice = $script:voiceEn; rate = "-15%"
                out   = (Join-Path $script:cacheDir ("{0}.mp3" -f (Get-TtsKey $t2 $script:voiceEn -15)))
            })
        } else {
            $body = if ($rep -le 1) { "$($w.text)。" } else { (("$($w.text)。") * $rep).Trim() }
            $t = "第 $i 个，$body"
            [void]$jobs.Add([pscustomobject]@{
                text  = $t; voice = $script:voiceCn; rate = "-20%"
                out   = (Join-Path $script:cacheDir ("{0}.mp3" -f (Get-TtsKey $t $script:voiceCn -20)))
            })
        }
    }
    $missing = @($jobs | Where-Object { -not (Test-Path $_.out) })
    if ($missing.Count -eq 0) { return }
    $py = Join-Path $script:appDir "pregen_tts.py"
    if (-not (Test-Path $py)) { return }
    $jobFile = Join-Path $script:cacheDir "_jobs.json"
    ConvertTo-Json -InputObject @($missing) -Depth 5 -Compress | Set-Content -Encoding utf8 $jobFile
    try {
        Start-Process -FilePath $script:pyExe -ArgumentList @($py, $jobFile) -WindowStyle Hidden | Out-Null
        Log "PREGEN queued $($missing.Count)"
    } catch { Log "PREGEN fail: $($_.Exception.Message)" }
}

# ---------------- 语音识别 ----------------
$script:recog = New-Object System.Speech.Recognition.SpeechRecognitionEngine
$script:micOk = $false
try {
    $script:recog.SetInputToDefaultAudioDevice()
    $script:micOk = $true
} catch { Log "MIC DEVICE FAIL: $($_.Exception.Message)" }
try { Log ("MIC fmt " + $script:recog.AudioFormat.SamplesPerSecond + "Hz " + $script:recog.AudioFormat.Channels + "ch") } catch { }

$choices = New-Object System.Speech.Recognition.Choices
$choices.Add([string[]]@("好了", "好", "下一题", "下一个", "下一个吧", "过了", "写完", "写完了", "换一个", "可以了", "完成"))
$zhCN = New-Object System.Globalization.CultureInfo("zh-CN")
$gb = New-Object System.Speech.Recognition.GrammarBuilder
$gb.Culture = $zhCN
$gb.Append($choices)
try { $script:recog.LoadGrammar((New-Object System.Speech.Recognition.Grammar($gb))) } catch { Log "GRAMMAR FAIL: $($_.Exception.Message)" }

# 关键：不要用 BabbleTimeout（它会在噪声里反复掐断识别），InitialSilence 设长
try {
    $script:recog.InitialSilenceTimeout = [TimeSpan]::FromMinutes(30)
    $script:recog.BabbleTimeout        = [TimeSpan]::Zero
    $script:recog.EndSilenceTimeout    = [TimeSpan]::FromMilliseconds(600)
} catch { Log "TIMEOUT CFG FAIL: $($_.Exception.Message)" }

Register-ObjectEvent -InputObject $script:recog -EventName SpeechRecognized  -SourceIdentifier "dt_asr"  | Out-Null
Register-ObjectEvent -InputObject $script:recog -EventName RecognizeCompleted -SourceIdentifier "dt_done" | Out-Null

# ---------------- 界面 ----------------
$font = New-Object System.Drawing.Font("Microsoft YaHei UI", 10)
$form = New-Object System.Windows.Forms.Form
$form.Text = "听写台 · 自主练习"
$form.Size = New-Object System.Drawing.Size(1120, 700)
$form.StartPosition = "Manual"
$wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$form.Location = New-Object System.Drawing.Point(
    [int]([math]::Max(0, ($wa.Width - 1120) / 2)),
    [int]([math]::Max(0, ($wa.Height - 700) / 2 - 20)))
$form.Font = $font
$form.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 251)

function New-Label($text, $x, $y, $w, $h, $size = 10, $bold = $false) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text
    $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($w, $h)
    $style = if ($bold) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }
    $l.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", $size, $style)
    $l
}

# 指令输入
$lblCmd = New-Label "对孩子说一句话（也可以直接选下面的册别和单元）：" 24 18 500 24 10 $true
$txtCmd = New-Object System.Windows.Forms.TextBox
$txtCmd.Location = New-Object System.Drawing.Point(24, 46)
$txtCmd.Size = New-Object System.Drawing.Size(700, 30)
$txtCmd.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 11)
$txtCmd.Text = "请将语文第三单元的重点词和短语报听写"  # 示例说法；实际可选册别以本地词表为准
$btnStart = New-Object System.Windows.Forms.Button
$btnStart.Text = "开始听写"
$btnStart.Location = New-Object System.Drawing.Point(740, 44)
$btnStart.Size = New-Object System.Drawing.Size(200, 34)
$btnStart.BackColor = [System.Drawing.Color]::FromArgb(64, 120, 220)
$btnStart.ForeColor = [System.Drawing.Color]::White
$btnStart.FlatStyle = "Flat"
$btnStart.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 11, [System.Drawing.FontStyle]::Bold)

# 册别 / 单元 / 每词读 / 间隔（全部改用下拉，避免数字框在旧版 PowerShell 下改不动）
$lblBook = New-Label "册别" 24 96 40 24
$cbBook = New-Object System.Windows.Forms.ComboBox
$cbBook.Location = New-Object System.Drawing.Point(66, 92)
$cbBook.Size = New-Object System.Drawing.Size(140, 28)
$cbBook.DropDownStyle = "DropDownList"
# 册别下拉项由本地词表 vocab.json 的 books 键名动态生成，不写死具体教材
[void]$cbBook.Items.AddRange([string[]]@($script:vocab.books.PSObject.Properties.Name))

$lblUnit = New-Label "单元" 218 96 40 24
$cbUnit = New-Object System.Windows.Forms.ComboBox
$cbUnit.Location = New-Object System.Drawing.Point(260, 92)
$cbUnit.Size = New-Object System.Drawing.Size(110, 28)
$cbUnit.DropDownStyle = "DropDownList"

$lblRep = New-Label "每词读" 382 96 56 24
$cbRep = New-Object System.Windows.Forms.ComboBox
$cbRep.Location = New-Object System.Drawing.Point(440, 92)
$cbRep.Size = New-Object System.Drawing.Size(66, 28)
$cbRep.DropDownStyle = "DropDownList"
[void]$cbRep.Items.AddRange([string[]]@("1 遍", "2 遍", "3 遍"))
$cbRep.SelectedIndex = 1

$lblInt = New-Label "间隔" 518 96 40 24
$cbInt = New-Object System.Windows.Forms.ComboBox
$cbInt.Location = New-Object System.Drawing.Point(558, 92)
$cbInt.Size = New-Object System.Drawing.Size(80, 28)
$cbInt.DropDownStyle = "DropDown"     # 可以点选，也可以直接手输秒数
[void]$cbInt.Items.AddRange([string[]]@("5 秒", "10 秒", "15 秒", "20 秒", "25 秒", "30 秒", "45 秒", "60 秒"))
$cbInt.Text = "15 秒"

$chkRandom = New-Object System.Windows.Forms.CheckBox
$chkRandom.Text = "随机顺序"
$chkRandom.Location = New-Object System.Drawing.Point(656, 94)
$chkRandom.Size = New-Object System.Drawing.Size(100, 24)
$chkRandom.Checked = $false

$chkZh = New-Object System.Windows.Forms.CheckBox
$chkZh.Text = "英语报中文"
$chkZh.Location = New-Object System.Drawing.Point(770, 94)
$chkZh.Size = New-Object System.Drawing.Size(130, 24)
$chkZh.Checked = $false

# 语音引擎：自然语音（edge-tts，需联网生成一次后本地缓存） / 系统语音（离线保底）
$lblVoice = New-Label "语音" 912 96 40 24
$cbVoice = New-Object System.Windows.Forms.ComboBox
$cbVoice.Location = New-Object System.Drawing.Point(952, 92)
$cbVoice.Size = New-Object System.Drawing.Size(146, 28)
$cbVoice.DropDownStyle = "DropDownList"
[void]$cbVoice.Items.AddRange([string[]]@("自然语音（推荐）", "系统语音"))
$cbVoice.SelectedIndex = 0

# 大屏当前词
$lblNow = New-Label "准备就绪" 24 140 950 76 34 $true
$lblNow.ForeColor = [System.Drawing.Color]::FromArgb(30, 40, 60)

$lblProg = New-Label "" 24 218 500 26 12
$lblProg.ForeColor = [System.Drawing.Color]::FromArgb(110, 120, 140)

# 状态 + 识别信息（同一行）
$lblState = New-Label "" 24 244 950 26 12 $true
$lblState.ForeColor = [System.Drawing.Color]::FromArgb(60, 90, 150)

# 操作按钮
$btnAgain = New-Object System.Windows.Forms.Button
$btnAgain.Text = "重复这个词 (R)"
$btnAgain.Location = New-Object System.Drawing.Point(24, 280)
$btnAgain.Size = New-Object System.Drawing.Size(140, 38)

$btnSkip = New-Object System.Windows.Forms.Button
$btnSkip.Text = "跳过 (N)"
$btnSkip.Location = New-Object System.Drawing.Point(176, 280)
$btnSkip.Size = New-Object System.Drawing.Size(120, 38)

$btnPause = New-Object System.Windows.Forms.Button
$btnPause.Text = "暂停 (空格)"
$btnPause.Location = New-Object System.Drawing.Point(308, 280)
$btnPause.Size = New-Object System.Drawing.Size(130, 38)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text = "结束听写"
$btnStop.Location = New-Object System.Drawing.Point(450, 280)
$btnStop.Size = New-Object System.Drawing.Size(120, 38)

$btnMic = New-Object System.Windows.Forms.Button
$btnMic.Text = "麦克风测试"
$btnMic.Location = New-Object System.Drawing.Point(582, 280)
$btnMic.Size = New-Object System.Drawing.Size(120, 38)

$lblTip = New-Label "孩子写完一个词，说「好了」就跳下一个；不说话则按设定间隔自动往下。" 716 288 260 34 9
$lblTip.ForeColor = [System.Drawing.Color]::FromArgb(120, 130, 150)

# 词表预览
$lblList = New-Label "本次要听写的词：" 24 328 300 24 10 $true
$lst = New-Object System.Windows.Forms.ListBox
$lst.Location = New-Object System.Drawing.Point(24, 356)
$lst.Size = New-Object System.Drawing.Size(1070, 290)
$lst.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 10)
$lst.IntegralHeight = $false

$form.Controls.AddRange(@($lblCmd, $txtCmd, $btnStart, $lblBook, $cbBook, $lblUnit, $cbUnit,
    $lblRep, $cbRep, $lblInt, $cbInt, $chkRandom, $chkZh, $lblVoice, $cbVoice,
    $lblNow, $lblProg, $lblState, $btnAgain, $btnSkip, $btnPause, $btnStop, $btnMic,
    $lblTip, $lblList, $lst))

# ---------------- 参数读取 ----------------
function Get-Reps {
    $t = "$($cbRep.Text)"
    if ($t -match '(\d+)') { return [int]$Matches[1] }
    2
}
function Get-IntervalSeconds {
    $t = "$($cbInt.Text)"
    if ($t -match '(\d+)') {
        $v = [int]$Matches[1]
        if ($v -lt 2) { $v = 2 }
        if ($v -gt 300) { $v = 300 }
        return $v
    }
    15
}

# ---------------- 词表逻辑 ----------------
function Get-Units([string]$bookKey) {
    $u = $script:vocab.books.$bookKey.units
    @($u.PSObject.Properties.Name) | Sort-Object { if ($_ -eq "园地") { 99 } else { [int]$_ } }
}

function Update-UnitCombo {
    $cbUnit.Items.Clear()
    foreach ($k in (Get-Units $cbBook.SelectedItem)) {
        $name = if ($k -eq "园地") { "语文园地" } else { "第 $k 单元" }
        [void]$cbUnit.Items.Add($name)
    }
    if ($cbUnit.Items.Count -gt 0) { $cbUnit.SelectedIndex = 0 }
}

function Get-WordList([string]$bookKey, [string]$unitKey) {
    $raw = $script:vocab.books.$bookKey.units.$unitKey
    $isEn = ($script:vocab.books.$bookKey.type -eq "en")
    $out = New-Object System.Collections.ArrayList
    foreach ($x in $raw) {
        if ($isEn) { [void]$out.Add([pscustomobject]@{ text = $x.en; zh = $x.zh }) }
        else       { [void]$out.Add([pscustomobject]@{ text = $x;    zh = "" }) }
    }
    , $out
}

function Show-List {
    $lst.Items.Clear()
    $i = 1
    foreach ($w in $script:queue) {
        $show = $w.text
        if ($w.zh) { $show = "$($w.text)  ——  $($w.zh)" }
        [void]$lst.Items.Add(("{0,2}.  {1}" -f $i, $show))
        $i++
    }
}

# 中文数字 -> 数字
function Convert-CnNum([string]$s) {
    $map = @{ "一" = 1; "二" = 2; "两" = 2; "三" = 3; "四" = 4; "五" = 5; "六" = 6; "七" = 7; "八" = 8; "九" = 9; "十" = 10 }
    if ($s -match '^\d+$') { return [int]$s }
    if ($map.ContainsKey($s)) { return $map[$s] }
    return 0
}

function Parse-Command([string]$text) {
    $book = $cbBook.SelectedItem
    $allKeys = @($script:vocab.books.PSObject.Properties.Name)
    # 按学科关键词 + 上/下 从本地词表键名中匹配；匹配不到则保留当前选择。
    # 使用者如自定义了词表键名，可在这里补充对应关键词规则。
    $subject = if ($text -match "英语|English|english") { "英语" } elseif ($text -match "语文") { "语文" } else { "" }
    $season = if ($text -match "下") { "下" } elseif ($text -match "上") { "上" } else { "" }
    if ($subject) {
        $hit = $allKeys | Where-Object { $_ -match $subject -and (-not $season -or $_ -match $season) } | Select-Object -First 1
        if ($hit) { $book = $hit }
    } elseif ($season -and $book -match "上|下") {
        $other = if ($season -eq "下") { $book -replace "上", "下" } else { $book -replace "下", "上" }
        if ($allKeys -contains $other) { $book = $other }
    }

    $unit = 0
    if ($text -match "第\s*([一二两三四五六七八九十\d]+)\s*单元") { $unit = Convert-CnNum $Matches[1] }
    elseif ($text -match "[Uu]nit\s*(\d+)") { $unit = [int]$Matches[1] }

    [pscustomobject]@{ book = $book; unit = $unit }
}

# ---------------- 朗读 ----------------
function Esc([string]$s) {
    $s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;")
}

function Speak-Current {
    if ($script:idx -lt 0 -or $script:idx -ge $script:queue.Count) { return }
    $w = $script:queue[$script:idx]
    $isEn = ($script:vocab.books.$script:bookKey.type -eq "en")
    $n = $script:idx + 1
    $rep = Get-Reps

    # 先把上一句掐掉（跨音节词会拖尾），再读新的
    Stop-AllAudio

    $script:state = "reading"
    $script:skipFlag = $false
    $script:speakAt = Get-Date

    if ($script:engine -eq "edge" -and $script:edgeReady) {
        $lblNow.Text = $w.text
        $lblProg.Text = "第 $n 个 / 共 $($script:queue.Count) 个"
        $lblState.Text = "正在读第 $n 个…"
        $files = New-Object System.Collections.ArrayList
        $ok = $true
        if ($isEn) {
            if ($chkZh.Checked -and $w.zh) {
                $f1 = Get-TtsFile ("第 $n 个，$($w.zh)") $script:voiceCn -10
                if ($f1) { [void]$files.Add($f1) } else { $ok = $false }
            }
            $t2 = (("$($w.text). ") * $rep).Trim()
            $f2 = Get-TtsFile $t2 $script:voiceEn -15
            if ($f2) { [void]$files.Add($f2) } else { $ok = $false }
        } else {
            $body = if ($rep -le 1) { "$($w.text)。" } else { (("$($w.text)。") * $rep).Trim() }
            $f = Get-TtsFile ("第 $n 个，$body") $script:voiceCn -20
            if ($f) { [void]$files.Add($f) } else { $ok = $false }
        }
        if ($ok -and $files.Count -gt 0) {
            if (Play-SpeechFiles $files) {
                Log "SPEAK(edge) #$n [$($w.text)] rep=$rep files=$($files.Count)"
                return
            }
        }
        Log "SPEAK(edge) fallback #$n [$($w.text)]"
        # 合成失败就退回系统语音，不让孩子干等
    }

    $body = ""
    for ($k = 0; $k -lt $rep; $k++) {
        if ($k -gt 0) { $body += "<break time='1100ms'/>" }
        $body += (Esc $w.text)
    }
    if ($isEn) {
        if ($chkZh.Checked -and $w.zh) {
            # 先中文报意思，再用英文语音读单词：同一个 SSML 里切换 voice
            $cnv = $script:cnVoice
            $env2 = ""
            try { $env2 = $script:synthEn.Voice.Name } catch { }
            if ($env2 -and $env2 -ne $cnv) {
                $ssml = "<speak version='1.0' xmlns='http://www.w3.org/2001/10/synthesis' xml:lang='zh-CN'><voice name='$cnv'><prosody rate='-10%'>第 $n 个，$(Esc $w.zh)</prosody></voice><break time='800ms'/><voice name='$env2' xml:lang='en-US'><prosody rate='-15%'>$body</prosody></voice></speak>"
            } else {
                # 只有一个语音时退回整段中文朗读
                $ssml = "<speak version='1.0' xmlns='http://www.w3.org/2001/10/synthesis' xml:lang='zh-CN'><prosody rate='-10%'>第 $n 个，$(Esc $w.zh)<break time='800ms'/>$body</prosody></speak>"
            }
            $script:activeSynth = $script:synth
        } else {
            $lead = "Number $n."
            $ssml = "<speak version='1.0' xmlns='http://www.w3.org/2001/10/synthesis' xml:lang='en-US'><prosody rate='-15%'>$lead<break time='400ms'/>$body</prosody></speak>"
            $script:activeSynth = $script:synthEn
        }
    } else {
        $lead = "第 $n 个，"
        $ssml = "<speak version='1.0' xmlns='http://www.w3.org/2001/10/synthesis' xml:lang='zh-CN'><prosody rate='-20%'>$lead<break time='400ms'/>$body</prosody></speak>"
        $script:activeSynth = $script:synth
    }

    $script:state = "reading"
    $script:skipFlag = $false
    $script:speakAt = Get-Date
    try {
        $script:activeSynth.SpeakSsmlAsync($ssml) | Out-Null
        Log "SPEAK #$n [$($w.text)] rep=$rep"
    } catch {
        Log "SPEAK FAIL #$n : $($_.Exception.Message)"
        Start-Wait
        return
    }
    $lblNow.Text = $w.text
    $lblProg.Text = "第 $n 个 / 共 $($script:queue.Count) 个"
    $lblState.Text = "正在读第 $n 个…"
}

function Start-Wait {
    $script:state = "waiting"
    $script:waitStart = Get-Date
    $script:deadline = (Get-Date).AddSeconds((Get-IntervalSeconds))
    $script:skipFlag = $false
    Log "WAIT $([int]((Get-IntervalSeconds)))s"
}

function Next-Word {
    if ($script:idx + 1 -ge $script:queue.Count) {
        Finish
        return
    }
    $script:idx++
    Speak-Current
}

function Finish {
    $script:state = "done"
    $lblNow.Text = "听写结束"
    $lblState.Text = "这组共 $($script:queue.Count) 个词，读完啦。"
    Log "DONE total=$($script:queue.Count)"
    $doneText = "听写结束，请对照检查。"
    if ($script:engine -eq "edge" -and $script:edgeReady) {
        $f = Get-TtsFile $doneText $script:voiceCn -10
        if ($f -and (Play-SpeechFiles @($f))) { return }
    }
    try { $script:synth.SpeakAsync($doneText) | Out-Null } catch { }
}

function Start-Dictation {
    $parsed = Parse-Command $txtCmd.Text
    if ($parsed.book) {
        $i = $cbBook.Items.IndexOf($parsed.book)
        if ($i -ge 0 -and $cbBook.SelectedIndex -ne $i) { $cbBook.SelectedIndex = $i }
    }
    if ($parsed.unit -gt 0) {
        $keys = Get-Units $cbBook.SelectedItem
        $target = "$($parsed.unit)"
        $pos = [array]::IndexOf([object[]]$keys, $target)
        if ($pos -ge 0) { $cbUnit.SelectedIndex = $pos }
        else {
            [System.Windows.Forms.MessageBox]::Show("这本教材里没有第 $($parsed.unit) 单元。", "小学听写台") | Out-Null
            return
        }
    }
    $script:bookKey = $cbBook.SelectedItem
    $unitName = $cbUnit.SelectedItem
    $script:unitKey = if ($unitName -eq "语文园地") { "园地" } else { ($unitName -replace "[^0-9]", "") }

    $list = Get-WordList $script:bookKey $script:unitKey
    if ($list.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("这个单元没有取到词。", "小学听写台") | Out-Null
        return
    }
    if ($chkRandom.Checked) {
        $script:queue = @($list | Get-Random -Count $list.Count)
    } else {
        $script:queue = @($list)
    }
    Show-List
    $script:idx = -1
    # 把用户手输的值规范化显示，避免 "12" 和 "12 秒" 两种写法混着
    $cbInt.Text = "$(Get-IntervalSeconds) 秒"
    $cbRep.Text = "$(Get-Reps) 遍"
    Log "START $($script:bookKey) 单元$($script:unitKey) 共$($script:queue.Count)个 间隔$(Get-IntervalSeconds)s 每词$(Get-Reps)遍"
    Start-Pregen
    Next-Word
}

# ---------------- 定时器（全部靠轮询，不依赖朗读完成事件） ----------------
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 100
$timer.Add_Tick({
  try {
    # A. 语音识别结果
    $evts = Get-Event -SourceIdentifier "dt_asr" -ErrorAction SilentlyContinue
    if ($evts) {
        foreach ($e in $evts) {
            $r = $e.SourceEventArgs.Result
            Remove-Event -EventIdentifier $e.EventIdentifier -ErrorAction SilentlyContinue
            if ($r) {
                $cf = [math]::Round($r.Confidence, 2)
                Log "ASR '$($r.Text)' c=$cf st=$($script:state)"
                if ($r.Confidence -ge 0.45) {
                    $script:lastAsr = "$($r.Text)（$cf）"
                    if ($script:micTestOn -and -not $script:micTestHit) {
                        $script:micTestHit = "$($r.Text)，置信度 $cf"
                    }
                    if ($script:state -eq "waiting") {
                        $el2 = ((Get-Date) - $script:waitStart).TotalMilliseconds
                        if ($el2 -gt 600) {
                            $script:skipFlag = $true
                            Log "  -> 语音跳过"
                        }
                    }
                }
            }
        }
    }

    # B. 识别器静音结束 -> 立刻重新打开
    $dn = Get-Event -SourceIdentifier "dt_done" -ErrorAction SilentlyContinue
    if ($dn) {
        foreach ($e in $dn) {
            Remove-Event -EventIdentifier $e.EventIdentifier -ErrorAction SilentlyContinue
            $cd = $false
            try { $cd = $e.SourceEventArgs.Cancelled } catch { }
            Log "ASR-COMPLETE cancelled=$cd"
            if (-not $cd) {
                try { $script:recog.RecognizeAsync([System.Speech.Recognition.RecognizeMode]::Multiple) } catch { }
            }
        }
    }

    # B2. 识别器意外停掉的话，重新打开（不动音频设备，避免 SAPI 之后不再采集）
    if ($script:needAsrResume) {
        try {
            $script:recog.RecognizeAsync([System.Speech.Recognition.RecognizeMode]::Multiple)
            $script:needAsrResume = $false
            Log "ASR resume ok (retry)"
        } catch { }
    }

    # C. 麦克风电平（仅在测试期间订阅，避免事件洪水卡界面）
    $lvs = Get-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
    if ($lvs) {
        foreach ($e in $lvs) {
            $l = $e.SourceEventArgs.AudioLevel
            if ($l -gt $script:micPeak) { $script:micPeak = $l }
            Remove-Event -EventIdentifier $e.EventIdentifier -ErrorAction SilentlyContinue
        }
    }

    # D0. 启动时自动看一眼麦克风通不通
    if ($script:bootCheck) {
        if ((Get-Date) -ge $script:bootEnd) {
            $script:bootCheck = $false
            Unregister-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
            if ($script:micPeak -le 0) {
                $lblState.Text = "麦克风没有收到任何声音 ⚠ 点「麦克风测试」再试；或检查 系统设置 → 隐私 → 麦克风"
                Log "BOOT MIC no signal"
            } else {
                $lblState.Text = "麦克风已就绪（环境音量 $($script:micPeak)/100），点「开始听写」即可。"
                Log "BOOT MIC ok peak=$($script:micPeak)"
            }
        } else {
            $lblState.Text = "正在检查麦克风…（$($script:micPeak)/100）"
        }
    }

    # D. 麦克风测试
    if ($script:micTestOn) {
        $leftT = [math]::Ceiling(($script:micTestEnd - (Get-Date)).TotalSeconds)
        if ($script:micTestHit) {
            $script:micTestOn = $false
            Unregister-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
            $btnMic.Text = "麦克风测试"
            $lblState.Text = "麦克风正常 ✓ 识别到「$($script:micTestHit)」"
            Log "MICTEST OK $($script:micTestHit)"
        } elseif ($leftT -le 0) {
            $script:micTestOn = $false
            Unregister-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
            $btnMic.Text = "麦克风测试"
            if ($script:micPeak -le 0) {
                $lblState.Text = "没收到任何声音 ✗ 检查：Windows 设置 → 隐私和安全性 → 麦克风 是否允许桌面应用访问；以及右下角喇叭 → 声音设置里的输入设备"
            } else {
                $lblState.Text = "有声音（峰值 $($script:micPeak)/100）但没识别出「好了」，请离麦克风近一点再说一次"
            }
            Log "MICTEST FAIL peak=$($script:micPeak)"
        } else {
            $lblState.Text = "正在听… 请说「好了」（剩 $leftT 秒，峰值 $($script:micPeak)/100）"
        }
    }

    # E. 朗读中：轮询播放状态判断是否读完
    if ($script:state -eq "reading") {
        $el = ((Get-Date) - $script:speakAt).TotalMilliseconds
        if ($el -gt 650) {
            if ($script:engine -eq "edge" -and $script:edgeReady) {
                $ps2 = 0
                try { $ps2 = [int]$script:wmp.playState } catch { }
                if ($ps2 -eq 3) { $script:playedOk = $true }
                if (-not $script:playedOk) {
                    # 还没真正进入播放（首帧加载中），别急着判读完了
                    if ($el -gt 30000) { Log "READ-TIMEOUT(edge) 未开播 el=$([int]$el) ps=$ps2"; Start-Wait; return }
                    return
                }
                if ($ps2 -eq 8 -or $ps2 -eq 1) {
                    $script:playPos++
                    if ($script:playPos -lt $script:playList.Count) {
                        # 还有下一段（比如中文释义读完接着读单词）
                        try {
                            $script:wmp.URL = $script:playList[$script:playPos]
                            $script:wmp.controls.play()
                        } catch { }
                        $script:speakAt = Get-Date
                        $script:playedOk = $false
                    } else {
                        Log "READ-DONE(edge) el=$([int]$el)"
                        if ($script:skipFlag) { $script:skipFlag = $false; Next-Word }
                        else { Start-Wait }
                    }
                    return
                }
                if ($el -gt 30000) {
                    Log "READ-TIMEOUT(edge) el=$([int]$el) ps=$ps2"
                    Start-Wait
                    return
                }
            } else {
                $st = [System.Speech.Synthesis.SynthesizerState]::Speaking
                try { $st = $script:activeSynth.State } catch { }
                $stateName = "?"
                try { $stateName = $st.ToString() } catch { }
                if ($st -eq [System.Speech.Synthesis.SynthesizerState]::Ready) {
                    Log "READ-DONE el=$([int]$el)"
                    if ($script:skipFlag) { $script:skipFlag = $false; Next-Word }
                    else { Start-Wait }
                } elseif ($el -gt 30000) {
                    Log "READ-TIMEOUT el=$([int]$el) state=$stateName"
                    Start-Wait
                }
            }
        }
    }

    # F. 等待回答
    if ($script:state -eq "waiting") {
        if ($script:skipFlag) {
            $script:skipFlag = $false
            Next-Word
        } else {
            $left = [math]::Ceiling(($script:deadline - (Get-Date)).TotalSeconds)
            if ($left -le 0) {
                Log "TIMEOUT advance"
                Next-Word
            } else {
                $asrShow = if ($script:lastAsr) { " ｜ 上次听到：$($script:lastAsr)" } else { "" }
                $lblState.Text = "等待回答… 还剩 $left 秒（说「好了」可提前）$asrShow"
            }
        }
    }
  } catch {
    Log "TICK ERROR: $($_.Exception.Message)"
  }
})

# ---------------- 按钮事件 ----------------
$btnStart.Add_Click({ Start-Dictation })

$btnAgain.Add_Click({
    if ($script:queue.Count -gt 0 -and $script:idx -ge 0) { Speak-Current }
})

$btnSkip.Add_Click({
    if ($script:queue.Count -gt 0 -and ($script:state -eq "waiting" -or $script:state -eq "reading")) { $script:skipFlag = $true }
})

$btnPause.Add_Click({
    if ($script:state -eq "waiting") {
        $script:pauseAt = ($script:deadline - (Get-Date)).TotalSeconds
        $script:pauseMode = "wait"
        $script:state = "paused"
        $lblState.Text = "已暂停"
        $btnPause.Text = "继续 (空格)"
    } elseif ($script:state -eq "reading") {
        $script:pauseMode = "read"
        $script:state = "paused"
        Stop-AllAudio
        $lblState.Text = "已暂停"
        $btnPause.Text = "继续 (空格)"
    } elseif ($script:state -eq "paused") {
        if ($script:pauseMode -eq "read") {
            Speak-Current
        } else {
            $script:deadline = (Get-Date).AddSeconds([math]::Max(1, $script:pauseAt))
            $script:state = "waiting"
        }
        $btnPause.Text = "暂停 (空格)"
    }
})

$btnStop.Add_Click({
    $script:state = "idle"
    $script:deadline = $null
    Stop-AllAudio
    $lblNow.Text = "已结束"
    $lblState.Text = ""
    Log "STOP"
})

$btnMic.Add_Click({
    if ($script:micTestOn) {
        $script:micTestOn = $false
        Unregister-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
        $btnMic.Text = "麦克风测试"
        return
    }
    if (-not $script:micOk) {
        $lblState.Text = "没有可用的录音设备 ✗ 请检查麦克风是否插好、是否被系统禁用"
        return
    }
    Unregister-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
    $script:bootCheck = $false
    try {
        Register-ObjectEvent -InputObject $script:recog -EventName AudioLevelUpdated -SourceIdentifier "dt_lvl" | Out-Null
    } catch { }
    $script:micPeak = 0
    $script:micTestHit = ""
    $script:micTestOn = $true
    $script:micTestEnd = (Get-Date).AddSeconds(12)
    $btnMic.Text = "停止测试"
    $lblState.Text = "正在听… 请说「好了」"
    Log "MICTEST begin"
    try { $script:recog.RecognizeAsync([System.Speech.Recognition.RecognizeMode]::Multiple) } catch { }
})

$cbBook.Add_SelectedIndexChanged({ Update-UnitCombo })

$cbVoice.Add_SelectedIndexChanged({
    if ($cbVoice.SelectedIndex -eq 0) {
        $script:engine = if ($script:edgeReady) { "edge" } else { "sapi" }
        if (-not $script:edgeReady) { $lblState.Text = "自然语音组件没启用，已自动改用系统语音" }
    } else {
        $script:engine = "sapi"
    }
    Stop-AllAudio
    Log "ENGINE=$($script:engine)"
})

# 快捷键：只在焦点不在输入控件时才响应，避免打字被吃掉
$form.KeyPreview = $true
$form.Add_KeyDown({
    $ac = $form.ActiveControl
    if ($ac -is [System.Windows.Forms.TextBox]) { return }
    if ($ac -is [System.Windows.Forms.ComboBox]) { return }
    if ($ac -is [System.Windows.Forms.NumericUpDown]) { return }
    $k = ""
    try { $k = $e.KeyCode.ToString() } catch { return }
    if ($k -eq "R")      { if ($script:queue.Count -gt 0 -and $script:idx -ge 0) { Speak-Current }; $e.SuppressKeyPress = $true }
    elseif ($k -eq "N")  { if ($script:queue.Count -gt 0) { $script:skipFlag = $true }; $e.SuppressKeyPress = $true }
    elseif ($k -eq "Space") { $btnPause.PerformClick(); $e.SuppressKeyPress = $true }
    elseif ($k -eq "Escape") { $btnStop.PerformClick(); $e.SuppressKeyPress = $true }
})

$form.Add_Shown({
    $form.WindowState = [System.Windows.Forms.FormWindowState]::Normal
    $form.Activate()
    Update-UnitCombo
    if ($script:micOk) {
        try { $script:recog.RecognizeAsync([System.Speech.Recognition.RecognizeMode]::Multiple) } catch { }
        Log "ASR started"
        # 开窗先花 4 秒看一眼麦克风有没有声音，省得用户不知道为什么不响应
        Unregister-Event -SourceIdentifier "dt_lvl" -ErrorAction SilentlyContinue
        try { Register-ObjectEvent -InputObject $script:recog -EventName AudioLevelUpdated -SourceIdentifier "dt_lvl" | Out-Null } catch { }
        $script:micPeak = 0
        $script:bootCheck = $true
        $script:bootEnd = (Get-Date).AddSeconds(4)
        $lblState.Text = "正在检查麦克风…"
    } else {
        $lblState.Text = "麦克风不可用，按按钮测试或检查系统录音设备"
    }
    $timer.Start()
})

$form.Add_FormClosing({
    $timer.Stop()
    try { $script:recog.RecognizeAsyncCancel() } catch { }
    try { $script:synth.Dispose() } catch { }
    Log "==== 退出 ===="
})

# ---------------- 自检模式 ----------------
if ($SelfTest) {
    "词表载入：$($script:vocab.books.PSObject.Properties.Name -join ' / ')"
    foreach ($b in $script:vocab.books.PSObject.Properties) {
        $units = Get-Units $b.Name
        "  $($b.Name): 单元 $($units -join ',')"
    }
    "解析『请将英语第二单元的重点词和短语报听写』-> " + (Parse-Command "请将英语第二单元的重点词和短语报听写" | ConvertTo-Json -Compress)
    "解析『请将语文第四单元的重点词和短语报听写』-> " + (Parse-Command "请将语文第四单元的重点词和短语报听写" | ConvertTo-Json -Compress)
    exit 0
}

# ---------------- 外部调用：带一句话直接开报 ----------------
if ($AutoStart -and $Command) {
    $txtCmd.Text = $Command
    Log "AUTOSTART cmd=$Command"
    $script:autoTimer = New-Object System.Windows.Forms.Timer
    $script:autoTimer.Interval = 5000
    $script:autoTimer.Add_Tick({
        $script:autoTimer.Stop()
        if ($script:state -eq "idle") {
            Log "AUTOSTART 触发 Start-Dictation"
            Start-Dictation
        }
    })
    $script:autoTimer.Start()
}

[void]$form.ShowDialog()
