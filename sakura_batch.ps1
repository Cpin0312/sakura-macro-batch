# サクラマクロ一括実行 + ログ統計 (PowerShell + WinForms)
# sakura_batch.bat から起動します
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
. (Join-Path $PSScriptRoot 'sakura_macro_engine.ps1')   # .mac 互換レイヤー
. (Join-Path $PSScriptRoot 'sakura_stats.ps1')          # 統計レイヤー

$iniPath = Join-Path $PSScriptRoot 'sakura_batch.json'

# ---- ゆる妖精カラー ----
$cBg   = [Drawing.ColorTranslator]::FromHtml('#fdf6ec')
$cInk  = [Drawing.ColorTranslator]::FromHtml('#4a3a35')
$cMain = [Drawing.ColorTranslator]::FromHtml('#f08a7e')
$cSub  = [Drawing.ColorTranslator]::FromHtml('#9ad9c4')
$cGold = [Drawing.ColorTranslator]::FromHtml('#ffe197')
$font  = New-Object Drawing.Font('Meiryo UI', 9.5)
$fontB = New-Object Drawing.Font('Meiryo UI', 9.5, [Drawing.FontStyle]::Bold)

$form = New-Object Windows.Forms.Form
$form.Text = '(・ω・) サクラマクロ一括実行 + ログ統計'
$form.Size = New-Object Drawing.Size(760, 960)
$form.StartPosition = 'CenterScreen'
$form.BackColor = $cBg; $form.ForeColor = $cInk; $form.Font = $font
$form.AutoScroll = $true

$tip = New-Object Windows.Forms.ToolTip
$script:y = 10
function Add-Label($text, $x, $y, [switch]$bold) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $text; $l.AutoSize = $true
    if ($bold) { $l.Font = $fontB }
    $l.Location = New-Object Drawing.Point($x, $y)
    $form.Controls.Add($l); return $l
}
function Add-Text($x, $y, $w, $example) {
    $t = New-Object Windows.Forms.TextBox
    $t.Location = New-Object Drawing.Point($x, $y); $t.Width = $w
    if ($example) { $tip.SetToolTip($t, "例: $example") }
    $form.Controls.Add($t); return $t
}
function Add-Field($label, $example, $w = 710) {
    [void](Add-Label $label 14 $script:y -bold)
    $t = Add-Text 14 ($script:y + 20) $w $example
    $script:y += 48
    return $t
}
function New-Button($text, $x, $y, $w, $color) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text; $b.Font = $fontB
    $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size($w, 30)
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderColor = $cInk; $b.FlatAppearance.BorderSize = 2
    $b.BackColor = $color; $b.ForeColor = $cInk
    $form.Controls.Add($b); return $b
}
function New-Combo($x, $y, $w, $items) {
    $c = New-Object Windows.Forms.ComboBox
    $c.DropDownStyle = 'DropDownList'
    [void]$c.Items.AddRange($items); $c.SelectedIndex = 0
    $c.Location = New-Object Drawing.Point($x, $y); $c.Width = $w
    $form.Controls.Add($c); return $c
}
function Add-Section($text) {
    $l = Add-Label $text 10 $script:y -bold
    $l.BackColor = $cGold; $l.Padding = New-Object Windows.Forms.Padding(4, 2, 4, 2)
    $script:y += 28
}

# ============ 1. マクロ実行の設定 ============
Add-Section '■ マクロ実行'
$tRoot   = Add-Field 'フォルダのパス' 'C:\data\logs'
$tMacro  = Add-Field 'サクラエディタのマクロパス(.mac)' 'C:\macro\join_lines.mac'
[void](Add-Label 'ファイル絞込み(; 区切り)' 14 $script:y -bold)
$tFilter = Add-Text 14 ($script:y + 20) 420 '*.log;*.txt'
[void](Add-Label '文字コード' 450 $script:y -bold)
$cEnc = New-Combo 450 ($script:y + 20) 120 @('Shift_JIS', 'UTF-8')
$script:y += 48
$tOut    = Add-Field '出力ファイルの絶対パス(実行ごとに _日時 が付きます)' 'C:\data\result.txt'

# ============ 2. 統計の設定 ============
Add-Section '■ 統計'
[void](Add-Label '文言ファイル(1行に「分類|文言」)' 14 $script:y -bold)
$tPhrase = Add-Text 14 ($script:y + 20) 560 'C:\data\words.txt'
$bPhraseOpen = New-Button '開く' 584 ($script:y + 17) 64 $cSub
$bPhraseNew  = New-Button '見本作成' 652 ($script:y + 17) 76 $cSub
$script:y += 48
$tUnknown = Add-Field '未登録として拾うキーワード(; 区切り。登録した文言に当たらない行のうち、これを含むもの)' 'ERROR;WARN;Warning;Alarm;異常;エラー'

[void](Add-Label '日付の取り出し(正規表現。( ) の中が日付)' 14 $script:y -bold)
$tDate = Add-Text 14 ($script:y + 20) 420 '^\s*(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})'
[void](Add-Label '日付の単位' 450 $script:y -bold)
$cUnit = New-Combo 450 ($script:y + 20) 120 @('日', '月')
$script:y += 48

[void](Add-Label '装置の取り方' 14 $script:y -bold)
$cDev = New-Combo 14 ($script:y + 20) 220 @('最後の子フォルダ名', '上からN番目のフォルダ', '行から正規表現')
$lDevParam = Add-Label '(設定なし)' 250 $script:y -bold
$tDevParam = Add-Text 250 ($script:y + 20) 474 ''
$script:y += 48
$updateDev = {
    switch ($cDev.SelectedIndex) {
        0 { $lDevParam.Text = '(設定なし:ファイルが入っているフォルダ名が装置)'; $tDevParam.Enabled = $false }
        1 { $lDevParam.Text = 'N(フォルダのパスから数えて何番目か。1=すぐ下)'; $tDevParam.Enabled = $true; if (-not $tDevParam.Text) { $tDevParam.Text = '1' } }
        2 { $lDevParam.Text = '正規表現(( ) の中が装置名)'; $tDevParam.Enabled = $true; if (-not $tDevParam.Text) { $tDevParam.Text = 'EQP=(\w+)' } }
    }
}
$cDev.Add_SelectedIndexChanged($updateDev)
& $updateDev

# ============ 3. ボタンと一覧 ============
$bList = New-Button '① フォルダ一覧' 14 $script:y 160 $cMain
$lList = Add-Label '最後の子フォルダ一覧' 190 ($script:y + 6) -bold
$bAll  = New-Button '全選択' 554 $script:y 80 $cSub
$bNone = New-Button '全解除' 644 $script:y 80 $cSub
$script:y += 36

$list = New-Object Windows.Forms.CheckedListBox
$list.Location = New-Object Drawing.Point(14, $script:y)
$list.Size = New-Object Drawing.Size(710, 150)
$list.CheckOnClick = $true
$form.Controls.Add($list)
$script:y += 158

$bRun  = New-Button '② 実行(マクロ+統計)' 14 $script:y 200 $cMain
$bStat = New-Button '③ 統計だけ(出力ファイルを複数選択)' 224 $script:y 290 $cSub
$chkOpen = New-Object Windows.Forms.CheckBox
$chkOpen.Text = '終わったらレポートを開く'; $chkOpen.Checked = $true; $chkOpen.AutoSize = $true
$chkOpen.Location = New-Object Drawing.Point(530, ($script:y + 6))
$form.Controls.Add($chkOpen)
$script:y += 40

$log = New-Object Windows.Forms.TextBox
$log.Multiline = $true; $log.ScrollBars = 'Vertical'; $log.ReadOnly = $true
$log.Font = New-Object Drawing.Font('Consolas', 9)
$log.Location = New-Object Drawing.Point(14, $script:y)
$log.Size = New-Object Drawing.Size(710, 150)
$form.Controls.Add($log)

function Write-Log($s) {
    $log.AppendText($s + "`r`n")
    [Windows.Forms.Application]::DoEvents()
}
function Show-Msg($s) { [void][Windows.Forms.MessageBox]::Show($s, 'サクラマクロ一括実行') }

# ---- 設定の保存/読込 ----
$fields = @{ root = $tRoot; macro = $tMacro; filter = $tFilter; out = $tOut; phrase = $tPhrase
             unknown = $tUnknown; date = $tDate; devParam = $tDevParam }
$combos = @{ enc = $cEnc; unit = $cUnit; dev = $cDev }
function Save-Settings {
    $o = [ordered]@{}
    foreach ($k in $fields.Keys) { $o[$k] = $fields[$k].Text }
    foreach ($k in $combos.Keys) { $o[$k] = $combos[$k].Text }
    [pscustomobject]$o | ConvertTo-Json | Set-Content -Path $iniPath -Encoding UTF8
}
function Load-Settings {
    $tUnknown.Text = 'ERROR;WARN;Warning;Alarm;異常;エラー'
    $tDate.Text = '^\s*(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})'
    if (-not (Test-Path $iniPath)) { return }
    try { $s = Get-Content $iniPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return }
    foreach ($k in $fields.Keys) { if ($null -ne $s.$k) { $fields[$k].Text = $s.$k } }
    foreach ($k in $combos.Keys) { if ($s.$k) { $combos[$k].SelectedItem = $s.$k } }
    & $updateDev
}

function Get-Encoding { if ($cEnc.Text -eq 'UTF-8') { New-Object Text.UTF8Encoding($false) } else { [Text.Encoding]::GetEncoding(932) } }

# 統計の設定を集めて入れ物を作る(文言が無ければ $null、正規表現の誤りは 'error')
function New-StatsFromForm {
    $phrases = Read-PhraseFile $tPhrase.Text.Trim()
    if ($phrases.Count -eq 0) { return $null }
    $res = @($tDate.Text)
    if ($cDev.SelectedIndex -eq 2) { $res += $tDevParam.Text }
    foreach ($re in $res) {
        if ($re) { try { [void](New-Object Text.RegularExpressions.Regex($re)) } catch { Show-Msg "正規表現が正しくありません:`n$re"; return 'error' } }
    }
    $mode = @('leaf', 'level', 'regex')[$cDev.SelectedIndex]
    return New-StatsContext @{
        Root = $tRoot.Text.Trim(); Phrases = $phrases
        UnknownKeys = @($tUnknown.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        DateRegex = $tDate.Text.Trim(); DateUnit = $cUnit.Text
        DeviceMode = $mode; DeviceParam = $tDevParam.Text.Trim()
    }
}
function Finish-Stats($ctx, $outDir) {
    Write-Log "--- 統計 ---"
    $html = Export-Stats $ctx $outDir
    $total = 0; foreach ($v in $ctx.Counts.Values) { $total += $v }
    Write-Log ("ファイル {0} / 行 {1} / 該当 {2} / 重複除外 {3} / 未登録 {4}" -f $ctx.Files.Count, $ctx.LineCount, $total, $ctx.Dup, $ctx.Unknown.Count)
    Write-Log "統計フォルダ → $outDir"
    if ($chkOpen.Checked) { Start-Process $html }
}

# ---- 文言ファイル ----
$bPhraseOpen.Add_Click({
    $p = $tPhrase.Text.Trim()
    if ($p -and (Test-Path -LiteralPath $p)) { Start-Process notepad.exe -ArgumentList "`"$p`"" }
    else { Show-Msg '文言ファイルが見つかりません。「見本作成」で作れます' }
})
$bPhraseNew.Add_Click({
    $dlg = New-Object Windows.Forms.SaveFileDialog
    $dlg.FileName = 'words.txt'; $dlg.Filter = 'テキスト (*.txt)|*.txt'
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $sample = @(
        '# 文言ファイル:1行に「分類|文言」。分類を省くと「その他」。# で始まる行はコメント'
        '# 文言は大文字・小文字を区別せず、行の中に含まれていれば当たりです'
        'エラー|Communication timeout'
        'エラー|Motor overload'
        '警告|Temperature high'
        '警告|Retry count exceeded'
    )
    [IO.File]::WriteAllLines($dlg.FileName, $sample, (New-Object Text.UTF8Encoding($true)))
    $tPhrase.Text = $dlg.FileName
    Start-Process notepad.exe -ArgumentList "`"$($dlg.FileName)`""
})

# ---- ① 最後の子フォルダを「フォルダ名」でまとめて一覧 ----
$bList.Add_Click({
    $root = $tRoot.Text.Trim()
    if (-not (Test-Path -LiteralPath $root -PathType Container)) { Show-Msg 'フォルダが見つかりません'; return }
    Save-Settings
    $list.Items.Clear()
    $script:leafMap = [ordered]@{}
    $script:leafNames = New-Object System.Collections.ArrayList
    $dirs = @(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Directory -Recurse -ErrorAction SilentlyContinue)
    foreach ($d in $dirs) {
        $hasSub = Get-ChildItem -LiteralPath $d.FullName -Directory -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $hasSub) {
            if (-not $script:leafMap.Contains($d.Name)) { $script:leafMap[$d.Name] = New-Object System.Collections.ArrayList }
            [void]$script:leafMap[$d.Name].Add($d.FullName)
        }
    }
    foreach ($name in ($script:leafMap.Keys | Sort-Object)) {
        [void]$script:leafNames.Add($name)
        [void]$list.Items.Add("$name  ($($script:leafMap[$name].Count)か所)", $true)
    }
    $lList.Text = "最後の子フォルダ一覧($($list.Items.Count)種類)"
})
$bAll.Add_Click({  for ($i = 0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $true) } })
$bNone.Add_Click({ for ($i = 0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $false) } })

# ---- ② マクロ実行 → 出力 → 統計 ----
$bRun.Add_Click({
    $macro = $tMacro.Text.Trim(); $out = $tOut.Text.Trim()
    if (-not (Test-Path -LiteralPath $macro)) { Show-Msg 'マクロが見つかりません'; return }
    if (-not $out) { Show-Msg '出力ファイルを指定してください'; return }
    $outDirBase = [IO.Path]::GetDirectoryName($out)
    if (-not (Test-Path -LiteralPath $outDirBase)) { Show-Msg "出力先のフォルダがありません:`n$outDirBase"; return }
    $targets = @()
    foreach ($idx in $list.CheckedIndices) { $targets += @($script:leafMap[$script:leafNames[$idx]]) }
    if ($targets.Count -eq 0) { Show-Msg '① でフォルダ一覧を出して、対象を選んでください'; return }
    $ctx = New-StatsFromForm
    if ($ctx -is [string]) { return }
    Save-Settings

    # 出力は毎回 名前_日時.拡張子 で新規作成(既存ファイルは触らない)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $base = [IO.Path]::GetFileNameWithoutExtension($out) + '_' + $stamp
    $outFile = Join-Path $outDirBase ($base + [IO.Path]::GetExtension($out))

    $enc = Get-Encoding
    $patterns = @($tFilter.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($patterns.Count -eq 0) { $patterns = @('*') }
    $cmds = Read-SakuraMacro $macro   # マクロは最初に1回だけ解析
    if ($cmds.Count -eq 0) { Show-Msg 'マクロから命令を読み取れませんでした'; return }
    $warned = @{}

    $bRun.Enabled = $false; $bStat.Enabled = $false
    Write-Log "=== 開始 $(Get-Date) ==="
    if (-not $ctx) { Write-Log '(文言ファイルが無いので統計は作りません)' }
    $done = 0; $ng = 0
    foreach ($dir in $targets) {
        $files = Get-ChildItem -LiteralPath $dir -File | Where-Object {
            $n = $_.Name; @($patterns | Where-Object { $n -like $_ }).Count -gt 0
        }
        foreach ($f in $files) {
            try {
                # 元ファイルは読むだけ。サクラは起動せず、レイヤー上でマクロを実行
                $res = Invoke-SakuraMacro $cmds ([IO.File]::ReadAllText($f.FullName, $enc))
                foreach ($u in $res.Unsupported) { if (-not $warned[$u]) { $warned[$u] = 1; Write-Log "未対応のため飛ばしたマクロ命令: $u" } }
                [IO.File]::AppendAllText($outFile, "##### $($f.FullName)`r`n$($res.Text)`r`n", $enc)
                if ($ctx) { Add-StatsLines $ctx $f.FullName ($res.Text -split "`r?`n") }
                $done++
                Write-Log "OK  $($f.FullName)"
            } catch {
                $ng++
                Write-Log "NG  $($f.FullName) : $($_.Exception.Message)"
            }
        }
    }
    Write-Log "=== 完了 成功 $done 件 / 失敗 $ng 件 → $outFile ==="
    if ($ctx -and $done -gt 0) { Finish-Stats $ctx (Join-Path $outDirBase ($base + '_統計')) }
    $bRun.Enabled = $true; $bStat.Enabled = $true
})

# ---- ③ 複数の出力ファイルから1つの統計 ----
$bStat.Add_Click({
    $ctx = New-StatsFromForm
    if ($ctx -is [string]) { return }
    if (-not $ctx) { Show-Msg '文言ファイルを指定してください(「見本作成」で作れます)'; return }
    Save-Settings
    $dlg = New-Object Windows.Forms.OpenFileDialog
    $dlg.Multiselect = $true
    $dlg.Title = '統計に使う出力ファイルを選んでください(複数可)'
    $dlg.Filter = 'テキスト (*.txt;*.log)|*.txt;*.log|すべて (*.*)|*.*'
    $outDir = if ($tOut.Text) { [IO.Path]::GetDirectoryName($tOut.Text.Trim()) } else { '' }
    if ($outDir -and (Test-Path -LiteralPath $outDir)) { $dlg.InitialDirectory = $outDir }
    if ($dlg.ShowDialog() -ne 'OK') { return }

    $bRun.Enabled = $false; $bStat.Enabled = $false
    $enc = Get-Encoding
    Write-Log "=== 統計だけ $($dlg.FileNames.Count) ファイル ==="
    foreach ($p in ($dlg.FileNames | Sort-Object)) {
        try { Add-StatsOutputFile $ctx $p $enc; Write-Log "読込  $p" }
        catch { Write-Log "NG  $p : $($_.Exception.Message)" }
    }
    $dest = Join-Path ([IO.Path]::GetDirectoryName($dlg.FileNames[0])) ('統計_まとめ_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
    Finish-Stats $ctx $dest
    $bRun.Enabled = $true; $bStat.Enabled = $true
})

Load-Settings
[void]$form.ShowDialog()
