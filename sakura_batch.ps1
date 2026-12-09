# サクラマクロ一括実行 (PowerShell + WinForms)
# sakura_batch.bat から起動します
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
. (Join-Path $PSScriptRoot 'sakura_macro_engine.ps1')   # .mac 互換レイヤー

$iniPath = Join-Path $PSScriptRoot 'sakura_batch.json'

# ---- ゆる妖精カラー ----
$cBg   = [Drawing.ColorTranslator]::FromHtml('#fdf6ec')
$cInk  = [Drawing.ColorTranslator]::FromHtml('#4a3a35')
$cMain = [Drawing.ColorTranslator]::FromHtml('#f08a7e')
$cSub  = [Drawing.ColorTranslator]::FromHtml('#9ad9c4')
$font  = New-Object Drawing.Font('Meiryo UI', 10)
$fontB = New-Object Drawing.Font('Meiryo UI', 10, [Drawing.FontStyle]::Bold)

$form = New-Object Windows.Forms.Form
$form.Text = '(・ω・) サクラマクロ一括実行'
$form.Size = New-Object Drawing.Size(720, 880)
$form.StartPosition = 'CenterScreen'
$form.BackColor = $cBg
$form.ForeColor = $cInk
$form.Font = $font

$script:y = 12
function Add-Field($label, $placeholder) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $label; $l.Font = $fontB
    $l.Location = New-Object Drawing.Point(14, $script:y); $l.AutoSize = $true
    $form.Controls.Add($l)
    $t = New-Object Windows.Forms.TextBox
    $t.Location = New-Object Drawing.Point(14, ($script:y + 22))
    $t.Width = 675; $t.Anchor = 'Top,Left,Right'
    $t.Text = ''
    $form.Controls.Add($t)
    $tip = New-Object Windows.Forms.ToolTip; $tip.SetToolTip($t, "例: $placeholder")
    $script:y += 52
    return $t
}
function New-Button($text, $x, $y, $w, $color) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text; $b.Font = $fontB
    $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size($w, 32)
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderColor = $cInk; $b.FlatAppearance.BorderSize = 2
    $b.BackColor = $color; $b.ForeColor = $cInk
    $form.Controls.Add($b)
    return $b
}

$tRoot   = Add-Field 'フォルダのパス'                 'C:\data\logs'
$tMacro  = Add-Field 'サクラエディタのマクロパス(.mac)' 'C:\macro\extract.mac'
$tFilter = Add-Field 'ファイル絞込み(; 区切り)'     '*.log;*.txt'
$tWords  = Add-Field '統計ワード(; 区切りで複数。出力結果の中の出現回数を数えます)' 'ERROR;WARN;Timeout'
$tOut    = Add-Field '出力ファイルの絶対パス(実行ごとに _日時 が付きます)' 'C:\data\result.txt'

$lEnc = New-Object Windows.Forms.Label
$lEnc.Text = '文字コード'; $lEnc.Font = $fontB; $lEnc.AutoSize = $true
$lEnc.Location = New-Object Drawing.Point(14, ($script:y + 6))
$form.Controls.Add($lEnc)
$cEnc = New-Object Windows.Forms.ComboBox
$cEnc.DropDownStyle = 'DropDownList'
[void]$cEnc.Items.AddRange(@('Shift_JIS', 'UTF-8'))
$cEnc.SelectedIndex = 0
$cEnc.Location = New-Object Drawing.Point(100, ($script:y + 2)); $cEnc.Width = 120
$form.Controls.Add($cEnc)

$bList = New-Button '① 実行(フォルダ一覧)' 240 ($script:y) 200 $cMain
$script:y += 44

$lList = New-Object Windows.Forms.Label
$lList.Text = '最後の子フォルダ一覧'; $lList.Font = $fontB; $lList.AutoSize = $true
$lList.Location = New-Object Drawing.Point(14, $script:y)
$form.Controls.Add($lList)
$bAll  = New-Button '全選択' 470 ($script:y - 6) 100 $cSub
$bNone = New-Button '全解除' 580 ($script:y - 6) 100 $cSub
$script:y += 30

$list = New-Object Windows.Forms.CheckedListBox
$list.Location = New-Object Drawing.Point(14, $script:y)
$list.Size = New-Object Drawing.Size(675, 220); $list.Anchor = 'Top,Left,Right'
$list.CheckOnClick = $true
$form.Controls.Add($list)
$script:y += 228

$bRun = New-Button '② 実行(マクロ)' 14 ($script:y) 200 $cMain
$bStat = New-Button '③ 統計(出力ファイルを複数選択)' 224 ($script:y) 280 $cSub
$script:y += 42

$log = New-Object Windows.Forms.TextBox
$log.Multiline = $true; $log.ScrollBars = 'Vertical'; $log.ReadOnly = $true
$log.Font = New-Object Drawing.Font('Consolas', 9)
$log.Location = New-Object Drawing.Point(14, $script:y)
$log.Size = New-Object Drawing.Size(675, 170); $log.Anchor = 'Top,Bottom,Left,Right'
$form.Controls.Add($log)

function Write-Log($s) {
    $log.AppendText($s + "`r`n")
    [Windows.Forms.Application]::DoEvents()
}

# ---- 設定の保存/読込 ----
function Save-Settings {
    [pscustomobject]@{
        root = $tRoot.Text; macro = $tMacro.Text
        filter = $tFilter.Text; words = $tWords.Text; out = $tOut.Text; enc = $cEnc.Text
    } | ConvertTo-Json | Set-Content -Path $iniPath -Encoding UTF8
}
function Load-Settings {
    if (-not (Test-Path $iniPath)) { return }
    $s = Get-Content $iniPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $tRoot.Text = $s.root; $tMacro.Text = $s.macro
    $tFilter.Text = $s.filter; $tWords.Text = $s.words; $tOut.Text = $s.out
    if ($s.enc) { $cEnc.SelectedItem = $s.enc }
}

# ---- ① 最後の子フォルダ(サブフォルダを持たないフォルダ)を一覧 ----
$bList.Add_Click({
    $root = $tRoot.Text.Trim()
    if (-not (Test-Path -LiteralPath $root -PathType Container)) {
        [Windows.Forms.MessageBox]::Show('フォルダが見つかりません') | Out-Null; return
    }
    Save-Settings
    $list.Items.Clear()
    # 最後の子フォルダを「フォルダ名」でまとめる(例: ccc → aaa\bbb\ccc と ddd\ccc)
    $script:leafMap = [ordered]@{}
    $script:leafNames = @()
    $dirs = @(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Directory -Recurse -ErrorAction SilentlyContinue)
    foreach ($d in $dirs) {
        $hasSub = Get-ChildItem -LiteralPath $d.FullName -Directory -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $hasSub) {
            if (-not $script:leafMap.Contains($d.Name)) { $script:leafMap[$d.Name] = New-Object System.Collections.ArrayList }
            [void]$script:leafMap[$d.Name].Add($d.FullName)
        }
    }
    foreach ($name in ($script:leafMap.Keys | Sort-Object)) {
        $script:leafNames += $name
        [void]$list.Items.Add("$name  ($($script:leafMap[$name].Count)か所)", $true)
    }
    $lList.Text = "最後の子フォルダ一覧($($list.Items.Count)種類)"
})
$bAll.Add_Click({  for ($i = 0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $true) } })
$bNone.Add_Click({ for ($i = 0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $false) } })

# ---- ② 対象フォルダでループ → 1件ずつマクロ → 出力に追記 ----
$bRun.Add_Click({
    $macro = $tMacro.Text.Trim(); $out = $tOut.Text.Trim()
    if (-not (Test-Path -LiteralPath $macro))  { [Windows.Forms.MessageBox]::Show('マクロが見つかりません') | Out-Null; return }
    if (-not $out) { [Windows.Forms.MessageBox]::Show('出力ファイルを指定してください') | Out-Null; return }
    # チェックした名前 → その名前の最後の子フォルダすべて
    $targets = @()
    foreach ($idx in $list.CheckedIndices) { $targets += @($script:leafMap[$script:leafNames[$idx]]) }
    if ($targets.Count -eq 0) { [Windows.Forms.MessageBox]::Show('フォルダを選んでください') | Out-Null; return }
    Save-Settings

    # 出力は毎回 名前_日時.拡張子 で新規作成(既存ファイルは触らない)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $outFile = Join-Path ([IO.Path]::GetDirectoryName($out)) (
        [IO.Path]::GetFileNameWithoutExtension($out) + '_' + $stamp + [IO.Path]::GetExtension($out))

    $enc = if ($cEnc.Text -eq 'UTF-8') { New-Object Text.UTF8Encoding($false) } else { [Text.Encoding]::GetEncoding(932) }
    $patterns = @($tFilter.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($patterns.Count -eq 0) { $patterns = @('*') }
    # 統計ワード
    $words = @($tWords.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $stats = New-Object System.Collections.ArrayList
    $cmds = Read-SakuraMacro $macro   # マクロは最初に1回だけ解析
    $warned = @{}

    $bRun.Enabled = $false
    Write-Log "=== 開始 $(Get-Date) ==="
    $done = 0
    foreach ($dir in $targets) {
        $files = Get-ChildItem -LiteralPath $dir -File | Where-Object {
            $n = $_.Name; ($patterns | Where-Object { $n -like $_ }).Count -gt 0
        }
        foreach ($f in $files) {
            try {
                # 元ファイルは読むだけ。サクラは起動せず、レイヤー上でマクロを実行
                $res = Invoke-SakuraMacro $cmds ([IO.File]::ReadAllText($f.FullName, $enc))
                foreach ($u in $res.Unsupported) { if (-not $warned[$u]) { $warned[$u] = 1; Write-Log "未対応のため飛ばしたコマンド: $u" } }
                [IO.File]::AppendAllText($outFile, "##### $($f.FullName)`r`n$($res.Text)`r`n", $enc)
                if ($words.Count -gt 0) {
                    $row = [ordered]@{ 'フォルダ名' = (Split-Path $dir -Leaf); 'ファイル' = $f.FullName }
                    foreach ($w in $words) {
                        $row[$w] = [regex]::Matches($res.Text, [regex]::Escape($w), 'IgnoreCase').Count
                    }
                    [void]$stats.Add([pscustomobject]$row)
                }
                $done++
                Write-Log "OK  $($f.FullName)"
            } catch {
                Write-Log "NG  $($f.FullName) : $($_.Exception.Message)"
            }
        }
    }
    Write-Log "=== 完了 $done 件 → $outFile ==="
    # ---- 統計(1つの表にまとめて CSV 出力)----
    if ($words.Count -gt 0 -and $stats.Count -gt 0) {
        $total = [ordered]@{ 'フォルダ名' = '合計'; 'ファイル' = "$($stats.Count) ファイル" }
        foreach ($w in $words) { $total[$w] = ($stats | Measure-Object -Property $w -Sum).Sum }
        [void]$stats.Add([pscustomobject]$total)
        $csv = Join-Path ([IO.Path]::GetDirectoryName($outFile)) ([IO.Path]::GetFileNameWithoutExtension($outFile) + '_統計.csv')
        $stats | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
        Write-Log "--- 統計 ---"
        foreach ($w in $words) { Write-Log ("{0,-20} {1,8}" -f $w, $total[$w]) }
        Write-Log "統計ファイル → $csv"
    }
    $bRun.Enabled = $true
})

# ---- ③ 複数の出力ファイルをまとめて1つの統計にする ----
$bStat.Add_Click({
    $words = @($tWords.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($words.Count -eq 0) { [Windows.Forms.MessageBox]::Show('統計ワードを入れてください') | Out-Null; return }
    Save-Settings

    $dlg = New-Object Windows.Forms.OpenFileDialog
    $dlg.Multiselect = $true
    $dlg.Title = '統計に使う出力ファイルを選んでください(複数可)'
    $dlg.Filter = 'テキスト (*.txt;*.log)|*.txt;*.log|すべて (*.*)|*.*'
    $outDir = if ($tOut.Text) { [IO.Path]::GetDirectoryName($tOut.Text.Trim()) } else { '' }
    if ($outDir -and (Test-Path -LiteralPath $outDir)) { $dlg.InitialDirectory = $outDir }
    if ($dlg.ShowDialog() -ne 'OK') { return }

    $enc = if ($cEnc.Text -eq 'UTF-8') { New-Object Text.UTF8Encoding($false) } else { [Text.Encoding]::GetEncoding(932) }
    $rows = New-Object System.Collections.ArrayList
    foreach ($path in ($dlg.FileNames | Sort-Object)) {
        $text = [IO.File]::ReadAllText($path, $enc)
        $row = [ordered]@{ '出力ファイル' = [IO.Path]::GetFileName($path) }
        foreach ($w in $words) { $row[$w] = [regex]::Matches($text, [regex]::Escape($w), 'IgnoreCase').Count }
        [void]$rows.Add([pscustomobject]$row)
    }
    $total = [ordered]@{ '出力ファイル' = "合計($($rows.Count) ファイル)" }
    foreach ($w in $words) { $total[$w] = ($rows | Measure-Object -Property $w -Sum).Sum }
    [void]$rows.Add([pscustomobject]$total)

    $csv = Join-Path ([IO.Path]::GetDirectoryName($dlg.FileNames[0])) ('統計_まとめ_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv')
    $rows | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
    Write-Log "--- 統計まとめ($($dlg.FileNames.Count) ファイル)---"
    foreach ($w in $words) { Write-Log ("{0,-20} {1,8}" -f $w, $total[$w]) }
    Write-Log "統計ファイル → $csv"
})

Load-Settings
[void]$form.ShowDialog()
