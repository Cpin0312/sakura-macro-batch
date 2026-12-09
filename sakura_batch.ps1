# ============================================================
#  サクラマクロ一括実行 + ログ統計(画面版)
#  sakura_batch.bat から起動します
# ============================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
. (Join-Path $PSScriptRoot 'sakura_core.ps1')

# ---- ゆる妖精カラー ----
$cBg   = [Drawing.ColorTranslator]::FromHtml('#fdf6ec')
$cInk  = [Drawing.ColorTranslator]::FromHtml('#4a3a35')
$cMain = [Drawing.ColorTranslator]::FromHtml('#f08a7e')
$cSub  = [Drawing.ColorTranslator]::FromHtml('#9ad9c4')
$cGold = [Drawing.ColorTranslator]::FromHtml('#ffe197')
$cSky  = [Drawing.ColorTranslator]::FromHtml('#9ccbea')
$font  = New-Object Drawing.Font('Meiryo UI', 9.5)
$fontB = New-Object Drawing.Font('Meiryo UI', 9.5, [Drawing.FontStyle]::Bold)
$fontS = New-Object Drawing.Font('Meiryo UI', 8.5)

$form = New-Object Windows.Forms.Form
$form.Text = '(・ω・) サクラマクロ一括実行 + ログ統計'
$form.ClientSize = New-Object Drawing.Size(780, 860)
$form.StartPosition = 'CenterScreen'
$form.BackColor = $cBg; $form.ForeColor = $cInk; $form.Font = $font
$form.MinimumSize = New-Object Drawing.Size(796, 600)

$tip = New-Object Windows.Forms.ToolTip
$script:savedChecked = @()
$script:leafNames = $null
$script:loadingProfile = $false

# ---------- 部品を作る小道具(親を指定して置く) ----------
function Add-Label($parent, $text, $x, $y, [switch]$bold, [switch]$small) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $text; $l.AutoSize = $true; $l.BackColor = [Drawing.Color]::Transparent
    if ($bold) { $l.Font = $fontB } elseif ($small) { $l.Font = $fontS }
    $l.Location = New-Object Drawing.Point($x, $y)
    $parent.Controls.Add($l); return $l
}
function Add-Text($parent, $x, $y, $w, $example) {
    $t = New-Object Windows.Forms.TextBox
    $t.Location = New-Object Drawing.Point($x, $y); $t.Width = $w
    if ($example) { $tip.SetToolTip($t, "例: $example") }
    $parent.Controls.Add($t); return $t
}
function Add-Button($parent, $text, $x, $y, $w, $color) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text; $b.Font = $fontB
    $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size($w, 28)
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderColor = $cInk; $b.FlatAppearance.BorderSize = 2
    $b.BackColor = $color; $b.ForeColor = $cInk; $b.UseVisualStyleBackColor = $false
    $parent.Controls.Add($b); return $b
}
function Add-Combo($parent, $x, $y, $w, $items) {
    $c = New-Object Windows.Forms.ComboBox
    $c.DropDownStyle = 'DropDownList'
    [void]$c.Items.AddRange([object[]]$items); if ($c.Items.Count) { $c.SelectedIndex = 0 }
    $c.Location = New-Object Drawing.Point($x, $y); $c.Width = $w
    $parent.Controls.Add($c); return $c
}
function Show-Msg($s, $icon = 'Information') { [void][Windows.Forms.MessageBox]::Show($s, 'サクラマクロ一括実行', 'OK', $icon) }
function Show-Err($s) { Show-Msg $s 'Warning' }

# ============================================================
#  上段:設定(プロファイル)
# ============================================================
[void](Add-Label $form '設定' 12 14 -bold)
$cProfile = Add-Combo $form 52 10 220 @()
$bSave    = Add-Button $form '上書き保存' 282 8 96 $cSub
$bSaveAs  = Add-Button $form '別名で保存' 384 8 96 $cSub
$bDelete  = Add-Button $form '削除' 486 8 60 $cSky
[void](Add-Label $form '(実行するときにも自動で保存します)' 556 14 -small)

$tabs = New-Object Windows.Forms.TabControl
$tabs.Location = New-Object Drawing.Point(8, 44)
$tabs.Size = New-Object Drawing.Size(764, 808)
$tabs.Anchor = 'Top,Bottom,Left,Right'
$form.Controls.Add($tabs)
function New-Tab($text) {
    $p = New-Object Windows.Forms.TabPage
    $p.Text = $text; $p.BackColor = $cBg; $p.AutoScroll = $true
    $tabs.TabPages.Add($p); return $p
}
$tRun = New-Tab '  実行  '
$tSt  = New-Tab '  統計の設定  '
$tOps = New-Tab '  運用・お試し  '

# ============================================================
#  タブ1:実行
# ============================================================
$y = 10
[void](Add-Label $tRun 'フォルダのパス(ローカル・共有フォルダ・SharePoint の URL)' 10 $y -bold)
$tRoot = Add-Text $tRun 10 ($y + 20) 560 'C:\data\logs  /  https://xxx.sharepoint.com/sites/line/Shared Documents/logs'
$bRootBrowse = Add-Button $tRun '参照' 578 ($y + 18) 70 $cSub
$bRootTest   = Add-Button $tRun '確認' 654 ($y + 18) 70 $cSky
$y += 52
[void](Add-Label $tRun 'サクラエディタのマクロ(.mac)' 10 $y -bold)
$tMacro = Add-Text $tRun 10 ($y + 20) 480 'C:\macro\join_lines.mac'
$bMacroBrowse  = Add-Button $tRun '参照' 498 ($y + 18) 70 $cSub
$bMacroPreview = Add-Button $tRun '試し実行' 574 ($y + 18) 150 $cGold
$y += 52
[void](Add-Label $tRun 'ファイル絞込み(; 区切り)' 10 $y -bold)
$tFilter = Add-Text $tRun 10 ($y + 20) 400 '*.log;*.txt'
[void](Add-Label $tRun '文字コード' 420 $y -bold)
$cEnc = Add-Combo $tRun 420 ($y + 20) 130 @('自動', 'Shift_JIS', 'UTF-8')
$y += 52
[void](Add-Label $tRun '出力ファイル(実行ごとに _日時 が付いた新しいファイルになります)' 10 $y -bold)
$tOut = Add-Text $tRun 10 ($y + 20) 560 'C:\data\out\result.txt'
$bOutBrowse = Add-Button $tRun '参照' 578 ($y + 18) 70 $cSub
$bOutOpen   = Add-Button $tRun '開く' 654 ($y + 18) 70 $cSky
$tip.SetToolTip($bOutOpen, '出力フォルダを開きます')
$y += 58

$bList = Add-Button $tRun '① フォルダ一覧' 10 $y 150 $cMain
$lList = Add-Label $tRun '最後の子フォルダ一覧' 172 ($y + 5) -bold
$bAll  = Add-Button $tRun '全選択' 574 $y 72 $cSub
$bNone = Add-Button $tRun '全解除' 652 $y 72 $cSub
$y += 34
$list = New-Object Windows.Forms.CheckedListBox
$list.Location = New-Object Drawing.Point(10, $y)
$list.Size = New-Object Drawing.Size(714, 150)
$list.CheckOnClick = $true
$tRun.Controls.Add($list)
$y += 158

$bRun    = Add-Button $tRun '② 実行(マクロ+統計)' 10 $y 190 $cMain
$bStat   = Add-Button $tRun '③ 統計だけ(出力を複数選択)' 206 $y 230 $cSub
$bCancel = Add-Button $tRun '中止' 442 $y 70 $cSky
$bCancel.Enabled = $false
$chkOpen = New-Object Windows.Forms.CheckBox
$chkOpen.Text = '終わったらレポートを開く'; $chkOpen.Checked = $true; $chkOpen.AutoSize = $true
$chkOpen.Location = New-Object Drawing.Point(522, ($y + 5)); $chkOpen.BackColor = [Drawing.Color]::Transparent
$tRun.Controls.Add($chkOpen)
$y += 36
$bar = New-Object Windows.Forms.ProgressBar
$bar.Location = New-Object Drawing.Point(10, $y); $bar.Size = New-Object Drawing.Size(600, 18)
$tRun.Controls.Add($bar)
$lBar = Add-Label $tRun '' 618 ($y + 1)
$y += 26
$log = New-Object Windows.Forms.TextBox
$log.Multiline = $true; $log.ScrollBars = 'Both'; $log.WordWrap = $false; $log.ReadOnly = $true
$log.Font = New-Object Drawing.Font('Consolas', 9)
$log.Location = New-Object Drawing.Point(10, $y)
$log.Size = New-Object Drawing.Size(714, 230)
$log.Anchor = 'Top,Bottom,Left,Right'
$tRun.Controls.Add($log)

# ============================================================
#  タブ2:統計の設定
# ============================================================
$y = 10
[void](Add-Label $tSt '文言ファイル(1行に「分類|文言」 / 「分類|re:正規表現」 / 「除外|文言」)' 10 $y -bold)
$tPhrase = Add-Text $tSt 10 ($y + 20) 470 'C:\data\words.txt'
$bPhraseBrowse = Add-Button $tSt '参照' 488 ($y + 18) 64 $cSub
$bPhraseOpen   = Add-Button $tSt '開く' 558 ($y + 18) 64 $cSky
$bPhraseNew    = Add-Button $tSt '見本作成' 628 ($y + 18) 96 $cGold
$y += 52
[void](Add-Label $tSt '未登録として拾うキーワード(; 区切り。文言に当たらない行のうち、これを含むもの)' 10 $y -bold)
$tUnknown = Add-Text $tSt 10 ($y + 20) 714 'ERROR;WARN;Alarm;異常'
$y += 52
[void](Add-Label $tSt '日時の取り出し(正規表現。( ) の中が日時。時刻まで取れると時間帯・連続まとめに使えます)' 10 $y -bold)
$tDt = Add-Text $tSt 10 ($y + 20) 560 ''
[void](Add-Label $tSt '日付の単位' 580 $y -bold)
$cUnit = Add-Combo $tSt 580 ($y + 20) 144 @('日', '月')
$y += 52
[void](Add-Label $tSt '装置の取り方' 10 $y -bold)
$cDev = Add-Combo $tSt 10 ($y + 20) 210 @('最後の子フォルダ名', '上からN番目のフォルダ', '行から正規表現')
$lDevParam = Add-Label $tSt '' 230 $y -bold
$tDevParam = Add-Text $tSt 230 ($y + 20) 494 ''
$y += 60

[void](Add-Label $tSt '連続をまとめる(分)' 10 $y -bold)
$tMerge = Add-Text $tSt 10 ($y + 20) 160 '5'
[void](Add-Label $tSt '日勤の時間(時-時)' 190 $y -bold)
$tShift = Add-Text $tSt 190 ($y + 20) 160 '8-20'
[void](Add-Label $tSt '比較する日数' 370 $y -bold)
$tCompare = Add-Text $tSt 370 ($y + 20) 160 '7'
[void](Add-Label $tSt 'しきい値(1日あたり)' 550 $y -bold)
$tThreshold = Add-Text $tSt 550 ($y + 20) 174 '10'
$y += 52
[void](Add-Label $tSt '期間(開始)' 10 $y -bold)
$tFrom = Add-Text $tSt 10 ($y + 20) 160 '2026/12/01'
[void](Add-Label $tSt '期間(終了)' 190 $y -bold)
$tTo = Add-Text $tSt 190 ($y + 20) 160 '2026/12/31'
$y += 60

$help = @'
・連続をまとめる … 同じ装置・同じ文言が○分以内に続いたら1回と数えます(0 = まとめない)
・日勤の時間 … 8-20 なら 8:00〜19:59 が日勤、それ以外が夜勤
・比較する日数 … 7 なら「直近7日」と「その前の7日」を比べて、新規・増加に印を付けます(0 = しない)
・しきい値 … 1日に同じ装置・同じ文言がこの件数より多いと「しきい値超え」(0 = しない)
・期間 … 空なら全部。入れるとその期間だけ数えます(日付が取れない行は外れます)
・文言は大文字・小文字を区別せず、行の中に含まれていれば当たりです
・同じ装置の同じ行は1回だけ数えます(出力ファイルを複数選んだときの二重カウント防止)
'@
$lHelp = Add-Label $tSt $help 10 $y -small
$lHelp.BackColor = [Drawing.Color]::White; $lHelp.Padding = New-Object Windows.Forms.Padding(8)
$lHelp.BorderStyle = 'FixedSingle'

# ============================================================
#  タブ3:運用・お試し
# ============================================================
$y = 10
[void](Add-Label $tOps 'お試し(付属のサンプルのログ・マクロ・文言で、最初から最後まで動かします)' 10 $y -bold)
$bSample = Add-Button $tOps 'サンプルで実行' 10 ($y + 22) 180 $cMain
[void](Add-Label $tOps '設定「お試し」が作られ、実行タブで結果を確認できます' 200 ($y + 28) -small)
$y += 70
[void](Add-Label $tOps 'レポートのコピー先(共有フォルダ・SharePoint の URL も可。空ならコピーしない)' 10 $y -bold)
$tCopyTo = Add-Text $tOps 10 ($y + 20) 640 '\\server\share\report  /  https://xxx.sharepoint.com/sites/line/Shared Documents/report'
$bCopyTest = Add-Button $tOps '確認' 654 ($y + 18) 70 $cSky
$y += 58
[void](Add-Label $tOps 'タスクスケジューラで毎日自動実行するときのコマンド(今の設定名で作ります)' 10 $y -bold)
$tCmd = Add-Text $tOps 10 ($y + 20) 640 ''
$tCmd.ReadOnly = $true
$bCmdCopy = Add-Button $tOps 'コピー' 654 ($y + 18) 70 $cSub
$y += 50
$lCli = Add-Label $tOps @'
・画面なしで、設定に保存した「チェックしたフォルダ」を対象に ② と同じ処理をします(未選択なら全部)
・終了コード:0=成功 / 1=設定の誤り / 2=失敗したファイルあり / 3=しきい値超えあり
・タスクスケジューラ:「基本タスクの作成」→ 毎日 → プログラム に上のコマンドを貼り付け
'@ 10 $y -small
$y += 64
[void](Add-Label $tOps 'SharePoint のパスについて' 10 $y -bold)
$lSp = Add-Label $tOps @'
・ブラウザのアドレス欄の URL をそのまま貼れます(共有リンク / ライブラリ画面の URL も可)
・中では \\テナント.sharepoint.com@SSL\DavWWWRoot\... に変換して読み書きします
・届かないときは:Edge で一度サインイン / WebClient サービスを確認 / OneDrive で同期したフォルダを指定
'@ 10 ($y + 22) -small
$y += 96
$bToolLog    = Add-Button $tOps 'ツールのログを開く' 10 $y 180 $cSky
$bProfileDir = Add-Button $tOps '設定フォルダを開く' 196 $y 180 $cSky

# ============================================================
#  設定 ⇔ 画面
# ============================================================
$devModes = @('leaf', 'level', 'regex')
function Get-CheckedNames {
    $names = @()
    if ($script:leafNames) { foreach ($i in $list.CheckedIndices) { $names += $script:leafNames[$i] } }
    return ,$names
}
function Get-FormSettings {
    $S = Get-DefaultSettings
    $S.root = $tRoot.Text.Trim(); $S.macro = $tMacro.Text.Trim(); $S.filter = $tFilter.Text.Trim()
    $S.enc = $cEnc.Text; $S.out = $tOut.Text.Trim()
    $S.phrase = $tPhrase.Text.Trim(); $S.unknown = $tUnknown.Text.Trim(); $S.dtRegex = $tDt.Text.Trim()
    $S.unit = $cUnit.Text; $S.devMode = $devModes[$cDev.SelectedIndex]; $S.devParam = $tDevParam.Text.Trim()
    $S.mergeMin = $tMerge.Text.Trim(); $S.dayShift = $tShift.Text.Trim(); $S.compareDays = $tCompare.Text.Trim()
    $S.threshold = $tThreshold.Text.Trim(); $S.from = $tFrom.Text.Trim(); $S.to = $tTo.Text.Trim()
    $S.copyTo = $tCopyTo.Text.Trim(); $S.openReport = $chkOpen.Checked
    if ($script:leafNames -and $list.Items.Count) {
        # 全部チェックなら空(=全部)で保存。フォルダが増えても対象になる
        if ($list.CheckedIndices.Count -eq $list.Items.Count) { $S.checked = @() } else { $S.checked = Get-CheckedNames }
    } else { $S.checked = @($script:savedChecked | Where-Object { $_ }) }
    return $S
}
function Set-FormSettings($S) {
    $tRoot.Text = $S.root; $tMacro.Text = $S.macro; $tFilter.Text = $S.filter
    $cEnc.SelectedItem = $S.enc; if ($cEnc.SelectedIndex -lt 0) { $cEnc.SelectedIndex = 0 }
    $tOut.Text = $S.out
    $tPhrase.Text = $S.phrase; $tUnknown.Text = $S.unknown; $tDt.Text = $S.dtRegex
    $cUnit.SelectedItem = $S.unit; if ($cUnit.SelectedIndex -lt 0) { $cUnit.SelectedIndex = 0 }
    $i = [Array]::IndexOf($devModes, [string]$S.devMode); if ($i -lt 0) { $i = 0 }
    $tDevParam.Text = $S.devParam; $cDev.SelectedIndex = $i
    $tMerge.Text = $S.mergeMin; $tShift.Text = $S.dayShift; $tCompare.Text = $S.compareDays
    $tThreshold.Text = $S.threshold; $tFrom.Text = $S.from; $tTo.Text = $S.to
    $tCopyTo.Text = $S.copyTo; $chkOpen.Checked = [bool]$S.openReport
    $script:savedChecked = @($S.checked | Where-Object { $_ })
    $list.Items.Clear(); $script:leafNames = $null; $lList.Text = '最後の子フォルダ一覧(① で表示)'
    & $updateDev
    Update-CmdText
}
$updateDev = {
    switch ($cDev.SelectedIndex) {
        0 { $lDevParam.Text = '(設定なし:ファイルが入っているフォルダ名が装置)'; $tDevParam.Enabled = $false }
        1 { $lDevParam.Text = 'N(フォルダのパスから数えて何番目か。1 = すぐ下)'; $tDevParam.Enabled = $true; if (-not $tDevParam.Text) { $tDevParam.Text = '1' } }
        2 { $lDevParam.Text = '正規表現(( ) の中が装置名)'; $tDevParam.Enabled = $true; if (-not $tDevParam.Text) { $tDevParam.Text = 'EQP=(\w+)' } }
    }
}
$cDev.Add_SelectedIndexChanged($updateDev)

function Get-ProfileText { if ($cProfile.Text) { return $cProfile.Text } else { return '既定' } }
function Update-CmdText {
    $tCmd.Text = "`"$(Join-Path $script:AppDir 'sakura_cli.bat')`" `"$(Get-ProfileText)`""
}
function Update-ProfileList([string]$select) {
    $script:loadingProfile = $true
    $cProfile.Items.Clear()
    $names = @(Get-ProfileNames)
    if ($names.Count -eq 0) { $names = @('既定') }
    [void]$cProfile.Items.AddRange([object[]]$names)
    if ($select -and $names -contains $select) { $cProfile.SelectedItem = $select } else { $cProfile.SelectedIndex = 0 }
    $script:loadingProfile = $false
}
function Save-Current {
    try { Save-Profile (Get-ProfileText) (Get-FormSettings) } catch { Show-Err $_.Exception.Message }
}
$cProfile.Add_SelectedIndexChanged({
    if ($script:loadingProfile) { return }
    $n = Get-ProfileText
    Set-FormSettings (Read-Profile $n); Set-LastProfile $n
})
$bSave.Add_Click({ Save-Current; Show-Msg "設定「$(Get-ProfileText)」に保存しました" })
$bSaveAs.Add_Click({
    Add-Type -AssemblyName Microsoft.VisualBasic
    $n = [Microsoft.VisualBasic.Interaction]::InputBox('新しい設定の名前(ライン名・装置の種類など)', '別名で保存', (Get-ProfileText) + '_コピー')
    if (-not $n) { return }
    try { Save-Profile $n (Get-FormSettings); Update-ProfileList $n; Update-CmdText } catch { Show-Err $_.Exception.Message }
})
$bDelete.Add_Click({
    $n = Get-ProfileText
    if ([Windows.Forms.MessageBox]::Show("設定「$n」を削除しますか?", '削除', 'YesNo', 'Question') -ne 'Yes') { return }
    Remove-Profile $n; Update-ProfileList ''
    Set-FormSettings (Read-Profile (Get-ProfileText))
})

# ============================================================
#  ログ・進み具合・中止
# ============================================================
function Write-Log($s) { $log.AppendText($s + "`r`n"); [Windows.Forms.Application]::DoEvents() }
$script:cancel = $false
$cb = @{
    Log      = { param($m) Write-Log $m }
    Progress = { param($i, $n) if ($n -gt 0) { $bar.Maximum = $n; $bar.Value = [Math]::Min($i, $n); $lBar.Text = "$i / $n" }; [Windows.Forms.Application]::DoEvents() }
    Cancel   = { [Windows.Forms.Application]::DoEvents(); return $script:cancel }
}
function Set-Busy([bool]$busy) {
    foreach ($b in @($bRun, $bStat, $bList, $bSample, $bMacroPreview, $bSave, $bSaveAs, $bDelete, $cProfile)) { $b.Enabled = -not $busy }
    $bCancel.Enabled = $busy
    if ($busy) { $script:cancel = $false; $bar.Value = 0; $lBar.Text = '' }
}
$bCancel.Add_Click({ $script:cancel = $true; Write-Log '中止します…' })

# ============================================================
#  参照・確認ボタン
# ============================================================
function Select-Folder($tb) {
    $d = New-Object Windows.Forms.FolderBrowserDialog
    $r = Resolve-AppPath $tb.Text
    if ($r -and (Test-Path -LiteralPath $r)) { $d.SelectedPath = $r }
    if ($d.ShowDialog() -eq 'OK') { $tb.Text = $d.SelectedPath }
}
function Select-File($tb, $filter, [switch]$save) {
    $d = if ($save) { New-Object Windows.Forms.SaveFileDialog } else { New-Object Windows.Forms.OpenFileDialog }
    $d.Filter = $filter
    $r = Resolve-AppPath $tb.Text
    if ($r) { $dir = [IO.Path]::GetDirectoryName($r); if ($dir -and (Test-Path -LiteralPath $dir)) { $d.InitialDirectory = $dir; $d.FileName = [IO.Path]::GetFileName($r) } }
    if ($d.ShowDialog() -eq 'OK') { $tb.Text = $d.FileName }
}
$bRootBrowse.Add_Click({ Select-Folder $tRoot })
$bRootTest.Add_Click({ Show-Msg (Test-AppPath $tRoot.Text -folder) })
$bMacroBrowse.Add_Click({ Select-File $tMacro 'サクラのマクロ (*.mac)|*.mac|すべて (*.*)|*.*' })
$bOutBrowse.Add_Click({ Select-File $tOut 'テキスト (*.txt)|*.txt|すべて (*.*)|*.*' -save })
$bOutOpen.Add_Click({
    $r = Resolve-AppPath $tOut.Text
    $dir = if ($r) { [IO.Path]::GetDirectoryName($r) } else { $null }
    if ($dir -and (Test-Path -LiteralPath $dir)) { Start-Process explorer.exe -ArgumentList "`"$dir`"" } else { Show-Err '出力フォルダがまだありません' }
})
$bPhraseBrowse.Add_Click({ Select-File $tPhrase 'テキスト (*.txt)|*.txt|すべて (*.*)|*.*' })
$bPhraseOpen.Add_Click({
    $p = Resolve-AppPath $tPhrase.Text
    if ($p -and (Test-Path -LiteralPath $p)) { Start-Process notepad.exe -ArgumentList "`"$p`"" }
    else { Show-Err '文言ファイルが見つかりません。「見本作成」で作れます' }
})
$bPhraseNew.Add_Click({
    $d = New-Object Windows.Forms.SaveFileDialog
    $d.FileName = 'words.txt'; $d.Filter = 'テキスト (*.txt)|*.txt'
    if ($d.ShowDialog() -ne 'OK') { return }
    Copy-Item -LiteralPath (Join-Path $script:SampleDir 'words.txt') -Destination $d.FileName -Force
    $tPhrase.Text = $d.FileName
    Start-Process notepad.exe -ArgumentList "`"$($d.FileName)`""
})
$bCopyTest.Add_Click({ Show-Msg (Test-AppPath $tCopyTo.Text -folder) })
$bCmdCopy.Add_Click({ Update-CmdText; [Windows.Forms.Clipboard]::SetText($tCmd.Text); Show-Msg 'コピーしました' })
$bToolLog.Add_Click({
    if (-not (Test-Path -LiteralPath $script:ToolLogDir)) { [void](New-Item -ItemType Directory -Path $script:ToolLogDir) }
    Start-Process explorer.exe -ArgumentList "`"$script:ToolLogDir`""
})
$bProfileDir.Add_Click({
    if (-not (Test-Path -LiteralPath $script:ProfileDir)) { [void](New-Item -ItemType Directory -Path $script:ProfileDir) }
    Start-Process explorer.exe -ArgumentList "`"$script:ProfileDir`""
})

# ============================================================
#  マクロの試し実行(前と後を並べて表示)
# ============================================================
function Show-Preview($S, [string]$file) {
    $p = Invoke-MacroPreview $S $file
    $f = New-Object Windows.Forms.Form
    $f.Text = "試し実行: $([IO.Path]::GetFileName($file))"
    $f.ClientSize = New-Object Drawing.Size(1100, 680); $f.StartPosition = 'CenterParent'
    $f.BackColor = $cBg; $f.ForeColor = $cInk; $f.Font = $font
    $bLines = @($p.Before -split "`r?`n").Count; $aLines = @($p.After -split "`r?`n").Count
    $info = "マクロの命令 $($p.CmdCount) 個 / 行数 $bLines → $aLines"
    if (@($p.Unsupported).Count) { $info += "  /  未対応で飛ばした命令: " + (@($p.Unsupported) -join ', ') } else { $info += '  /  未対応の命令はありません (・ω・)b' }
    [void](Add-Label $f $info 10 10 -bold)
    [void](Add-Label $f '前(元ファイル。書き換えていません)' 10 36 -bold)
    [void](Add-Label $f '後(マクロ実行後)' 555 36 -bold)
    foreach ($side in @(@{ X = 10; T = $p.Before }, @{ X = 555; T = $p.After })) {
        $t = New-Object Windows.Forms.TextBox
        $t.Multiline = $true; $t.ScrollBars = 'Both'; $t.WordWrap = $false; $t.ReadOnly = $true
        $t.Font = New-Object Drawing.Font('Consolas', 9)
        $t.Location = New-Object Drawing.Point($side.X, 58); $t.Size = New-Object Drawing.Size(535, 610)
        $t.Text = ($side.T -replace "`r?`n", "`r`n")
        $f.Controls.Add($t)
    }
    [void]$f.ShowDialog($form)
}
$bMacroPreview.Add_Click({
    $S = Get-FormSettings
    $m = Resolve-AppPath $S.macro
    if (-not $m -or -not (Test-Path -LiteralPath $m)) { Show-Err 'マクロが見つかりません'; return }
    $d = New-Object Windows.Forms.OpenFileDialog
    $d.Title = '試すログファイルを1つ選んでください(元ファイルは書き換えません)'
    $r = Resolve-AppPath $S.root
    if ($r -and (Test-Path -LiteralPath $r)) { $d.InitialDirectory = $r }
    if ($d.ShowDialog() -ne 'OK') { return }
    try { Show-Preview $S $d.FileName } catch { Show-Err "試し実行でエラー: $($_.Exception.Message)" }
})

# ============================================================
#  ① フォルダ一覧
# ============================================================
function Update-LeafList {
    $root = Resolve-AppPath $tRoot.Text
    if (-not $root -or -not (Test-Path -LiteralPath $root -PathType Container)) { Show-Err "フォルダが見つかりません:`n$root"; return $false }
    Write-Log "フォルダを調べています… $root"
    $groups = Find-LeafGroups $root
    $script:leafGroups = $groups
    $script:leafNames = New-Object System.Collections.ArrayList
    $list.Items.Clear()
    $saved = @($script:savedChecked)
    foreach ($name in $groups.Keys) {
        [void]$script:leafNames.Add($name)
        $on = ($saved.Count -eq 0) -or ($saved -contains $name)
        [void]$list.Items.Add("$name  ($($groups[$name].Count)か所)", $on)
    }
    $lList.Text = "最後の子フォルダ一覧($($list.Items.Count)種類)"
    return $true
}
$bList.Add_Click({ [void](Update-LeafList) })
$bAll.Add_Click({  for ($i = 0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $true) } })
$bNone.Add_Click({ for ($i = 0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $false) } })

# ============================================================
#  ② 実行 / ③ 統計だけ
# ============================================================
function Open-Report($res) { if ($chkOpen.Checked -and $res.Html -and (Test-Path -LiteralPath $res.Html)) { Start-Process $res.Html } }

function Start-Run {
    if (-not $script:leafNames -or $list.Items.Count -eq 0) { if (-not (Update-LeafList)) { return } }
    $names = Get-CheckedNames
    if ($names.Count -eq 0) { Show-Err '対象のフォルダを1つ以上チェックしてください'; return }
    $S = Get-FormSettings
    Save-Current
    Set-Busy $true
    try {
        $res = Invoke-MacroRun $S $names $cb
        if ($res.Ng -gt 0) { Show-Err "失敗したファイルが $($res.Ng) 件あります。ログを確認してください" }
        Open-Report $res
    } catch { Write-RunLog $cb "エラー: $($_.Exception.Message)"; Show-Err $_.Exception.Message }
    finally { Set-Busy $false }
}
$bRun.Add_Click({ Start-Run })

$bStat.Add_Click({
    $S = Get-FormSettings
    $d = New-Object Windows.Forms.OpenFileDialog
    $d.Multiselect = $true
    $d.Title = '統計に使う出力ファイルを選んでください(複数可)'
    $d.Filter = 'テキスト (*.txt;*.log)|*.txt;*.log|すべて (*.*)|*.*'
    $o = Resolve-AppPath $S.out
    if ($o) { $dir = [IO.Path]::GetDirectoryName($o); if ($dir -and (Test-Path -LiteralPath $dir)) { $d.InitialDirectory = $dir } }
    if ($d.ShowDialog() -ne 'OK') { return }
    Save-Current
    Set-Busy $true
    try { Open-Report (Invoke-StatsOnly $S $d.FileNames $cb) }
    catch { Write-RunLog $cb "エラー: $($_.Exception.Message)"; Show-Err $_.Exception.Message }
    finally { Set-Busy $false }
})

# ============================================================
#  お試し(サンプル一式)
# ============================================================
$bSample.Add_Click({
    if (-not (Test-Path -LiteralPath (Join-Path $script:SampleDir 'logs'))) { Show-Err "サンプルが見つかりません:`n$script:SampleDir"; return }
    $S = Get-SampleSettings
    Save-Profile 'お試し' $S
    Update-ProfileList 'お試し'
    Set-FormSettings $S
    $tabs.SelectedTab = $tRun
    $chkOpen.Checked = $true
    if (Update-LeafList) { Start-Run }
})

# ============================================================
#  起動
# ============================================================
$form.Add_FormClosing({ if (-not $bCancel.Enabled) { Save-Current } else { $script:cancel = $true } })
Import-OldSettings
$last = Get-LastProfile
Update-ProfileList $last
Set-FormSettings (Read-Profile (Get-ProfileText))
Write-Log "設定「$(Get-ProfileText)」を読み込みました"
[void]$form.ShowDialog()
