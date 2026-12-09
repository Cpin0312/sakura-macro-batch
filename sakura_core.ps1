# ============================================================
#  共通処理(画面版 sakura_batch.ps1 と 画面なし版 sakura_cli.ps1 の両方で使う)
#   - パスの変換(SharePoint の URL → Windows で開けるパス)
#   - 設定プロファイルの保存・読込
#   - 文字コードの自動判定
#   - 実行の流れ(マクロ → 出力 → 統計 → コピー)
#   - ツール自身のログ
# ============================================================
. (Join-Path $PSScriptRoot 'sakura_macro_engine.ps1')
. (Join-Path $PSScriptRoot 'sakura_stats.ps1')

$script:AppDir     = $PSScriptRoot
$script:ProfileDir = Join-Path $PSScriptRoot 'profiles'
$script:ToolLogDir = Join-Path $PSScriptRoot 'logs'
$script:SampleDir  = Join-Path $PSScriptRoot 'sample'

# ============================================================
#  パスの変換層
#  ここを通せば、ローカル・共有フォルダ(\\server\share)・SharePoint の URL を同じように扱える。
#  SharePoint は WebDAV(\\テナント.sharepoint.com@SSL\DavWWWRoot\...)に変換する。
#  ※ 別の方式(OneDrive 同期フォルダ、Graph API など)に変えるときは、この関数だけ直せばよい
# ============================================================
function Test-IsSharePointUrl([string]$p) { return $p -match '^https?://[^/]*sharepoint\.[a-z.]+(/|$)' }

function Resolve-AppPath([string]$p) {
    if (-not $p) { return $p }
    $p = $p.Trim().Trim('"')
    if (Test-IsSharePointUrl $p) {
        $uri = New-Object Uri($p)
        $path = $uri.AbsolutePath
        # 「すべてのドキュメント」画面の URL: ...AllItems.aspx?id=%2Fsites%2F...
        $q = $uri.Query.TrimStart('?')
        foreach ($kv in $q.Split('&')) {
            if ($kv -like 'id=*') { $path = $kv.Substring(3); break }
        }
        $path = [Uri]::UnescapeDataString($path)
        $path = $path -replace '^/:[a-z]:/[rsg]', ''            # 共有リンク(/:f:/r/sites/...)
        $path = $path -replace '/Forms/[^/]+\.aspx$', ''        # 一覧画面
        $path = $path.TrimEnd('/')
        return '\\' + $uri.Host + '@SSL\DavWWWRoot' + $path.Replace('/', '\')
    }
    return [Environment]::ExpandEnvironmentVariables($p)
}

# 接続テスト(画面の「パス確認」ボタン用)
function Test-AppPath([string]$p, [switch]$folder) {
    if (-not $p) { return '(空です)' }
    $r = Resolve-AppPath $p
    $kind = if (Test-IsSharePointUrl $p) { 'SharePoint' } elseif ($r -like '\\*') { '共有フォルダ' } else { 'ローカル' }
    $ok = if ($folder) { Test-Path -LiteralPath $r -PathType Container } else { Test-Path -LiteralPath $r }
    $msg = "[$kind] $r`n→ " + $(if ($ok) { 'OK:見つかりました' } else { 'NG:見つかりません' })
    if (-not $ok -and $kind -eq 'SharePoint') {
        $msg += "`n`nSharePoint に届かないときは:`n" +
                "・Edge で一度その SharePoint を開いてサインインする`n" +
                "・「WebClient」サービスが動いているか確認する`n" +
                "・または、ライブラリを OneDrive で同期して、そのフォルダのパスを指定する"
    }
    return $msg
}

# ============================================================
#  ツール自身のログ(logs\tool_yyyyMMdd.log)
# ============================================================
function Write-ToolLog([string]$msg) {
    try {
        if (-not (Test-Path -LiteralPath $script:ToolLogDir)) { [void](New-Item -ItemType Directory -Path $script:ToolLogDir) }
        $f = Join-Path $script:ToolLogDir ('tool_' + (Get-Date -Format 'yyyyMMdd') + '.log')
        [IO.File]::AppendAllText($f, (Get-Date -Format 'HH:mm:ss') + ' ' + $msg + "`r`n", (New-Object Text.UTF8Encoding($true)))
    } catch { }
}

# ============================================================
#  設定プロファイル(profiles\名前.json)
# ============================================================
function Get-DefaultSettings {
    return [ordered]@{
        root = ''; macro = ''; filter = '*.log;*.txt'; enc = '自動'; out = ''
        phrase = ''; unknown = 'ERROR;WARN;Warning;Alarm;Fault;異常;エラー;警告'
        dtRegex = '^\s*(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2}(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?)'
        unit = '日'; devMode = 'leaf'; devParam = ''
        mergeMin = '0'; from = ''; to = ''; dayShift = '8-20'; compareDays = '7'; threshold = '0'
        copyTo = ''; checked = @(); openReport = $true
    }
}

function Get-ProfileNames {
    if (-not (Test-Path -LiteralPath $script:ProfileDir)) { return @() }
    return @(Get-ChildItem -LiteralPath $script:ProfileDir -Filter '*.json' | Sort-Object Name | ForEach-Object { $_.BaseName })
}

function Read-Profile([string]$name) {
    $S = Get-DefaultSettings
    $f = Join-Path $script:ProfileDir "$name.json"
    if (Test-Path -LiteralPath $f) {
        try {
            $j = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) | ConvertFrom-Json
            foreach ($k in @($S.Keys)) { if ($null -ne $j.$k) { $S[$k] = $j.$k } }
            $S.checked = @($S.checked)
        } catch { Write-ToolLog "設定の読込に失敗: $f $($_.Exception.Message)" }
    }
    return $S
}

function Save-Profile([string]$name, $S) {
    if ($name -match '[\\/:*?"<>|]') { throw "設定名に使えない文字があります: $name" }
    if (-not (Test-Path -LiteralPath $script:ProfileDir)) { [void](New-Item -ItemType Directory -Path $script:ProfileDir) }
    $json = [pscustomobject]$S | ConvertTo-Json -Depth 3
    [IO.File]::WriteAllText((Join-Path $script:ProfileDir "$name.json"), $json, (New-Object Text.UTF8Encoding($true)))
    Set-LastProfile $name
}

function Remove-Profile([string]$name) {
    $f = Join-Path $script:ProfileDir "$name.json"
    if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f }
}

function Get-LastProfile {
    $f = Join-Path $script:ProfileDir '_last.txt'
    if (Test-Path -LiteralPath $f) { $n = ([IO.File]::ReadAllText($f)).Trim(); if ($n) { return $n } }
    return '既定'
}
function Set-LastProfile([string]$name) {
    if (-not (Test-Path -LiteralPath $script:ProfileDir)) { [void](New-Item -ItemType Directory -Path $script:ProfileDir) }
    [IO.File]::WriteAllText((Join-Path $script:ProfileDir '_last.txt'), $name)
}

# 前の版の sakura_batch.json があれば「既定」に移す
function Import-OldSettings {
    $old = Join-Path $script:AppDir 'sakura_batch.json'
    if ((Get-ProfileNames).Count -gt 0 -or -not (Test-Path -LiteralPath $old)) { return }
    try {
        $j = Get-Content -LiteralPath $old -Raw -Encoding UTF8 | ConvertFrom-Json
        $S = Get-DefaultSettings
        foreach ($k in 'root', 'macro', 'filter', 'out', 'phrase', 'unknown', 'devParam') { if ($j.$k) { $S[$k] = $j.$k } }
        if ($j.enc) { $S.enc = $j.enc }
        if ($j.unit) { $S.unit = $j.unit }
        switch ($j.dev) { '上からN番目のフォルダ' { $S.devMode = 'level' } '行から正規表現' { $S.devMode = 'regex' } }
        Save-Profile '既定' $S
        Write-ToolLog '前の版の設定を「既定」に移しました'
    } catch { }
}

# サンプル一式で動かすための設定
function Get-SampleSettings {
    $S = Get-DefaultSettings
    $S.root = Join-Path $script:SampleDir 'logs'
    $S.macro = Join-Path $script:SampleDir 'join_lines.mac'
    $S.phrase = Join-Path $script:SampleDir 'words.txt'
    $S.out = Join-Path $script:SampleDir 'out\result.txt'
    $S.filter = '*.log'
    $S.devMode = 'level'; $S.devParam = '2'
    $S.mergeMin = '5'; $S.compareDays = '3'; $S.threshold = '3'
    return $S
}

# ============================================================
#  文字コード
# ============================================================
function Read-TextAuto([string]$path, [string]$encName) {
    $b = [IO.File]::ReadAllBytes($path)
    switch ($encName) {
        'Shift_JIS' { return [Text.Encoding]::GetEncoding(932).GetString($b) }
        'UTF-8' {
            $off = 0; if ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) { $off = 3 }
            return [Text.Encoding]::UTF8.GetString($b, $off, $b.Length - $off)
        }
    }
    # 自動
    if ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) { return [Text.Encoding]::UTF8.GetString($b, 3, $b.Length - 3) }
    if ($b.Length -ge 2 -and $b[0] -eq 0xFF -and $b[1] -eq 0xFE) { return [Text.Encoding]::Unicode.GetString($b, 2, $b.Length - 2) }
    try { return (New-Object Text.UTF8Encoding($false, $true)).GetString($b) }
    catch { return [Text.Encoding]::GetEncoding(932).GetString($b) }
}

function Get-OutputEncoding([string]$encName) {
    switch ($encName) {
        'Shift_JIS' { return [Text.Encoding]::GetEncoding(932) }
        'UTF-8'     { return (New-Object Text.UTF8Encoding($false)) }
        default     { return (New-Object Text.UTF8Encoding($true)) }   # 自動 → BOM付き UTF-8
    }
}

# ============================================================
#  フォルダ・ファイル
# ============================================================
function Find-LeafGroups([string]$root) {
    $map = New-Object 'System.Collections.Generic.SortedDictionary[string,System.Collections.ArrayList]'
    $dirs = @(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Directory -Recurse -ErrorAction SilentlyContinue)
    foreach ($d in $dirs) {
        $hasSub = Get-ChildItem -LiteralPath $d.FullName -Directory -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $hasSub) {
            if (-not $map.ContainsKey($d.Name)) { $map[$d.Name] = New-Object System.Collections.ArrayList }
            [void]$map[$d.Name].Add($d.FullName)
        }
    }
    return ,$map
}

function Get-TargetFiles($S, $names) {
    $root = Resolve-AppPath $S.root
    $groups = Find-LeafGroups $root
    if (-not $names -or @($names).Count -eq 0) { $names = @($groups.Keys) }
    $patterns = @(([string]$S.filter) -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($patterns.Count -eq 0) { $patterns = @('*') }
    $files = New-Object System.Collections.ArrayList
    foreach ($n in $names) {
        if (-not $groups.ContainsKey($n)) { continue }
        foreach ($dir in $groups[$n]) {
            foreach ($f in (Get-ChildItem -LiteralPath $dir -File | Sort-Object Name)) {
                $name = $f.Name
                if (@($patterns | Where-Object { $name -like $_ }).Count -gt 0) { [void]$files.Add($f.FullName) }
            }
        }
    }
    return ,$files.ToArray()
}

# ============================================================
#  統計の入れ物を設定から作る(文言が無ければ $null、設定の誤りは例外)
# ============================================================
function ConvertTo-IntSetting($v, [string]$name) {
    $s = ([string]$v).Trim(); if ($s -eq '') { return 0 }
    $n = 0; if (-not [int]::TryParse($s, [ref]$n) -or $n -lt 0) { throw "「$name」は 0 以上の数字で入れてください: $s" }
    return $n
}
function ConvertTo-DateSetting($v, [string]$name) {
    $s = ([string]$v).Trim(); if ($s -eq '') { return $null }
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact(($s -replace '[/\.]', '-'), @('yyyy-M-d', 'yyyyMMdd'), [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    throw "「$name」は 2026/12/01 の形で入れてください: $s"
}

function New-StatsFromSettings($S) {
    $phrases = Read-PhraseFile (Resolve-AppPath $S.phrase)
    if (@($phrases | Where-Object { -not $_.Exclude }).Count -eq 0) { return $null }
    $ds = 8; $de = 20
    if (([string]$S.dayShift) -match '^\s*(\d{1,2})\s*-\s*(\d{1,2})\s*$') { $ds = [int]$Matches[1]; $de = [int]$Matches[2] }
    elseif ($S.dayShift) { throw "「日勤の時間」は 8-20 の形で入れてください: $($S.dayShift)" }
    $from = ConvertTo-DateSetting $S.from '期間(開始)'
    $to   = ConvertTo-DateSetting $S.to '期間(終了)'
    if ($from -and $to -and $from -gt $to) { throw '期間の開始が終了より後になっています' }
    $opt = @{
        Root = (Resolve-AppPath $S.root); Phrases = $phrases
        UnknownKeys = @(([string]$S.unknown) -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        DtRegex = ([string]$S.dtRegex).Trim(); DateUnit = $S.unit
        DeviceMode = $S.devMode; DeviceParam = ([string]$S.devParam).Trim()
        MergeMin = (ConvertTo-IntSetting $S.mergeMin '連続をまとめる(分)')
        From = $from; To = $to; DayStart = $ds; DayEnd = $de
        CompareDays = (ConvertTo-IntSetting $S.compareDays '比較の日数')
        Threshold = (ConvertTo-IntSetting $S.threshold 'しきい値')
    }
    try { return New-StatsContext $opt }
    catch { throw "正規表現が正しくありません(日時 または 装置の設定): $($_.Exception.Message)" }
}

function Get-SettingLines($S) {
    $dev = switch ($S.devMode) { 'level' { "上から $($S.devParam) 番目のフォルダ" } 'regex' { "行から正規表現 $($S.devParam)" } default { '最後の子フォルダ名' } }
    return @(
        "フォルダ=$($S.root)", "マクロ=$($S.macro)", "絞込み=$($S.filter)", "文字コード=$($S.enc)",
        "文言ファイル=$($S.phrase)", "未登録キーワード=$($S.unknown)", "日時の正規表現=$($S.dtRegex)",
        "日付の単位=$($S.unit)", "装置=$dev", "連続をまとめる=$($S.mergeMin) 分",
        "期間=$($S.from) 〜 $($S.to)", "日勤=$($S.dayShift)", "比較=$($S.compareDays) 日", "しきい値=1日 $($S.threshold) 件")
}

# ============================================================
#  実行の流れ
#  $cb = @{ Log = { param($m) }; Progress = { param($i, $n) }; Cancel = { $false } }
# ============================================================
function Invoke-Cb($cb, [string]$name, $a, $b) {
    if ($cb -and $cb[$name]) { return & $cb[$name] $a $b }
}
function Write-RunLog($cb, [string]$m) { Write-ToolLog $m; [void](Invoke-Cb $cb 'Log' $m) }

function Copy-Report($S, [string]$statsDir, $cb) {
    if (-not $S.copyTo) { return }
    try {
        $dest = Resolve-AppPath $S.copyTo
        if (-not (Test-Path -LiteralPath $dest)) { [void](New-Item -ItemType Directory -Path $dest -Force) }
        Copy-Item -LiteralPath $statsDir -Destination $dest -Recurse -Force
        Write-RunLog $cb "レポートをコピーしました → $(Join-Path $dest (Split-Path $statsDir -Leaf))"
    } catch { Write-RunLog $cb "レポートのコピーに失敗: $($_.Exception.Message)" }
}

# マクロを1ファイルだけ試す(元ファイルは読むだけ)
function Invoke-MacroPreview($S, [string]$file) {
    $cmds = Read-SakuraMacro (Resolve-AppPath $S.macro)
    $before = Read-TextAuto $file $S.enc
    $res = Invoke-SakuraMacro $cmds $before
    return @{ Before = $before; After = $res.Text; Unsupported = $res.Unsupported; CmdCount = $cmds.Count }
}

# ② マクロ実行 → 出力 → 統計 → コピー
function Invoke-MacroRun($S, $names, $cb) {
    $res = @{ OutFile = $null; StatsDir = $null; Html = $null; Done = 0; Ng = 0; Cancelled = $false }
    $root  = Resolve-AppPath $S.root
    $macro = Resolve-AppPath $S.macro
    $out   = Resolve-AppPath $S.out
    if (-not $root -or -not (Test-Path -LiteralPath $root -PathType Container)) { throw "フォルダが見つかりません: $root" }
    if (-not $macro -or -not (Test-Path -LiteralPath $macro)) { throw "マクロが見つかりません: $macro" }
    if (-not $out) { throw '出力ファイルを指定してください' }
    $outDirBase = [IO.Path]::GetDirectoryName($out)
    if (-not (Test-Path -LiteralPath $outDirBase)) { [void](New-Item -ItemType Directory -Path $outDirBase -Force) }

    $ctx = New-StatsFromSettings $S
    $cmds = Read-SakuraMacro $macro
    if ($cmds.Count -eq 0) { throw 'マクロから命令を読み取れませんでした' }

    $files = Get-TargetFiles $S $names
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $base = [IO.Path]::GetFileNameWithoutExtension($out) + '_' + $stamp
    $res.OutFile = Join-Path $outDirBase ($base + [IO.Path]::GetExtension($out))
    $outEnc = Get-OutputEncoding $S.enc

    Write-RunLog $cb "=== 開始 $(Get-Date)  対象 $($files.Count) ファイル ==="
    if (-not $ctx) { Write-RunLog $cb '(文言ファイルが無い・空なので統計は作りません)' }
    $warned = @{}
    $i = 0
    foreach ($f in $files) {
        if (Invoke-Cb $cb 'Cancel') { $res.Cancelled = $true; Write-RunLog $cb '*** 中止しました ***'; break }
        $i++
        try {
            $r = Invoke-SakuraMacro $cmds (Read-TextAuto $f $S.enc)
            foreach ($u in $r.Unsupported) { if (-not $warned[$u]) { $warned[$u] = 1; Write-RunLog $cb "未対応のため飛ばしたマクロ命令: $u" } }
            [IO.File]::AppendAllText($res.OutFile, "##### $f`r`n$($r.Text)`r`n", $outEnc)
            if ($ctx) { Add-StatsLines $ctx $f ($r.Text -split "`r?`n") }
            $res.Done++
            [void](Invoke-Cb $cb 'Log' "OK  $f")
        } catch {
            $res.Ng++
            Write-RunLog $cb "NG  $f : $($_.Exception.Message)"
        }
        [void](Invoke-Cb $cb 'Progress' $i $files.Count)
    }
    Write-RunLog $cb "=== マクロ完了 成功 $($res.Done) / 失敗 $($res.Ng) → $($res.OutFile) ==="

    if ($ctx -and $res.Done -gt 0) {
        $res.StatsDir = Join-Path $outDirBase ($base + '_統計')
        $res.Html = Export-Stats $ctx $res.StatsDir (Get-SettingLines $S)
        Write-StatsSummary $ctx $res.StatsDir $cb
        Copy-Report $S $res.StatsDir $cb
    }
    return $res
}

# ③ 出力ファイル(複数)から統計だけ作る
function Invoke-StatsOnly($S, $files, $cb) {
    $res = @{ StatsDir = $null; Html = $null; Cancelled = $false }
    $ctx = New-StatsFromSettings $S
    if (-not $ctx) { throw '文言ファイルを指定してください(「見本作成」で作れます)' }
    Write-RunLog $cb "=== 統計だけ $(@($files).Count) ファイル ==="
    $i = 0
    foreach ($p in ($files | Sort-Object)) {
        if (Invoke-Cb $cb 'Cancel') { $res.Cancelled = $true; Write-RunLog $cb '*** 中止しました ***'; break }
        $i++
        try { Add-StatsOutputText $ctx $p (Read-TextAuto $p $S.enc); [void](Invoke-Cb $cb 'Log' "読込  $p") }
        catch { Write-RunLog $cb "NG  $p : $($_.Exception.Message)" }
        [void](Invoke-Cb $cb 'Progress' $i @($files).Count)
    }
    $res.StatsDir = Join-Path ([IO.Path]::GetDirectoryName(@($files)[0])) ('統計_まとめ_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $res.Html = Export-Stats $ctx $res.StatsDir (Get-SettingLines $S)
    Write-StatsSummary $ctx $res.StatsDir $cb
    Copy-Report $S $res.StatsDir $cb
    return $res
}

function Write-StatsSummary($ctx, [string]$dir, $cb) {
    $R = $ctx.R
    Write-RunLog $cb ("--- 統計 --- ファイル {0} / 行 {1} / 発生 {2} / 連続まとめ {3} / 重複 {4} / 除外 {5} / 期間外 {6} / 未登録 {7} / しきい値超え {8}" -f `
        $ctx.Files.Count, $ctx.LineCount, @($R.Counted).Count, $R.Merged, $ctx.Dup, $ctx.Excluded, $R.OutOfPeriod, @($R.Unknown).Count, @($R.Warn).Count)
    Write-RunLog $cb "統計フォルダ → $dir"
}
