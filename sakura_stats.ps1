# ============================================================
#  統計レイヤー
#  マクロで1件1行にしたログから「発生」を集め、最後にまとめて集計する
#
#  流れ: Add-StatsLines(行を取り込む) → Complete-Stats(期間・連続まとめ・集計)
#        → Export-Stats(CSV と レポート.html を書き出す)
#
#  文言ファイル(1行に1つ、# はコメント)
#    エラー|Motor overload          … 行に含まれていれば当たり(大文字小文字は区別しない)
#    エラー|re:Motor\d+ overload    … re: で始めると正規表現
#    除外|Heartbeat                 … 分類「除外」は数えず、未登録にも入れない
#    Motor overload                 … 分類を省くと「その他」
# ============================================================

# ---------- 文言ファイル ----------
function Read-PhraseFile([string]$path) {
    $list = New-Object System.Collections.ArrayList
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return ,$list.ToArray() }
    $seen = @{}
    $n = 0
    foreach ($raw in [IO.File]::ReadAllLines($path, [Text.Encoding]::UTF8)) {
        $n++
        $l = $raw.Trim()
        if ($l -eq '' -or $l.StartsWith('#')) { continue }
        $p = $l.IndexOf('|')
        if ($p -ge 0) { $cat = $l.Substring(0, $p).Trim(); $text = $l.Substring($p + 1).Trim() }
        else { $cat = 'その他'; $text = $l }
        if ($text -eq '') { continue }
        if (-not $cat) { $cat = 'その他' }
        $isRe = $false; $re = $null
        if ($text.StartsWith('re:')) {
            $isRe = $true
            try { $re = New-Object Text.RegularExpressions.Regex($text.Substring(3), 'IgnoreCase') }
            catch { throw "文言ファイル $n 行目の正規表現が正しくありません: $text" }
        }
        $label = "${cat}:${text}"
        if ($seen.ContainsKey($label)) { continue }
        $seen[$label] = 1
        [void]$list.Add([pscustomobject]@{
            Cat = $cat; Text = $text; Label = $label; IsRegex = $isRe; Re = $re; Exclude = ($cat -eq '除外') })
    }
    return ,$list.ToArray()
}

function Test-PhraseMatch($p, [string]$line) {
    if ($p.IsRegex) { return $p.Re.IsMatch($line) }
    return $line.IndexOf($p.Text, [StringComparison]::OrdinalIgnoreCase) -ge 0
}

# ---------- 入れ物 ----------
# $opt: Root, Phrases, UnknownKeys, DtRegex, DateUnit('日'|'月'),
#       DeviceMode('leaf'|'level'|'regex'), DeviceParam, MergeMin(分, 0=しない),
#       From, To ([datetime] or $null), DayStart, DayEnd(日勤の時間 例 8,20),
#       CompareDays(0=しない), Threshold(1日あたり, 0=しない)
function New-StatsContext($opt) {
    $dtRe = $null
    if ($opt.DtRegex) { $dtRe = New-Object Text.RegularExpressions.Regex($opt.DtRegex) }
    $devRe = $null
    if ($opt.DeviceMode -eq 'regex' -and $opt.DeviceParam) { $devRe = New-Object Text.RegularExpressions.Regex($opt.DeviceParam) }
    $count = @($opt.Phrases | Where-Object { -not $_.Exclude })
    $excl  = @($opt.Phrases | Where-Object { $_.Exclude })
    return @{
        Opt = $opt; DtRe = $dtRe; DevRe = $devRe
        CountPhrases = $count; ExcludePhrases = $excl
        Seen      = New-Object 'System.Collections.Generic.HashSet[string]'
        Files     = New-Object 'System.Collections.Generic.HashSet[string]'
        LineCount = 0; Dup = 0; Excluded = 0
        Events    = New-Object System.Collections.ArrayList   # 当たった発生(まとめる前)
        Unknown   = New-Object System.Collections.ArrayList
        R         = $null                                       # Complete-Stats の結果
    }
}

function Get-StatsDevice($ctx, [string]$sourcePath, [string]$line) {
    $o = $ctx.Opt
    switch ($o.DeviceMode) {
        'regex' {
            if ($ctx.DevRe) {
                $m = $ctx.DevRe.Match($line)
                if ($m.Success) { if ($m.Groups.Count -gt 1 -and $m.Groups[1].Success) { return $m.Groups[1].Value } else { return $m.Value } }
            }
            return '(不明)'
        }
        'level' {
            $n = 1; [void][int]::TryParse([string]$o.DeviceParam, [ref]$n); if ($n -lt 1) { $n = 1 }
            $dir = [IO.Path]::GetDirectoryName($sourcePath)
            $root = ([string]$o.Root).TrimEnd('\', '/')
            $rel = $dir
            if ($root -and $dir.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $rel = $dir.Substring($root.Length) }
            $parts = @($rel -split '[\\/]' | Where-Object { $_ -ne '' })
            if ($parts.Count -ge $n) { return $parts[$n - 1] }
            return '(不明)'
        }
        default { return [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($sourcePath)) }
    }
}

# 行から日時を取り出す → @{ Time = [datetime] or $null; HasTime; Raw }
$script:DtFormats = @('yyyy-M-d', 'yyyy-M-d H:m', 'yyyy-M-d H:m:s', 'yyyy-M-dTH:m:s', 'yyyy-M-d H:m:s.fff', 'yyyyMMdd', 'yyyyMMdd HHmmss', 'yyyyMMddHHmmss')
function Get-StatsTime($ctx, [string]$line) {
    $r = @{ Time = $null; HasTime = $false; Raw = $null }
    if (-not $ctx.DtRe) { return $r }
    $m = $ctx.DtRe.Match($line)
    if (-not $m.Success) { return $r }
    $s = if ($m.Groups.Count -gt 1 -and $m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Value }
    $s = ($s.Trim() -replace '[/\.](?=\d)', '-') -replace '\s+', ' '
    $r.Raw = $s
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($s, [string[]]$script:DtFormats, [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d) -or [datetime]::TryParse($s, [ref]$d)) {
        $r.Time = $d
        $r.HasTime = $s -match '\d:\d|\d{6}$'
    }
    return $r
}

function Get-DateKey($ctx, $t) {
    if ($t.Time) { if ($ctx.Opt.DateUnit -eq '月') { return $t.Time.ToString('yyyy-MM') } else { return $t.Time.ToString('yyyy-MM-dd') } }
    if ($t.Raw) { return $t.Raw }
    return '(日付なし)'
}

# ---------- 取り込み ----------
function Add-StatsLines($ctx, [string]$sourcePath, [string[]]$lines) {
    [void]$ctx.Files.Add($sourcePath)
    $ukeys = $ctx.Opt.UnknownKeys
    foreach ($raw in $lines) {
        $line = $raw.Trim()
        if ($line -eq '') { continue }
        $ctx.LineCount++
        $dev = Get-StatsDevice $ctx $sourcePath $line
        if (-not $ctx.Seen.Add($dev + [char]1 + $line)) { $ctx.Dup++; continue }   # 二重カウント防止

        $skip = $false
        foreach ($p in $ctx.ExcludePhrases) { if (Test-PhraseMatch $p $line) { $skip = $true; break } }
        if ($skip) { $ctx.Excluded++; continue }

        $t = $null
        $hit = $false
        foreach ($p in $ctx.CountPhrases) {
            if (Test-PhraseMatch $p $line) {
                if (-not $t) { $t = Get-StatsTime $ctx $line }
                $hit = $true
                [void]$ctx.Events.Add([pscustomobject]@{
                    Time = $t.Time; HasTime = $t.HasTime; DateKey = (Get-DateKey $ctx $t)
                    Dev = $dev; Label = $p.Label; Cat = $p.Cat; Text = $p.Text
                    File = $sourcePath; Line = $line; Counted = $true })
            }
        }
        if (-not $hit -and $ukeys) {
            foreach ($k in $ukeys) {
                if ($line.IndexOf($k, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                    if (-not $t) { $t = Get-StatsTime $ctx $line }
                    [void]$ctx.Unknown.Add([pscustomobject]@{
                        Time = $t.Time; DateKey = (Get-DateKey $ctx $t); Dev = $dev; Key = $k; File = $sourcePath; Line = $line })
                    break
                }
            }
        }
    }
}

# 出力ファイル(##### 元ファイル の見出し付き)の中身を取り込む
function Add-StatsOutputText($ctx, [string]$path, [string]$text) {
    $cur = $path
    $buf = New-Object System.Collections.Generic.List[string]
    foreach ($l in ($text -split "`r?`n")) {
        if ($l.StartsWith('##### ')) {
            if ($buf.Count) { Add-StatsLines $ctx $cur $buf.ToArray(); $buf.Clear() }
            $cur = $l.Substring(6).Trim()
        } else { $buf.Add($l) }
    }
    if ($buf.Count) { Add-StatsLines $ctx $cur $buf.ToArray() }
}

# ---------- 集計 ----------
function Test-InPeriod($ctx, $time) {
    $o = $ctx.Opt
    if (-not $o.From -and -not $o.To) { return $true }
    if (-not $time) { return $false }
    if ($o.From -and $time -lt $o.From.Date) { return $false }
    if ($o.To -and $time -ge $o.To.Date.AddDays(1)) { return $false }
    return $true
}

function Add-Count($h, [string]$k, [int]$v = 1) { if ($h.ContainsKey($k)) { $h[$k] += $v } else { $h[$k] = $v } }

function Complete-Stats($ctx) {
    $o = $ctx.Opt
    $R = @{ OutOfPeriod = 0; Merged = 0 }

    # 期間で絞る
    $ev = New-Object System.Collections.ArrayList
    foreach ($e in $ctx.Events) { if (Test-InPeriod $ctx $e.Time) { [void]$ev.Add($e) } else { $R.OutOfPeriod++ } }
    $R.Unknown = @($ctx.Unknown | Where-Object { Test-InPeriod $ctx $_.Time })

    # 連続発生をまとめる(同じ装置・同じ文言で MergeMin 分以内に続いたものは1回)
    $sorted = @($ev | Sort-Object Dev, Label, @{ Expression = { if ($_.Time) { $_.Time } else { [datetime]::MaxValue } } })
    $prevKey = $null; $prevTime = $null
    foreach ($e in $sorted) {
        $k = $e.Dev + [char]1 + $e.Label
        if ($k -ne $prevKey) { $prevKey = $k; $prevTime = $null }
        if ($o.MergeMin -gt 0 -and $e.Time -and $prevTime -and ($e.Time - $prevTime).TotalMinutes -le $o.MergeMin) {
            $e.Counted = $false; $R.Merged++
        } else { $e.Counted = $true }
        if ($e.Time) { $prevTime = $e.Time }
    }
    $R.All = $sorted
    $C = @($sorted | Where-Object { $_.Counted })
    $R.Counted = $C

    $labels = @($ctx.CountPhrases | ForEach-Object { $_.Label })
    $R.Labels = $labels
    $devs  = New-Object 'System.Collections.Generic.SortedSet[string]'
    $dates = New-Object 'System.Collections.Generic.SortedSet[string]'
    $byDev = @{}; $byDate = @{}; $byDDL = @{}; $byHour = @{}; $byShift = @{}; $byDayDevLabel = @{}
    $first = @{}; $last = @{}
    foreach ($e in $C) {
        [void]$devs.Add($e.Dev); [void]$dates.Add($e.DateKey)
        Add-Count $byDev  "$($e.Dev)`t$($e.Label)"
        Add-Count $byDate "$($e.DateKey)`t$($e.Label)"
        Add-Count $byDDL  "$($e.DateKey)`t$($e.Dev)`t$($e.Label)"
        if ($e.Time) {
            Add-Count $byDayDevLabel "$($e.Time.ToString('yyyy-MM-dd'))`t$($e.Dev)`t$($e.Label)"
            $fk = "$($e.Dev)`t$($e.Label)"
            if (-not $first.ContainsKey($fk) -or $e.Time -lt $first[$fk]) { $first[$fk] = $e.Time }
            if (-not $last.ContainsKey($fk)  -or $e.Time -gt $last[$fk])  { $last[$fk]  = $e.Time }
        }
        if ($e.HasTime) {
            $h = $e.Time.Hour
            Add-Count $byHour "$h`t$($e.Label)"
            $shift = if ($h -ge $o.DayStart -and $h -lt $o.DayEnd) { '日勤' } else { '夜勤' }
            Add-Count $byShift "$shift`t$($e.Label)"
        }
    }
    $R.Devs = @($devs); $R.Dates = @($dates)
    $R.ByDev = $byDev; $R.ByDate = $byDate; $R.ByDDL = $byDDL; $R.ByHour = $byHour; $R.ByShift = $byShift

    # 発生期間(装置×文言ごとの件数・最初・最後)
    $maxTime = $null
    foreach ($e in $C) { if ($e.Time -and (-not $maxTime -or $e.Time -gt $maxTime)) { $maxTime = $e.Time } }
    $R.MaxTime = $maxTime
    $span = New-Object System.Collections.ArrayList
    foreach ($kv in ($byDev.GetEnumerator() | Sort-Object Name)) {
        $p = $kv.Key.Split("`t")
        $f = $first[$kv.Key]; $l = $last[$kv.Key]
        $ago = ''
        if ($l -and $maxTime) { $ago = [int]($maxTime.Date - $l.Date).TotalDays }
        [void]$span.Add([pscustomobject][ordered]@{
            '装置' = $p[0]; '文言' = $p[1]; '件数' = $kv.Value
            '最初' = $(if ($f) { $f.ToString('yyyy/MM/dd HH:mm:ss') } else { '' })
            '最後' = $(if ($l) { $l.ToString('yyyy/MM/dd HH:mm:ss') } else { '' })
            '最後から(日)' = $ago })
    }
    $R.Span = $span

    # 前の期間との比較(直近 N 日 と その前の N 日)
    $R.Compare = @(); $R.CompareRange = ''
    if ($o.CompareDays -gt 0) {
        $end = $null
        if ($o.To) { $end = $o.To.Date } elseif ($maxTime) { $end = $maxTime.Date }
        if ($end) {
            $n = [int]$o.CompareDays
            $recentFrom = $end.AddDays(-$n + 1); $prevFrom = $end.AddDays(-2 * $n + 1)
            $R.CompareRange = "直近 {0:yyyy/MM/dd}〜{1:yyyy/MM/dd} / 前回 {2:yyyy/MM/dd}〜{3:yyyy/MM/dd}" -f $recentFrom, $end, $prevFrom, $recentFrom.AddDays(-1)
            $rc = @{}; $pc = @{}
            foreach ($e in $C) {
                if (-not $e.Time) { continue }
                $d = $e.Time.Date; $k = "$($e.Dev)`t$($e.Label)"
                if ($d -ge $recentFrom -and $d -le $end) { Add-Count $rc $k }
                elseif ($d -ge $prevFrom -and $d -lt $recentFrom) { Add-Count $pc $k }
            }
            $keys = New-Object 'System.Collections.Generic.SortedSet[string]'
            foreach ($k in $rc.Keys) { [void]$keys.Add($k) }
            foreach ($k in $pc.Keys) { [void]$keys.Add($k) }
            $cmp = New-Object System.Collections.ArrayList
            foreach ($k in $keys) {
                $p = $k.Split("`t"); $a = [int]$rc[$k]; $b = [int]$pc[$k]
                $judge = if ($b -eq 0 -and $a -gt 0) { '新規' } elseif ($a -eq 0) { 'なくなった' } elseif ($a -gt $b) { '増加' } elseif ($a -lt $b) { '減少' } else { '同じ' }
                [void]$cmp.Add([pscustomobject][ordered]@{ '装置' = $p[0]; '文言' = $p[1]; '直近' = $a; '前回' = $b; '増減' = ($a - $b); '判定' = $judge })
            }
            $R.Compare = @($cmp | Sort-Object @{ Expression = { switch ($_.'判定') { '新規' { 0 } '増加' { 1 } default { 2 } } } }, @{ Expression = '増減'; Descending = $true })
        }
    }

    # しきい値(1日あたり)
    $R.Warn = @()
    if ($o.Threshold -gt 0) {
        $R.Warn = @($byDayDevLabel.GetEnumerator() | Where-Object { $_.Value -gt $o.Threshold } | ForEach-Object {
            $p = $_.Key.Split("`t")
            [pscustomobject][ordered]@{ '日付' = $p[0]; '装置' = $p[1]; '文言' = $p[2]; '件数' = $_.Value; 'しきい値' = $o.Threshold }
        } | Sort-Object '件数' -Descending)
    }

    # 未登録のまとめ(数字を # に)
    $g = @{}
    foreach ($u in $R.Unknown) {
        $msg = $u.Line
        if ($ctx.DtRe) { $msg = $ctx.DtRe.Replace($msg, '', 1) }
        $msg = ($msg -replace '\d+', '#').Trim()
        if ($msg.Length -gt 200) { $msg = $msg.Substring(0, 200) }
        if (-not $g.ContainsKey($msg)) { $g[$msg] = @{ N = 0; Devs = New-Object 'System.Collections.Generic.SortedSet[string]'; Ex = $u.Line } }
        $g[$msg].N++; [void]$g[$msg].Devs.Add($u.Dev)
    }
    $R.UnknownGroups = @($g.GetEnumerator() | Sort-Object { $_.Value.N } -Descending | ForEach-Object {
        [pscustomobject][ordered]@{ '件数' = $_.Value.N; 'まとめた内容' = $_.Key; '装置' = (@($_.Value.Devs) -join ' / '); '例' = $_.Value.Ex } })

    $ctx.R = $R
    return $R
}

# ---------- 表の形 ----------
function New-Pivot([string]$rowName, $rowKeys, $labels, $counts) {
    $rows = New-Object System.Collections.ArrayList
    $colTotal = @{}
    foreach ($rk in $rowKeys) {
        $row = [ordered]@{ $rowName = [string]$rk }; $t = 0
        foreach ($lb in $labels) {
            $v = [int]$counts["$rk`t$lb"]
            $row[$lb] = $v; $t += $v; $colTotal[$lb] = [int]$colTotal[$lb] + $v
        }
        $row['合計'] = $t
        [void]$rows.Add([pscustomobject]$row)
    }
    $tot = [ordered]@{ $rowName = '合計' }; $all = 0
    foreach ($lb in $labels) { $tot[$lb] = [int]$colTotal[$lb]; $all += [int]$colTotal[$lb] }
    $tot['合計'] = $all
    [void]$rows.Add([pscustomobject]$tot)
    return ,$rows.ToArray()
}

function Save-Csv($rows, [string]$path) {
    $rows = @($rows)
    if ($rows.Count -gt 0) { $rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8 }
}

function ConvertTo-HtmlText([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }

function ConvertTo-HtmlTable($rows, [string]$firstCol, [switch]$heat, [int]$max = 1) {
    $rows = @($rows)
    if ($rows.Count -eq 0) { return '<div>ありません</div>' }
    $cols = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append('<table><tr>')
    foreach ($c in $cols) { [void]$sb.Append("<th>$(ConvertTo-HtmlText $c)</th>") }
    [void]$sb.Append('</tr>')
    foreach ($r in $rows) {
        $isTot = $firstCol -and ($r.$firstCol -eq '合計')
        [void]$sb.Append($(if ($isTot) { '<tr class="total">' } else { '<tr>' }))
        foreach ($c in $cols) {
            $v = $r.$c
            $isNum = ($v -is [int]) -or ($v -is [long])
            if ($heat -and -not $isTot -and $c -ne $firstCol -and $c -ne '合計' -and $isNum -and $v -gt 0) {
                $a = [Math]::Round(0.15 + 0.75 * [Math]::Min(1, $v / [double]$max), 2)
                $aTxt = $a.ToString([Globalization.CultureInfo]::InvariantCulture)
                [void]$sb.Append("<td style=`"background:rgba(240,138,126,$aTxt)`">$v</td>")
            } else {
                $cls = if ($isNum) { '' } else { ' class="txt"' }
                [void]$sb.Append("<td$cls>$(ConvertTo-HtmlText ([string]$v))</td>")
            }
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</table>')
    return $sb.ToString()
}

function Get-PivotMax($rows, [string]$firstCol, $labels) {
    $m = 1
    foreach ($r in $rows) { if ($r.$firstCol -ne '合計') { foreach ($lb in $labels) { if ([int]$r.$lb -gt $m) { $m = [int]$r.$lb } } } }
    return $m
}

# ---------- 書き出し ----------
function Export-Stats($ctx, [string]$outDir, $settingLines = @()) {
    if (-not $ctx.R) { [void](Complete-Stats $ctx) }
    $R = $ctx.R; $o = $ctx.Opt; $labels = $R.Labels
    if (-not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }

    $pDev   = New-Pivot '装置' $R.Devs $labels $R.ByDev
    $pDate  = New-Pivot '日付' $R.Dates $labels $R.ByDate
    $pHour  = New-Pivot '時' @(0..23) $labels $R.ByHour
    $pShift = New-Pivot '勤務帯' @('日勤', '夜勤') $labels $R.ByShift
    Save-Csv $pDev      (Join-Path $outDir '装置別.csv')
    Save-Csv $pDate     (Join-Path $outDir '日付別.csv')
    Save-Csv $pHour     (Join-Path $outDir '時間帯別.csv')
    Save-Csv $pShift    (Join-Path $outDir '勤務帯別.csv')
    Save-Csv $R.Span    (Join-Path $outDir '発生期間.csv')
    Save-Csv $R.Compare (Join-Path $outDir '比較.csv')
    Save-Csv $R.Warn    (Join-Path $outDir 'しきい値超え.csv')

    $catOf = @{}; foreach ($p in $ctx.CountPhrases) { $catOf[$p.Label] = $p }
    $detail = @($R.ByDDL.GetEnumerator() | ForEach-Object {
        $p = $_.Key.Split("`t"); $ph = $catOf[$p[2]]
        [pscustomobject][ordered]@{ '日付' = $p[0]; '装置' = $p[1]; '分類' = $ph.Cat; '文言' = $ph.Text; '件数' = $_.Value } } |
        Sort-Object '日付', '装置', '分類', '文言')
    Save-Csv $detail (Join-Path $outDir '明細_集計用.csv')

    Save-Csv @($R.All | ForEach-Object {
        [pscustomobject][ordered]@{
            '日時' = $(if ($_.Time) { $_.Time.ToString('yyyy/MM/dd HH:mm:ss') } else { $_.DateKey }); '装置' = $_.Dev
            '分類' = $_.Cat; '文言' = $_.Text; '数え方' = $(if ($_.Counted) { '数えた' } else { '連続のためまとめた' })
            'ファイル' = $_.File; '行' = $_.Line } }) (Join-Path $outDir '該当行.csv')
    Save-Csv @($R.Unknown | ForEach-Object {
        [pscustomobject][ordered]@{ '日付' = $_.DateKey; '装置' = $_.Dev; 'キーワード' = $_.Key; 'ファイル' = $_.File; '行' = $_.Line } }) (Join-Path $outDir '未登録.csv')
    Save-Csv $R.UnknownGroups (Join-Path $outDir '未登録_まとめ.csv')

    # ---------- レポート.html(ゆる妖精) ----------
    $hit = @($R.Counted).Count
    $newCnt = @($R.Compare | Where-Object { $_.'判定' -eq '新規' }).Count
    $upCnt  = @($R.Compare | Where-Object { $_.'判定' -eq '増加' }).Count
    $warnCnt = @($R.Warn).Count
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append(@"
<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><title>ログ統計レポート</title>
<style>
body{font-family:"Meiryo UI",sans-serif;background:#fdf6ec;color:#4a3a35;margin:20px}
h1{font-size:22px;margin:0 0 4px} h2{font-size:17px;margin:0 0 10px}
.card{background:#fff;border:2.5px solid #4a3a35;border-radius:14px;box-shadow:4px 4px 0 #4a3a35;padding:14px 16px;margin-bottom:18px;overflow-x:auto}
.card.alert{background:#fff0ee}
.kpis{display:flex;gap:10px;flex-wrap:wrap}
.kpi{border:2.5px solid #4a3a35;border-radius:12px;box-shadow:3px 3px 0 #4a3a35;padding:6px 12px;min-width:105px;font-size:13px}
.kpi b{display:block;font-size:21px}
.k1{background:#ffe197}.k2{background:#9ad9c4}.k3{background:#f08a7e;color:#fff}.k4{background:#b9a7e0}.k5{background:#9ccbea}
table{border-collapse:collapse;font-size:13px}
th,td{border:1.5px solid #4a3a35;padding:4px 8px;text-align:right;white-space:nowrap}
th{background:#ffe197} td.txt{text-align:left;white-space:normal;max-width:560px}
tr.total td{font-weight:bold;background:#fff3d6}
.bar{display:inline-block;height:12px;background:#f08a7e;border:1.5px solid #4a3a35;border-radius:6px;vertical-align:middle}
.note{font-size:12px;color:#8a7a75}
nav a{display:inline-block;margin:0 6px 6px 0;padding:3px 10px;border:2px solid #4a3a35;border-radius:10px;background:#9ccbea;color:#4a3a35;text-decoration:none;font-size:13px}
</style></head><body>
<h1>(・ω・) ログ統計レポート</h1>
<div class="note">作成 $(Get-Date -Format 'yyyy/MM/dd HH:mm:ss')</div><br>
<nav><a href="#warn">しきい値</a><a href="#cmp">比較</a><a href="#dev">装置×文言</a><a href="#date">日付</a><a href="#hour">時間帯</a><a href="#span">発生期間</a><a href="#unk">未登録</a><a href="#set">設定</a></nav>
<div class="card"><h2>サマリ</h2><div class="kpis">
<div class="kpi k1">ファイル<b>$($ctx.Files.Count)</b></div>
<div class="kpi k2">読んだ行<b>$($ctx.LineCount)</b></div>
<div class="kpi k3">発生(数えた)<b>$hit</b></div>
<div class="kpi k4">連続でまとめた<b>$($R.Merged)</b></div>
<div class="kpi k4">重複で除外<b>$($ctx.Dup)</b></div>
<div class="kpi k5">除外文言<b>$($ctx.Excluded)</b></div>
<div class="kpi k5">期間外<b>$($R.OutOfPeriod)</b></div>
<div class="kpi k3">未登録<b>$(@($R.Unknown).Count)</b></div>
<div class="kpi k1">新規 / 増加<b>$newCnt / $upCnt</b></div>
<div class="kpi k3">しきい値超え<b>$warnCnt</b></div>
</div></div>
"@)
    $alertCls = if ($warnCnt) { 'card alert' } else { 'card' }
    [void]$sb.Append("<div class=`"$alertCls`" id=`"warn`"><h2>しきい値超え(1日 $($o.Threshold) 件より多い)</h2>")
    if ($o.Threshold -gt 0) { [void]$sb.Append((ConvertTo-HtmlTable $R.Warn '')) } else { [void]$sb.Append('<div class="note">しきい値は設定されていません</div>') }
    [void]$sb.Append('</div>')

    [void]$sb.Append('<div class="card" id="cmp"><h2>前の期間との比較(新規・増加が上)</h2>')
    if ($o.CompareDays -gt 0) {
        [void]$sb.Append("<div class=`"note`">$(ConvertTo-HtmlText $R.CompareRange)</div>")
        [void]$sb.Append((ConvertTo-HtmlTable @($R.Compare | Select-Object -First 50) ''))
    } else { [void]$sb.Append('<div class="note">比較は設定されていません</div>') }
    [void]$sb.Append('</div>')

    [void]$sb.Append('<div class="card" id="dev"><h2>装置 × 文言</h2>')
    [void]$sb.Append((ConvertTo-HtmlTable $pDev '装置' -heat -max (Get-PivotMax $pDev '装置' $labels)))
    [void]$sb.Append('</div>')

    $dmax = 1; foreach ($r in $pDate) { if ($r.'日付' -ne '合計' -and $r.'合計' -gt $dmax) { $dmax = $r.'合計' } }
    [void]$sb.Append('<div class="card" id="date"><h2>日付ごとの件数</h2><table><tr><th>日付</th><th>件数</th><th style="width:320px"></th></tr>')
    foreach ($r in $pDate) {
        if ($r.'日付' -eq '合計') { continue }
        $w = [int](300 * $r.'合計' / $dmax)
        [void]$sb.Append("<tr><td class=`"txt`">$(ConvertTo-HtmlText $r.'日付')</td><td>$($r.'合計')</td><td class=`"txt`"><span class=`"bar`" style=`"width:${w}px`"></span></td></tr>")
    }
    [void]$sb.Append('</table><div class="note">文言ごとの内訳は 日付別.csv</div></div>')

    [void]$sb.Append("<div class=`"card`" id=`"hour`"><h2>時間帯(日勤 $($o.DayStart):00〜$($o.DayEnd):00)</h2>")
    [void]$sb.Append((ConvertTo-HtmlTable $pShift '勤務帯'))
    [void]$sb.Append('<br>')
    [void]$sb.Append((ConvertTo-HtmlTable $pHour '時' -heat -max (Get-PivotMax $pHour '時' $labels)))
    [void]$sb.Append('<div class="note">時刻が取れた行だけ数えています</div></div>')

    [void]$sb.Append('<div class="card" id="span"><h2>発生期間(装置 × 文言)</h2>')
    [void]$sb.Append((ConvertTo-HtmlTable $R.Span ''))
    [void]$sb.Append('</div>')

    [void]$sb.Append('<div class="card" id="unk"><h2>未登録(登録した文言に当たらないエラー・警告)上位30</h2>')
    if (@($R.UnknownGroups).Count) {
        [void]$sb.Append((ConvertTo-HtmlTable @($R.UnknownGroups | Select-Object -First 30 '件数', 'まとめた内容', '装置') ''))
        [void]$sb.Append('<div class="note">よく出るものは文言ファイルに登録してください。問題ないものは「除外|文言」で外せます</div>')
    } else { [void]$sb.Append('<div>ありません (・ω・)b</div>') }
    [void]$sb.Append('</div>')

    [void]$sb.Append('<div class="card" id="set"><h2>この集計の設定</h2><table>')
    foreach ($s in $settingLines) {
        $p = ([string]$s).Split([char[]]'=', 2)
        $val = if ($p.Count -gt 1) { $p[1] } else { '' }
        [void]$sb.Append("<tr><th>$(ConvertTo-HtmlText $p[0])</th><td class=`"txt`">$(ConvertTo-HtmlText $val)</td></tr>")
    }
    [void]$sb.Append('</table></div></body></html>')

    $html = Join-Path $outDir 'レポート.html'
    [IO.File]::WriteAllText($html, $sb.ToString(), (New-Object Text.UTF8Encoding($true)))
    return $html
}
