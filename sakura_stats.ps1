# ============================================================
#  統計レイヤー
#  マクロで1件1行にしたログを受け取り、次を作る
#   - 装置別.csv      … 行=装置、列=文言(分類:文言)、合計付き
#   - 日付別.csv      … 行=日付(日 or 月)、列=文言、合計付き
#   - 明細_集計用.csv … 日付,装置,分類,文言,件数(Excel のピボット用)
#   - 該当行.csv      … 当たった行の一覧(日付,装置,分類,文言,ファイル,行)
#   - 未登録.csv      … キーワードを含むのに、どの文言にも当たらない行
#   - 未登録_まとめ.csv … 未登録行を数字を # に置き換えてまとめた件数
#   - レポート.html   … 上の内容を1枚で見るページ
#  同じ「装置+行」は1回だけ数える(二重カウント防止)
# ============================================================

# ---------- 文言ファイル ----------
# 1行に1つ。「分類|文言」 分類を省くと「その他」。# で始まる行はコメント
function Read-PhraseFile([string]$path) {
    $list = New-Object System.Collections.ArrayList
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return ,$list.ToArray() }
    $seen = @{}
    foreach ($raw in [IO.File]::ReadAllLines($path, [Text.Encoding]::UTF8)) {
        $l = $raw.Trim()
        if ($l -eq '' -or $l.StartsWith('#')) { continue }
        $p = $l.IndexOf('|')
        if ($p -ge 0) { $cat = $l.Substring(0, $p).Trim(); $text = $l.Substring($p + 1).Trim() }
        else { $cat = 'その他'; $text = $l }
        if ($text -eq '') { continue }
        if (-not $cat) { $cat = 'その他' }
        $label = "${cat}:${text}"
        if ($seen.ContainsKey($label)) { continue }
        $seen[$label] = 1
        [void]$list.Add([pscustomobject]@{ Cat = $cat; Text = $text; Label = $label })
    }
    return ,$list.ToArray()
}

# ---------- 集計の入れ物 ----------
# $opt: Root, Phrases, UnknownKeys(配列), DateRegex, DateUnit('日'|'月'),
#       DeviceMode('leaf'|'level'|'regex'), DeviceParam
function New-StatsContext($opt) {
    $dateRe = $null
    if ($opt.DateRegex) { try { $dateRe = New-Object Text.RegularExpressions.Regex($opt.DateRegex) } catch { $dateRe = $null } }
    $devRe = $null
    if ($opt.DeviceMode -eq 'regex' -and $opt.DeviceParam) {
        try { $devRe = New-Object Text.RegularExpressions.Regex($opt.DeviceParam) } catch { $devRe = $null }
    }
    return @{
        Opt        = $opt
        DateRe     = $dateRe
        DevRe      = $devRe
        Seen       = New-Object 'System.Collections.Generic.HashSet[string]'
        Files      = New-Object 'System.Collections.Generic.HashSet[string]'
        LineCount  = 0      # 読んだ行数(空行を除く)
        Dup        = 0      # 重複として除いた行数
        Hits       = New-Object System.Collections.ArrayList   # 該当行
        Unknown    = New-Object System.Collections.ArrayList   # 未登録行
        # 件数: キー "日付`t装置`t文言ラベル" → 件数
        Counts     = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        Devices    = New-Object 'System.Collections.Generic.SortedSet[string]'
        Dates      = New-Object 'System.Collections.Generic.SortedSet[string]'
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
        default {   # leaf: ファイルが入っている最後の子フォルダの名前
            return [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($sourcePath))
        }
    }
}

function Get-StatsDate($ctx, [string]$line) {
    if (-not $ctx.DateRe) { return '(日付なし)' }
    $m = $ctx.DateRe.Match($line)
    if (-not $m.Success) { return '(日付なし)' }
    $s = if ($m.Groups.Count -gt 1 -and $m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Value }
    $s = $s.Trim() -replace '[/\.]', '-'
    $d = [datetime]::MinValue
    $ok = [datetime]::TryParseExact($s, @('yyyy-M-d', 'yyyy-MM-dd', 'yyyyMMdd', 'yyyy-M-d H:m:s', 'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-ddTHH:mm:ss'),
            [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d)
    if (-not $ok) { $ok = [datetime]::TryParse($s, [ref]$d) }
    if (-not $ok) { return $s }
    if ($ctx.Opt.DateUnit -eq '月') { return $d.ToString('yyyy-MM') }
    return $d.ToString('yyyy-MM-dd')
}

# ---------- 1ファイル分の行を取り込む ----------
function Add-StatsLines($ctx, [string]$sourcePath, [string[]]$lines) {
    [void]$ctx.Files.Add($sourcePath)
    $phrases = $ctx.Opt.Phrases
    $ukeys = $ctx.Opt.UnknownKeys
    foreach ($raw in $lines) {
        $line = $raw.Trim()
        if ($line -eq '') { continue }
        $ctx.LineCount++
        $dev = Get-StatsDevice $ctx $sourcePath $line
        if (-not $ctx.Seen.Add($dev + [char]1 + $line)) { $ctx.Dup++; continue }   # 二重カウント防止
        $date = $null
        $hit = $false
        foreach ($p in $phrases) {
            if ($line.IndexOf($p.Text, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                if (-not $date) { $date = Get-StatsDate $ctx $line }
                $hit = $true
                $key = "$date`t$dev`t$($p.Label)"
                if ($ctx.Counts.ContainsKey($key)) { $ctx.Counts[$key]++ } else { $ctx.Counts[$key] = 1 }
                [void]$ctx.Devices.Add($dev); [void]$ctx.Dates.Add($date)
                [void]$ctx.Hits.Add([pscustomobject][ordered]@{ '日付' = $date; '装置' = $dev; '分類' = $p.Cat; '文言' = $p.Text; 'ファイル' = $sourcePath; '行' = $line })
            }
        }
        if (-not $hit -and $ukeys) {
            foreach ($k in $ukeys) {
                if ($line.IndexOf($k, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                    if (-not $date) { $date = Get-StatsDate $ctx $line }
                    [void]$ctx.Unknown.Add([pscustomobject][ordered]@{ '日付' = $date; '装置' = $dev; 'キーワード' = $k; 'ファイル' = $sourcePath; '行' = $line })
                    break
                }
            }
        }
    }
}

# 出力ファイル(##### 元ファイル の見出し付き)を読み込む
function Add-StatsOutputFile($ctx, [string]$path, $enc) {
    $cur = $path
    $buf = New-Object System.Collections.Generic.List[string]
    foreach ($l in [IO.File]::ReadAllLines($path, $enc)) {
        if ($l.StartsWith('##### ')) {
            if ($buf.Count) { Add-StatsLines $ctx $cur $buf.ToArray(); $buf.Clear() }
            $cur = $l.Substring(6).Trim()
        } else { $buf.Add($l) }
    }
    if ($buf.Count) { Add-StatsLines $ctx $cur $buf.ToArray() }
}

# ---------- 書き出し ----------
function New-PivotTable($ctx, [string]$rowName, $rowKeys, [string]$by) {
    # $by = 'dev' or 'date'
    $labels = @($ctx.Opt.Phrases | ForEach-Object { $_.Label })
    # 先に (行キー,文言) ごとに集計
    $agg = @{}
    foreach ($kv in $ctx.Counts.GetEnumerator()) {
        $p = $kv.Key.Split("`t")
        $rk = if ($by -eq 'dev') { $p[1] } else { $p[0] }
        $k = "$rk`t$($p[2])"
        if ($agg.ContainsKey($k)) { $agg[$k] += $kv.Value } else { $agg[$k] = $kv.Value }
    }
    $rows = New-Object System.Collections.ArrayList
    $colTotal = @{}
    foreach ($rk in $rowKeys) {
        $row = [ordered]@{ $rowName = $rk }
        $t = 0
        foreach ($lb in $labels) {
            $v = 0; if ($agg.ContainsKey("$rk`t$lb")) { $v = $agg["$rk`t$lb"] }
            $row[$lb] = $v; $t += $v
            $colTotal[$lb] = [int]$colTotal[$lb] + $v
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

function ConvertTo-HtmlText([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }

function Export-Stats($ctx, [string]$outDir) {
    if (-not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir) }
    $labels = @($ctx.Opt.Phrases | ForEach-Object { $_.Label })
    $devs  = @($ctx.Devices)
    $dates = @($ctx.Dates)

    $byDev  = New-PivotTable $ctx '装置' $devs 'dev'
    $byDate = New-PivotTable $ctx '日付' $dates 'date'
    $byDev  | Export-Csv -LiteralPath (Join-Path $outDir '装置別.csv') -NoTypeInformation -Encoding UTF8
    $byDate | Export-Csv -LiteralPath (Join-Path $outDir '日付別.csv') -NoTypeInformation -Encoding UTF8

    # ピボット用の明細(縦長)
    $detail = New-Object System.Collections.ArrayList
    $catOf = @{}; foreach ($p in $ctx.Opt.Phrases) { $catOf[$p.Label] = $p }
    foreach ($kv in $ctx.Counts.GetEnumerator()) {
        $p = $kv.Key.Split("`t"); $ph = $catOf[$p[2]]
        [void]$detail.Add([pscustomobject][ordered]@{ '日付' = $p[0]; '装置' = $p[1]; '分類' = $ph.Cat; '文言' = $ph.Text; '件数' = $kv.Value })
    }
    $detail | Sort-Object '日付', '装置', '分類', '文言' |
        Export-Csv -LiteralPath (Join-Path $outDir '明細_集計用.csv') -NoTypeInformation -Encoding UTF8

    if ($ctx.Hits.Count) { $ctx.Hits | Export-Csv -LiteralPath (Join-Path $outDir '該当行.csv') -NoTypeInformation -Encoding UTF8 }

    # 未登録:そのまま + 数字を # にしてまとめたもの
    $ugroups = @()
    if ($ctx.Unknown.Count) {
        $ctx.Unknown | Export-Csv -LiteralPath (Join-Path $outDir '未登録.csv') -NoTypeInformation -Encoding UTF8
        $g = @{}
        foreach ($u in $ctx.Unknown) {
            $msg = $u.'行'
            if ($ctx.DateRe) { $msg = $ctx.DateRe.Replace($msg, '', 1) }
            $msg = ($msg -replace '\d+', '#').Trim()
            if ($msg.Length -gt 200) { $msg = $msg.Substring(0, 200) }
            if (-not $g.ContainsKey($msg)) { $g[$msg] = @{ N = 0; Devs = New-Object 'System.Collections.Generic.SortedSet[string]'; Ex = $u.'行' } }
            $g[$msg].N++; [void]$g[$msg].Devs.Add($u.'装置')
        }
        $ugroups = @($g.GetEnumerator() | Sort-Object { $_.Value.N } -Descending | ForEach-Object {
            [pscustomobject][ordered]@{ '件数' = $_.Value.N; 'まとめた内容' = $_.Key; '装置' = (@($_.Value.Devs) -join ' / '); '例' = $_.Value.Ex } })
        $ugroups | Export-Csv -LiteralPath (Join-Path $outDir '未登録_まとめ.csv') -NoTypeInformation -Encoding UTF8
    }

    # ---------- HTML レポート(ゆる妖精) ----------
    $hitTotal = 0; foreach ($v in $ctx.Counts.Values) { $hitTotal += $v }
    $max = 1
    foreach ($r in $byDev) { if ($r.'装置' -ne '合計') { foreach ($lb in $labels) { if ($r.$lb -gt $max) { $max = $r.$lb } } } }

    $sb = New-Object Text.StringBuilder
    [void]$sb.Append(@"
<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><title>ログ統計レポート</title>
<style>
body{font-family:"Meiryo UI",sans-serif;background:#fdf6ec;color:#4a3a35;margin:20px}
h1{font-size:22px} h2{font-size:17px;margin:0 0 10px}
.card{background:#fff;border:2.5px solid #4a3a35;border-radius:14px;box-shadow:4px 4px 0 #4a3a35;padding:14px 16px;margin-bottom:18px;overflow-x:auto}
.kpis{display:flex;gap:12px;flex-wrap:wrap}
.kpi{border:2.5px solid #4a3a35;border-radius:12px;box-shadow:3px 3px 0 #4a3a35;padding:8px 14px;min-width:120px}
.kpi b{display:block;font-size:22px}
.k1{background:#ffe197}.k2{background:#9ad9c4}.k3{background:#f08a7e;color:#fff}.k4{background:#b9a7e0}.k5{background:#9ccbea}
table{border-collapse:collapse;font-size:13px}
th,td{border:1.5px solid #4a3a35;padding:4px 8px;text-align:right;white-space:nowrap}
th{background:#ffe197} td:first-child,th:first-child{text-align:left}
tr.total td{font-weight:bold;background:#fff3d6}
.bar{display:inline-block;height:12px;background:#f08a7e;border:1.5px solid #4a3a35;border-radius:6px;vertical-align:middle}
.note{font-size:12px;color:#8a7a75}
td.msg{text-align:left;white-space:normal;max-width:600px}
</style></head><body>
<h1>(・ω・) ログ統計レポート</h1>
<div class="note">作成: $(Get-Date -Format 'yyyy/MM/dd HH:mm:ss')</div>
<div class="card"><h2>サマリ</h2><div class="kpis">
<div class="kpi k1">ファイル<b>$($ctx.Files.Count)</b></div>
<div class="kpi k2">読んだ行<b>$($ctx.LineCount)</b></div>
<div class="kpi k3">該当件数<b>$hitTotal</b></div>
<div class="kpi k4">重複で除外<b>$($ctx.Dup)</b></div>
<div class="kpi k5">未登録<b>$($ctx.Unknown.Count)</b></div>
</div></div>
"@)

    # 装置×文言(濃さで多さを表す)
    [void]$sb.Append('<div class="card"><h2>装置 × 文言</h2><table><tr><th>装置</th>')
    foreach ($lb in $labels) { [void]$sb.Append("<th>$(ConvertTo-HtmlText $lb)</th>") }
    [void]$sb.Append('<th>合計</th></tr>')
    foreach ($r in $byDev) {
        $isTot = $r.'装置' -eq '合計'
        [void]$sb.Append($(if ($isTot) { '<tr class="total">' } else { '<tr>' }))
        [void]$sb.Append("<td>$(ConvertTo-HtmlText $r.'装置')</td>")
        foreach ($lb in $labels) {
            $v = [int]$r.$lb
            if (-not $isTot -and $v -gt 0) {
                $a = [Math]::Round(0.15 + 0.75 * $v / $max, 2)
                [void]$sb.Append("<td style=`"background:rgba(240,138,126,$a)`">$v</td>")
            } else { [void]$sb.Append("<td>$v</td>") }
        }
        [void]$sb.Append("<td><b>$($r.'合計')</b></td></tr>")
    }
    [void]$sb.Append('</table></div>')

    # 日付の推移(棒)
    $dmax = 1; foreach ($r in $byDate) { if ($r.'日付' -ne '合計' -and $r.'合計' -gt $dmax) { $dmax = $r.'合計' } }
    [void]$sb.Append('<div class="card"><h2>日付ごとの件数</h2><table><tr><th>日付</th><th>件数</th><th style="width:320px"></th></tr>')
    foreach ($r in $byDate) {
        if ($r.'日付' -eq '合計') { continue }
        $w = [int](300 * $r.'合計' / $dmax)
        [void]$sb.Append("<tr><td>$(ConvertTo-HtmlText $r.'日付')</td><td>$($r.'合計')</td><td style=`"text-align:left`"><span class=`"bar`" style=`"width:${w}px`"></span></td></tr>")
    }
    [void]$sb.Append('</table><div class="note">文言ごとの内訳は 日付別.csv にあります</div></div>')

    # 未登録
    [void]$sb.Append('<div class="card"><h2>未登録(登録した文言に当たらないエラー・警告)上位30</h2>')
    if ($ugroups.Count) {
        [void]$sb.Append('<table><tr><th>件数</th><th>まとめた内容(数字は #)</th><th>装置</th></tr>')
        foreach ($u in ($ugroups | Select-Object -First 30)) {
            [void]$sb.Append("<tr><td>$($u.'件数')</td><td class=`"msg`">$(ConvertTo-HtmlText $u.'まとめた内容')</td><td class=`"msg`">$(ConvertTo-HtmlText $u.'装置')</td></tr>")
        }
        [void]$sb.Append('</table><div class="note">全件は 未登録.csv / 未登録_まとめ.csv にあります。よく出るものは文言ファイルに追加してください</div>')
    } else { [void]$sb.Append('<div>ありません (・ω・)b</div>') }
    [void]$sb.Append('</div></body></html>')

    $html = Join-Path $outDir 'レポート.html'
    [IO.File]::WriteAllText($html, $sb.ToString(), (New-Object Text.UTF8Encoding($true)))
    return $html
}
