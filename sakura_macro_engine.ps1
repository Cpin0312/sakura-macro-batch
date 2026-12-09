# ============================================================
#  サクラエディタ .mac 互換レイヤー(PowerShell 版)
#  .mac(キーマクロ)を読み込み、サクラを起動せずに
#  PowerShell 上の「仮想エディタ」で同じ操作を実行する
# ============================================================
#  使い方:
#    $cmds = Read-SakuraMacro 'C:\macro\extract.mac'
#    $res  = Invoke-SakuraMacro $cmds $text   # → 実行後の本文
#    $res.Text / $res.Unsupported(未対応コマンド名の一覧)
# ------------------------------------------------------------
#  対応コマンド(S_ は有っても無くても可):
#   移動  : GoFileTop GoFileEnd GoLineTop GoLineEnd Up Down Left Right Jump
#           (各 _Sel 付きも可) BeginSelect SelectAll
#   検索  : SearchNext SearchPrev Replace ReplaceAll
#   編集  : InsText Char Delete DeleteBack DeleteLine
#           LineCutToEnd LineDeleteToEnd LineDeleteToStart
#           Cut Copy Paste
#   無視  : FileSave FileSaveAs FileClose ExitAll WinClose など
#  検索オプション(ビット): 1=単語 2=大文字小文字区別 4=正規表現
#           0x20=末尾で先頭から再検索 0x400=選択範囲内(ReplaceAll)
# ============================================================

$script:IgnoreCmds = @('FileSave','FileSaveAs','FileClose','ExitAll','WinClose',
    'FileCloseOpen','SetDrawSwitch','ReDraw','MessageBox','InfoMsg','OkCancelBox','YesNoBox')

# ---------- パーサー ----------
function Split-MacroArgs([string]$s) {
    $list = New-Object System.Collections.ArrayList
    $i = 0; $n = $s.Length
    while ($i -lt $n) {
        $ch = $s[$i]
        if ($ch -eq "'" -or $ch -eq '"') {
            $q = $ch; $i++; $sb = New-Object Text.StringBuilder
            while ($i -lt $n -and $s[$i] -ne $q) {
                if ($s[$i] -eq '\' -and $i + 1 -lt $n) {
                    $i++
                    # \\ \' \" は1文字に、それ以外(\d \n など)は正規表現のためにそのまま残す
                    $e = [string]$s[$i]
                    if ($e -eq '\' -or $e -eq "'" -or $e -eq '"') { [void]$sb.Append($e) } else { [void]$sb.Append('\' + $e) }
                } else { [void]$sb.Append($s[$i]) }
                $i++
            }
            $i++; [void]$list.Add($sb.ToString())
        } elseif ($ch -match '[0-9\-]') {
            $st = $i; while ($i -lt $n -and $s[$i] -match '[0-9a-fA-Fx\-]') { $i++ }
            $tok = $s.Substring($st, $i - $st)
            if ($tok -match '^0x') { [void]$list.Add([Convert]::ToInt32($tok.Substring(2), 16)) } else { [void]$list.Add([int]$tok) }
        } else { $i++ }   # カンマ・空白など
    }
    return ,$list.ToArray()
}

function Read-SakuraMacro([string]$path) {
    # UTF-8 として正しく読めなければ Shift_JIS で読む
    try { $raw = [IO.File]::ReadAllText($path, (New-Object Text.UTF8Encoding($false, $true))) }
    catch { $raw = [IO.File]::ReadAllText($path, [Text.Encoding]::GetEncoding(932)) }
    $cmds = New-Object System.Collections.ArrayList
    foreach ($line in ($raw -split "`r?`n")) {
        $l = $line.Trim()
        if ($l -eq '' -or $l.StartsWith('//')) { continue }
        if ($l -match '^(?:S_)?(\w+)\s*\((.*)\)\s*;?\s*(//.*)?$') {
            [void]$cmds.Add([pscustomobject]@{ Name = $Matches[1]; Args = (Split-MacroArgs $Matches[2]); Src = $l })
        }
    }
    return ,$cmds.ToArray()
}

# ---------- 仮想エディタ ----------
function Invoke-SakuraMacro($cmds, [string]$text) {
    $E = @{ T = ($text -replace "`r`n", "`n"); C = 0; A = $null; SelMode = $false; Clip = '' }
    $unsupported = New-Object System.Collections.Generic.HashSet[string]

    $lineStart = { param($i) if ($i -le 0) { 0 } else { $E.T.LastIndexOf("`n", $i - 1) + 1 } }
    $lineEnd   = { param($i) $p = $E.T.IndexOf("`n", $i); if ($p -lt 0) { $E.T.Length } else { $p } }
    $hasSel    = { $null -ne $E.A -and $E.A -ne $E.C }
    $selRange  = { @([Math]::Min($E.A, $E.C), [Math]::Max($E.A, $E.C)) }
    $moveTo    = { param($pos, $sel)
        $pos = [Math]::Max(0, [Math]::Min($pos, $E.T.Length))
        if ($sel -or $E.SelMode) { if ($null -eq $E.A) { $E.A = $E.C } } else { $E.A = $null }
        $E.C = $pos }
    $delSel    = { $r = & $selRange; $E.T = $E.T.Remove($r[0], $r[1] - $r[0]); $E.C = $r[0]; $E.A = $null; $E.SelMode = $false }
    $insert    = { param($s) if (& $hasSel) { & $delSel }; $E.T = $E.T.Insert($E.C, $s); $E.C += $s.Length; $E.A = $null }
    $makeRe    = { param($pat, $opt)
        $o = [Text.RegularExpressions.RegexOptions]::Multiline
        if (-not ($opt -band 2)) { $o = $o -bor [Text.RegularExpressions.RegexOptions]::IgnoreCase }
        if (-not ($opt -band 4)) { $pat = [regex]::Escape($pat) }
        if ($opt -band 1) { $pat = "\b(?:$pat)\b" }
        New-Object Text.RegularExpressions.Regex($pat, $o) }
    $makeRep   = { param($rep, $opt) if ($opt -band 4) { $rep -replace '\\(\d)', '$$$1' } else { $rep.Replace('$', '$$') } }
    $searchNext = { param($pat, $opt)
        $re = & $makeRe $pat $opt
        $from = if (& $hasSel) { (& $selRange)[1] } else { $E.C }
        $m = $re.Match($E.T, [Math]::Min($from, $E.T.Length))
        if (-not $m.Success -and ($opt -band 0x20)) { $m = $re.Match($E.T, 0) }
        if ($m.Success) { $E.A = $m.Index; $E.C = $m.Index + $m.Length; return $true }
        return $false }
    $searchPrev = { param($pat, $opt)
        $re = & $makeRe $pat $opt
        $to = if (& $hasSel) { (& $selRange)[0] } else { $E.C }
        $last = $null
        foreach ($m in $re.Matches($E.T)) { if ($m.Index + $m.Length -le $to -and $m.Index -lt $to) { $last = $m } }
        if ($last) { $E.A = $last.Index; $E.C = $last.Index + $last.Length; return $true }
        return $false }

    foreach ($c in $cmds) {
        $name = $c.Name; $a = $c.Args
        $sel = $name.EndsWith('_Sel'); if ($sel) { $name = $name.Substring(0, $name.Length - 4) }
        switch ($name) {
            'GoFileTop' { & $moveTo 0 $sel }
            'GoFileEnd' { & $moveTo $E.T.Length $sel }
            'GoLineTop' { & $moveTo (& $lineStart $E.C) $sel }
            'GoLineEnd' { & $moveTo (& $lineEnd $E.C) $sel }
            'Left'      { & $moveTo ($E.C - 1) $sel }
            'Right'     { & $moveTo ($E.C + 1) $sel }
            'Up' {
                $ls = & $lineStart $E.C; $col = $E.C - $ls
                if ($ls -gt 0) { $ps = & $lineStart ($ls - 1); & $moveTo ([Math]::Min($ps + $col, $ls - 1)) $sel } }
            'Down' {
                $ls = & $lineStart $E.C; $col = $E.C - $ls; $le = & $lineEnd $E.C
                if ($le -lt $E.T.Length) { $ns = $le + 1; & $moveTo ([Math]::Min($ns + $col, (& $lineEnd $ns))) $sel } }
            'Jump' {
                $target = [int]$a[0]; $pos = 0
                for ($k = 1; $k -lt $target; $k++) { $p = $E.T.IndexOf("`n", $pos); if ($p -lt 0) { break }; $pos = $p + 1 }
                & $moveTo $pos $false }
            'BeginSelect' { $E.SelMode = -not $E.SelMode; if ($E.SelMode) { $E.A = $E.C } }
            'SelectAll'   { $E.A = 0; $E.C = $E.T.Length }
            'SearchNext'  { [void](& $searchNext $a[0] ([int]$a[1])) }
            'SearchPrev'  { [void](& $searchPrev $a[0] ([int]$a[1])) }
            'Replace' {
                $opt = [int]$a[2]
                if (& $hasSel) {
                    $r = & $selRange; $cur = $E.T.Substring($r[0], $r[1] - $r[0])
                    $re = & $makeRe $a[0] $opt
                    $mm = $re.Match($cur)
                    if ($mm.Success -and $mm.Length -eq $cur.Length) { & $insert ($re.Replace($cur, (& $makeRep $a[1] $opt), 1)) }
                }
                [void](& $searchNext $a[0] $opt) }
            'ReplaceAll' {
                $opt = [int]$a[2]; $re = & $makeRe $a[0] $opt; $rep = & $makeRep $a[1] $opt
                if (($opt -band 0x400) -and (& $hasSel)) {
                    $r = & $selRange; $part = $re.Replace($E.T.Substring($r[0], $r[1] - $r[0]), $rep)
                    $E.T = $E.T.Substring(0, $r[0]) + $part + $E.T.Substring($r[1]); $E.C = $r[0]; $E.A = $null
                } else { $E.T = $re.Replace($E.T, $rep); $E.C = 0; $E.A = $null } }
            'InsText' { & $insert ([string]$a[0]) }
            'Char' {
                $code = [int]$a[0]
                if ($code -eq 13 -or $code -eq 10) { & $insert "`n" }
                elseif ($code -eq 8) { if (& $hasSel) { & $delSel } elseif ($E.C -gt 0) { $E.T = $E.T.Remove($E.C - 1, 1); $E.C-- } }
                else { & $insert ([string][char]$code) } }
            'Delete'     { if (& $hasSel) { & $delSel } elseif ($E.C -lt $E.T.Length) { $E.T = $E.T.Remove($E.C, 1) } }
            'DeleteBack' { if (& $hasSel) { & $delSel } elseif ($E.C -gt 0) { $E.T = $E.T.Remove($E.C - 1, 1); $E.C-- } }
            'DeleteLine' {
                $ls = & $lineStart $E.C; $le = & $lineEnd $E.C
                $len = if ($le -lt $E.T.Length) { $le - $ls + 1 } elseif ($ls -gt 0) { $ls--; $le - $ls } else { $le - $ls }
                $E.T = $E.T.Remove($ls, $len); $E.C = [Math]::Min($ls, $E.T.Length); $E.A = $null }
            'LineCutToEnd'      { $le = & $lineEnd $E.C; $E.Clip = $E.T.Substring($E.C, $le - $E.C); $E.T = $E.T.Remove($E.C, $le - $E.C) }
            'LineDeleteToEnd'   { $le = & $lineEnd $E.C; $E.T = $E.T.Remove($E.C, $le - $E.C) }
            'LineDeleteToStart' { $ls = & $lineStart $E.C; $E.T = $E.T.Remove($ls, $E.C - $ls); $E.C = $ls }
            'Copy'  { if (& $hasSel) { $r = & $selRange; $E.Clip = $E.T.Substring($r[0], $r[1] - $r[0]) } }
            'Cut'   { if (& $hasSel) { $r = & $selRange; $E.Clip = $E.T.Substring($r[0], $r[1] - $r[0]); & $delSel } }
            'Paste' { & $insert $E.Clip }
            default { if ($script:IgnoreCmds -notcontains $name) { [void]$unsupported.Add($c.Name) } }
        }
    }
    return [pscustomobject]@{ Text = ($E.T -replace "`n", "`r`n"); Unsupported = @($unsupported) }
}
