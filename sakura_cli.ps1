# ============================================================
#  画面なしで実行する版(タスクスケジューラ用)
#  例) powershell -NoProfile -ExecutionPolicy Bypass -File sakura_cli.ps1 -Profile 既定
#      powershell ... -File sakura_cli.ps1 -Profile 既定 -StatsOnly -Files "C:\out\a.txt","C:\out\b.txt"
#  終了コード: 0=成功 / 1=設定や実行の誤り / 2=失敗したファイルあり / 3=しきい値超えあり
# ============================================================
param(
    [Alias('Profile')][string]$ProfileName = '',
    [switch]$StatsOnly,
    [string[]]$Files = @()
)
. (Join-Path $PSScriptRoot 'sakura_core.ps1')
# -File で呼ぶと配列が「a,b」の1つの文字列で届くので分ける
$Files = @($Files | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim().Trim('"') } | Where-Object { $_ })

Import-OldSettings
if (-not $ProfileName) { $ProfileName = Get-LastProfile }
if ((Get-ProfileNames) -notcontains $ProfileName) {
    Write-Host "設定「$ProfileName」が見つかりません。画面で設定を保存してから使ってください。"
    Write-Host "ある設定: $((Get-ProfileNames) -join ', ')"
    exit 1
}
$S = Read-Profile $ProfileName
$cb = @{ Log = { param($m) Write-Host $m } }

try {
    if ($StatsOnly) {
        if ($Files.Count -eq 0) { Write-Host '-Files で出力ファイルを指定してください'; exit 1 }
        $r = Invoke-StatsOnly $S @($Files | ForEach-Object { Resolve-AppPath $_ }) $cb
        $ng = 0
    } else {
        $r = Invoke-MacroRun $S @($S.checked) $cb
        $ng = $r.Ng
    }
} catch {
    Write-RunLog $cb "エラー: $($_.Exception.Message)"
    exit 1
}

if ($ng -gt 0) { exit 2 }
if ($r.StatsDir -and (Test-Path -LiteralPath (Join-Path $r.StatsDir 'しきい値超え.csv'))) { exit 3 }
exit 0
