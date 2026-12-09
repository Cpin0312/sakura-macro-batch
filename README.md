# サクラマクロ一括実行 (bat + PowerShell)

Windows で `sakura_batch.bat` をダブルクリックすると画面が開きます。
フォルダ配下の「最後の子フォルダ」を一覧にし、チェックしたフォルダ内の対象ファイルに
サクラエディタの .mac マクロを1件ずつ実行して、結果を1つの出力ファイルにまとめます。

## ファイル
- `sakura_batch.bat` … 起動用(PowerShell を実行ポリシー Bypass で呼ぶ)
- `sakura_batch.ps1` … 本体(WinForms の画面)
- `sakura_macro_engine.ps1` … .mac 互換レイヤー(サクラを起動せず、PowerShell 上でマクロを実行)

3つは同じフォルダに置いてください。

## 設定
- フォルダのパス
- サクラエディタのマクロパス(.mac)
- ファイル絞込み(例: `*.log;*.txt`)
- 統計ワード(例: `ERROR;WARN;Timeout`)
- 出力ファイルの絶対パス
- 文字コード(Shift_JIS / UTF-8)

## 動き
1. 「① 実行」… サブフォルダを持たないフォルダを**フォルダ名ごとにまとめて**一覧表示
   (例: `aaa/bbb/ccc` `aaa/bbb/sss` `ddd/ccc` `ddd/sss` → `ccc` と `sss` の2つ。`ccc` をチェックすると両方の `ccc` が対象)
2. 「② 実行」… チェックしたフォルダを順に回り、絞込みに合うファイルごとに
   - ファイルを読み込み(**元ファイルは編集しません**)
   - 互換レイヤーでマクロを実行(サクラエディタは起動しません)
   - 結果を `##### 元ファイルのパス` の見出し付きで出力ファイルに追記
3. 統計ワード(`;` 区切りで複数)を入れると、出力結果の中の出現回数をファイルごとに数え、
   1つの表 `出力名_日時_統計.csv`(行=ファイル、列=ワード、最後に合計行)を作ります
4. 「③ 統計」… 出力ファイルを**複数選んで**、統計ワードの出現回数を1つの表
   `統計_まとめ_日時.csv`(行=出力ファイル、列=ワード、最後に合計行)にまとめます
5. 出力ファイルは毎回 `名前_日時.拡張子` で新しく作ります(既存ファイルは上書きしません)

## 対応しているマクロ命令
`S_` は有っても無くても可。`_Sel` 付きの移動(選択しながら移動)も可。

| 種類 | 命令 |
|---|---|
| 移動 | GoFileTop GoFileEnd GoLineTop GoLineEnd Up Down Left Right Jump BeginSelect SelectAll |
| 検索・置換 | SearchNext SearchPrev Replace ReplaceAll |
| 編集 | InsText Char Delete DeleteBack DeleteLine LineCutToEnd LineDeleteToEnd LineDeleteToStart Cut Copy Paste |
| 無視 | FileSave FileClose ExitAll など(保存・終了は不要なため) |

検索オプション: 1=単語単位 / 2=大文字小文字を区別 / 4=正規表現 / 0x20=末尾まで来たら先頭から / 0x400=選択範囲内(ReplaceAll)

未対応の命令は飛ばして、ログに名前を出します。対応を増やすときは
`sakura_macro_engine.ps1` の `switch ($name)` に追加してください。

設定は同じフォルダの `sakura_batch.json` に保存されます。
