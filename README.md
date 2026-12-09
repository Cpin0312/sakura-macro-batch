# サクラマクロ一括実行 + ログ統計

Windows で `sakura_batch.bat` をダブルクリックすると画面が開きます。
装置ログをサクラエディタの .mac マクロで「1件1行」に整え、
**どの装置で、どのエラー・警告が、いつ、何回起きたか** を集計します。
サクラエディタは起動しません(.mac を PowerShell 上で再現します)。元のログは編集しません。

## ファイル
| ファイル | 役割 |
|---|---|
| `sakura_batch.bat` | 起動用(PowerShell を実行ポリシー Bypass で呼ぶ) |
| `sakura_batch.ps1` | 画面と全体の流れ |
| `sakura_macro_engine.ps1` | .mac 互換レイヤー |
| `sakura_stats.ps1` | 統計レイヤー |
| `words_sample.txt` | 文言ファイルの見本 |

ps1 と bat は同じフォルダに置いてください。設定は同じフォルダの `sakura_batch.json` に保存されます。

## 使い方
1. **① フォルダ一覧** … 最後の子フォルダを名前ごとにまとめて表示
   (`aaa/bbb/ccc` `ddd/ccc` → `ccc (2か所)`。チェックすると両方が対象)
2. **② 実行** … 対象ファイルにマクロを実行 → `出力名_日時.txt` に追記 → 統計を作成
3. **③ 統計だけ** … 過去の出力ファイルを複数選んで、1つの統計にまとめる

## 統計の設定
- **文言ファイル**:1行に `分類|文言`(例 `エラー|Motor overload`)。行に含まれていれば1件
- **未登録キーワード**:登録した文言に当たらない行のうち、これを含む行を「未登録」として拾う
- **日付の正規表現**:`( )` の中を日付として取り出す。単位は日 / 月
- **装置の取り方**:最後の子フォルダ名 / 上からN番目のフォルダ / 行から正規表現

## 出てくるもの(`出力名_日時_統計` フォルダ)
| ファイル | 中身 |
|---|---|
| `レポート.html` | サマリ・装置×文言の表(色の濃さ=件数)・日付の推移・未登録上位30 |
| `装置別.csv` | 行=装置、列=文言、合計付き |
| `日付別.csv` | 行=日付、列=文言、合計付き |
| `明細_集計用.csv` | 日付,装置,分類,文言,件数(Excel のピボット用) |
| `該当行.csv` | 当たった行の全文 |
| `未登録.csv` / `未登録_まとめ.csv` | 未登録の行と、数字を # にしてまとめた件数 |

同じ装置の同じ行は1回だけ数えます(出力ファイルを複数選んだときの二重カウント防止)。

## 対応しているマクロ命令
`S_` は有っても無くても可。`_Sel` 付きの移動も可。

| 種類 | 命令 |
|---|---|
| 移動 | GoFileTop GoFileEnd GoLineTop GoLineEnd Up Down Left Right Jump BeginSelect SelectAll |
| 検索・置換 | SearchNext SearchPrev Replace ReplaceAll |
| 編集 | InsText Char Delete DeleteBack DeleteLine LineCutToEnd LineDeleteToEnd LineDeleteToStart Cut Copy Paste |
| 無視 | FileSave FileClose ExitAll など |

検索オプション: 1=単語単位 / 2=大文字小文字を区別 / 4=正規表現 / 0x20=末尾まで来たら先頭から / 0x400=選択範囲内(ReplaceAll)

未対応の命令は飛ばしてログに名前を出します。追加は `sakura_macro_engine.ps1` の `switch ($name)` へ。
