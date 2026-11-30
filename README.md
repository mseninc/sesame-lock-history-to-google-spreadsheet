# sesame-lock-history-to-google-spreadsheet
セサミロックの履歴を Google スプレッドシートに記録する Google Apps Script

## セットアップ

`code.gs` を Apps Script に貼り付け、Script Properties に次を設定します。

| プロパティ | 内容 |
| ---------- | ---- |
| `SESAME_NAME_LIST` | ロックの識別名をカンマ (`,`) 区切りで指定 |
| `SESAME_<識別名>_DEVICE_ID` | ロックのデバイス UUID |
| `SESAME_<識別名>_API_KEY` | ロックに対する API キー |
| `BACKFILL_LOCK_NAME` | 補完 (後述) の対象ロックの識別名（補完を実行するときだけ設定） |

`createDailyTrigger` を一度実行すると、`runDaily` が毎日午前 3 時台に実行されます。

## 日次処理 (`runDaily`)

API から新しい順に履歴を取得し、シートに未記録のものを追記します。シートに記録済みの履歴に当たった時点で取得を止めます。

履歴の重複判定には `recordID` と `timeStamp` の組を使います。`recordID` はロックが再起動すると振り直されるため、`recordID` だけでは別の履歴と衝突するためです。

## 過去の欠落分の補完 (`backfillAll`)

日次処理は記録済みの履歴に当たった時点で止まるため、過去の断片的な欠落は埋まりません。次の手順で補完します。API が保持している範囲の履歴だけが対象です。

1. スプレッドシートのコピーを作成してバックアップします。
2. 補完する 1 つのロックの識別名を、Script Properties の `BACKFILL_LOCK_NAME` に設定します。ロックを切り替えるときは、この値を変更します。
3. Apps Script のエディタで `backfillDryRun` を実行します。シートは変更されず、「実行ログ」に新規件数 (`newRows`、概数) と API が遡れた最古の時刻 (`oldestFetched`) が出力されます。
4. 問題なければ `backfillExecute` を実行します。未記録の履歴が追記され、完了時に 2 行目以降の A〜D 列が `timeStamp` の昇順に並べ替えられます。
5. 実行ログに「時間制限のため中断しました」と出た場合は、同じ関数をもう一度実行してください。続きから処理します（ドライランも同様です）。「補完が完了しました」と出れば終了です。
6. もう一度 `backfillDryRun` を実行し、`newRows` が 0 になることを確認します。

補足:

- エディタで実行するのは `backfillDryRun` / `backfillExecute` / `resetBackfillProgress` です。`backfillAll` を直接実行すると `lockName` がなくエラーになります。
- 進捗は Script Properties に保存されます。最初からやり直すときは `resetBackfillProgress` を実行します。シートをバックアップから復元したときや、行を手動で削除したときも、保存済みの進捗が残っていると、進捗より前のページが再走査されません。必ず `resetBackfillProgress` を実行してください。
- 日次処理 (午前 3 時台) と同時には実行できません。どちらかが実行中の間は、もう一方は実行されずにエラーログを出して終了します。補完は午前 3 時前後を避けて実行してください。
- 並べ替えは A〜D 列だけが対象です。E 列以降に独自の列を追加している場合、その列は並べ替えに連動しません。
- 走査するページ数の上限に達した場合は警告ログが出力され、未完了のままになります。`code.gs` の `MAX_PAGES_BACKFILL` を引き上げて再実行してください。
- `oldestFetched` は JST（日本時間）で出力されます。
- `Script Properties` はスプレッドシートのコピーに引き継がれません。コピーで試す場合は、コピー先のスクリプトに設定してください。
