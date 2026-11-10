# Verification

Linuxで `python tools/check_vba_static.py`、`python -m py_compile tools/check_vba_static.py`、`git diff --check` と `python -m unittest discover -s tests -p 'test_*.py' -v` を実行する。VBAセルフテストは追加・更新済みだが、Linuxでは実行していない。静的検査の成功はVBEコンパイルや実移動の成功を保証しない。

## Outlook Classic実機の受入手順（すべて未検証）

テスト用Storeとメールのコピーを使い、フォームインポート後にDebug > Compile、RunAllMailSorterTestsを実行する。Immediate WindowにFAILがないことを確認する。

| # | 操作 | 確認する結果 |
|---|---|---|
| 1 | Runを実行 | 表示のみ更新、移動0件 |
| 2 | 1件をプルダウンで変更 | 指定と表示だけ更新、移動0件。キャンセル・×は変更なし |
| 3 | 候補あり20件、なし100件でFinalize | 20件移動、100件残存、レビュー継続 |
| 4 | 候補なしにフォルダー指定してFinalize | 指定先へ移動 |
| 5 | 誤予測を手動修正してFinalize | 自動予測先ではなく修正先へ移動 |
| 6 | 候補ありをNONEに変更 | Finalizeしても残存。AUTOへ戻すと元予測が復元 |
| 7 | 予測あり／なし混在で複数選択 | 全選択対象へ反映。他バッチ・他フォルダーは対象外 |
| 8 | #3後に10件手動指定、Run、Finalize | Runはレビューを保持。10件のみ移動、先の20件を再処理しない |
| 9 | KEEPフラグ、完了済みフラグを設定 | KEEPは残存、完了済みは通常の移動判定 |
| 10 | 移動先削除、Moveエラー、モデル保存失敗を発生させる | 無効先はログとSKIP。エラーまでの成功移動は維持。再実行で二重移動なし |
| 11 | 誤予測修正を確定、再実行、別フォルダーへ再修正 | 5倍、重複なし、旧寄与なし。プルダウン変更だけでは学習なし |
| 12 | 保存前／署名保存後／モデル保存後に失敗させる | 修復記録で再集計可能、最終寄与は5倍。空署名の通常履歴は1倍 |

`TestThreeStageReview` はEffective Destinationと20/100→10/90の判定、バッチ・KEEP・状態保持を検査する。`TestCorrectionReplacementRegressions` はPR #14の空署名、初回5倍、旧寄与除去、保存失敗時の再集計を検査する。`TestCorrectionJournalRetry` は独立した一時ファイルで、保存失敗を想定した修復記録の再読込・重複排除・完了後消去を検査する。これらはOutlook APIの統合テストを代替しない。

全件処理済みの状態消去、KEEPや候補なしを残した明示終了、Outlook再起動後のレビュー再開、フォームのスクロールと長いフォルダーパスも確認する。
