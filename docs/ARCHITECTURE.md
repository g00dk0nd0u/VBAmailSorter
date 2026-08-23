# Architecture

## 境界

Outlook Classic VBA だけで動作し、late binding 可能な API を使う。本文、HTML 本文、添付、Graph、OAuth、外部プロセス、データベース、UserForm は使わない。

レビュー周辺は責務を分離する。`modMailSorter` は Prepare / Finalize の処理順序を担当し、Outlook の UserProperties・TableView・GetItemFromID / GetFolderFromID・Move などの統合点は `modOutlookAdapter` に集約する。Outlook オブジェクトを必要としない KEEP/MOVE/UNRESOLVED 判定、バッチ一致、軽量学習要否、表示ラベルなどは `modReviewLogic` に置き、実機がなくてもセルフテストできる境界を維持する。

## Prepare (`RunMailSorter`)

1. `Application.ActiveExplorer.CurrentFolder` を元フォルダーにする。
2. 72時間ごとのモデル更新では、元フォルダーと同じ Store の対象フォルダーを過去30日分だけ走査する。その Store 自身の Deleted Items、Drafts、Junk、Outbox、Sent Items と元フォルダーは、`StoreID + EntryID` のフォルダー識別子で除外する。走査が実質的に失敗した場合は既存モデルを置換しない。
3. 元フォルダーの Table から全 MailItem の必要なヘッダー情報だけを読む。
4. 一候補分類器で予測し、候補なしを明示する。
5. 各メールへ表示用 `MailSorterDestination`、内部用 `MailSorterFolderKey` と `MailSorterBatchId` を保存する。
6. 専用 `Mail Sorter Review` TableView を適用し、成功後にバッチ ID と元フォルダーの StoreID/EntryID をローカル保存する。初回は可能なら現在の TableView をコピーする。

## Review / Finalize

利用者は誤予測を Outlook 標準操作で移動し、元フォルダーに残すメールへ標準フラグを付ける。KEEP は `olFlagMarked` だけで、完了済みフラグは KEEP とみなさない。`FinalizeMailSorter` は保存された元フォルダーにまだ存在し、現在のバッチ ID を持つ MailItem だけを見る。最初の検証パスで未フラグかつ有効な移動先なしが1件でもあれば、何も移動せず中止する。検証成功後、フラグ付きはそのまま残し、未フラグの候補ありだけを `StoreID + EntryID` で解決したフォルダーへ移す。成功した自動移動は正例フィードバックへ追記する。さらに、重複を除いた移動先だけを実フォルダーから再走査してモデルへ反映する。この軽量更新は72時間の全体更新時刻を変更しない。フィードバックまたは軽量更新の保存が失敗しても Outlook の移動を取り消さず、後続の移動を処理して最後に警告する。

## 分類器とデータ安全性

会話トピック、送信者、To、件名 token、CC、受信者リスト、弱い prior の既存重み、recency weighting、support shrink を維持する。日本語文字と2/3文字 n-gramを維持し、全角 ASCII は半角小文字へ正規化する。prior だけでは候補を作らない。

`model.tsv` と `folders.tsv` は非空 pair ID の一致、所定ヘッダー、レコード形式、および全モデルフォルダーキーの解決を検証する。正しく生成されたゼロ件モデルと、必要ヘッダーのない破損ファイルを区別する。バックアップを置換できるのは、この完全な検証を通過したアクティブモデルペアだけであり、破損したアクティブファイルが既知の正常なバックアップを上書きすることはない。バックアップ置換自体もペアセーフであり、完全な新バックアップペアのステージングと検証、昇格が成功するまで、正常な旧ペアをロールバック可能な形で保持する。一時ファイル検証・バックアップ・置換により、有効な旧モデルを失敗した更新で上書きしない。

レビュー状態 `review.tsv` は schema、batch ID、StoreID、元フォルダー EntryID を必須とする。`review.tmp` へ書き、クローズ後に全内容を再読込・検証してから `review.tsv` へ昇格する。欠損、重複、未対応 schema、余分な行を含む状態は有効なバッチとして扱わず、Finalize は移動を行わない。

## Finalize recovery

Finalize の移動ループ中に致命的な Outlook エラーが起きても、それまでに成功した移動を正とし、取り消さない。保存済みレビュー状態が有効で同じバッチ・元フォルダーを示すことを再確認できた場合だけ、Finalize の再実行を案内する。再実行すると `source.Items` にまだ存在するメールから処理を再開でき、すでに移動済みのメールは移動やフィードバック記録の対象にならない。レビュー状態が失われていても、成功した移動先（重複を除く）は終了前にベストエフォートで再調整する。この再調整の失敗で元のエラーを隠したり、移動を戻したりはしない。移動ループ完了後のレビュー状態消去エラーは部分移動として扱わず、再実行を案内しない。
