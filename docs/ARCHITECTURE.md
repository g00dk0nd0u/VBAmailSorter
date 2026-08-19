# Architecture

## 制約と境界

本ツールは Outlook Classic の VBA プロジェクト内だけで動作する。早期バインディングする外部ライブラリ、Graph、OAuth、データベース、ルール変更を使わない。UserForm が提供する標準 MSForms 以外はすべて late binding (`Object` / `CreateObject`) で扱う。メールの本文、HTML 本文、添付は読まない。

## 処理パイプライン

1. `RunMailSorter` が `Application.ActiveExplorer.CurrentFolder` を取得する。
2. `modDataStore` が `state.tsv` の実更新時刻を調べる。72 時間以上なら再構築し、未満なら保存済み集計を読む。
3. 再構築時、`modOutlookReader` は同一 Store のメールフォルダーを再帰探索する。元フォルダーと Deleted/Junk/Drafts/Sent/Outbox、非メールフォルダーを除外し、30 日の `Table`/`Restrict` メタデータだけを集計する。子フォルダー列挙のアクセス不能はカウントしてログし、予期しない走査失敗とともに広域更新を失敗扱いにするため、部分モデルを保存しない。一時ファイルを検証し、直前の有効なファイル対をバックアップした後で本ファイルと置換する。
4. 元フォルダーの `Table` を `ReceivedTime` 降順にして先頭 50 件だけを `clsMailRecord` にする。移動が決まるまで MailItem を生成しない。
5. `modPredictor` が特徴＋値から移動先統計を引く転置インデックスを一度構築し、全 50 件を実メールの特徴だけで予測して第一候補キーでグループ化する。グループ内は第一候補の内部信頼度が高い順に並べるが、値自体は表示しない。
6. `frmMailSorter` が標準コントロールを動的に生成する。WithEvents ハンドラーは Collection に保持される。
7. 行またはグループ操作時だけ `GetItemFromID` で MailItem を取得して移動する。判断は `feedback.tsv` に即時追記する。
8. フォーム終了後、今回移動した宛先フォルダーだけを直近30日分再走査して集計を調整し、REJECT の負例も軽量反映する。これは 72 時間の広域更新時計をリセットしない。

## 保存形式

- `model.tsv`: `#pair`、`#schema`、`#records` メタデータの後に `feature`, `value`, `StoreID|FolderEntryID`, `weighted-count`。生メール履歴ではなく小さな事前集計。
- `folders.tsv`: 同じPair ID/schema/record countメタデータの後に StoreID、Folder EntryID、表示用フルパス。読み込み時に全モデルfolder keyがこの表に存在することを検証する。
- `feedback.tsv`: 時刻、CHECK/ALT/REJECT、メール EntryID、正例、負例。操作ごとに append。
- `state.tsv`: 最後に広域モデル更新が成功した時刻。

StoreID と EntryID を組み合わせるため、同名フォルダー同士を混同しない。TSV フィールドのタブと改行は除去する。

## 分類器

会話トピック、送信者、To の各受信者、件名 token、CC の各受信者、移動先頻度の順に重みを下げ、受信者リスト全体の一致は追加の弱い特徴としてのみ使う。日本語件名は正規化後の連続部分に加えて重複なしの2文字・3文字 n-gramを上限付きで使う。履歴は30日内で指数的に recency weighting し、候補計算では加算 smoothing と `support/(support+2)` の shrinkage を適用する。この値は校正済み確率ではなく説明可能な比較スコアである。0.50 以上を降順で最大2件返し、該当なしは専用グループへ送る。

CHECK は第一候補の正例、ALT は第一候補の負例と第二候補の正例、REJECT は存在する候補だけを負例として記録し、架空の正例を作らない。

## 障害安全性

広域モデルは一時ファイルからの置換なので、走査失敗時に既存モデルを置換しない。個別操作ではOutlookの移動結果、feedback追記結果、モデル保存結果を別々に扱う。移動が成功した行は保存失敗時も画面から除去し、影響folderをメモリ上に保持して再調整を試み、「Mail was moved, but learning data could not be saved.」を表示する。フォームを閉じても未操作行には副作用がない。
