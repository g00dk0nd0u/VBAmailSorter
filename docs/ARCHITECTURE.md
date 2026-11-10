# Architecture

## 責務と3段階の境界

- `modMailSorter`：Run → Change → Finalizeのワークフローとレビュー状態。Moveを呼ぶのはFinalizeのみ。
- `modReviewLogic`：Outlookに依存しないKEEP / MOVE / SKIP / IGNORE、Effective Destination、バッチ・状態維持判定。
- `modOutlookAdapter`：Outlook API、UserProperties、フォルダー解決、選択、フォーム連携、TableView、Move。
- `frmDestination`：フォルダーパスと自動／候補なしを表示し、選択結果を返すだけ。Outlook操作・保存・学習をしない唯一のUserForm。
- `modOutlookReader`：GetTableによるメタデータ読み込み、30日履歴、修正検出、フォルダー単位の再集計。
- `modPredictor`：特徴量、スコア、候補選択。閾値・日本語処理・support shrink・recencyの既存方式を維持。
- `modDataStore`：モデルペア、バックアップ、トレース、修正再試行ジャーナル。

本文・HTML本文・添付・Graph・外部プロセス・DBは使用しない。静的チェックは許可するUserFormを `frmDestination.frm` のみに限定し、RunとChangeからMoveへの到達、およびChangeから学習への到達を検査する。

## STEP 1: RunMailSorter

進行中の `review.tsv` が存在すれば、上書きせず終了する。モデルは元Store/元フォルダーに束縛し、72時間更新・バックアップ復元時の再構築を維持する。学習対象は同一Storeの過去30日分で、元フォルダーとそのStoreの既定特殊フォルダーを通常走査から除外する。修正照合・必要なモデル保存の後、元フォルダーの対象メッセージを期間・件数制限なく予測する。

各アイテムに元の予測 `MailSorterFolderKey`、バッチ `MailSorterBatchId` を保存し、手動状態をAUTOへ初期化する。候補なしも同じバッチへ含める。TableView適用と全件のプロパティ検証に成功した後だけレビュー状態を有効化する。移動はない。

## STEP 2: ChangeMailSorterDestination

アクティブバッチ、元Store、元フォルダーに属する選択メールだけを対象とする。モーダルフォームの選択を確認後、各メールの `MailSorterManualMode` と `MailSorterManualKey` を保存する。AUTOは元予測、FOLDERは手動キー、NONEは空のEffective Destination。未知のモードも移動対象外へ倒す。

表示列 `MailSorterDestination` はEffective Destinationを表示する。フォームの候補は同一Storeのメールフォルダーで元フォルダーを除き、フルパスで表示し内部はStoreID + EntryIDを使う。キャンセルでは書き込みなし。元の予測を書き換えず、Move・修正学習を呼ばない。

## STEP 3: FinalizeMailSorter / 部分実行

保存された元フォルダーの `source.Items` を逆順走査する。他バッチはIGNORE、フラグありはKEEP、有効なEffective DestinationはMOVE、それ以外はSKIP。空候補は全体中止の条件にならない。移動先は同一Store、メール型、元フォルダー以外であることを再検証する。非空の無効キーはトレースに記録する。

Move成功を先に数え、移動先を重複排除して記録した後に修正学習とフィードバックを行う。学習や保存の失敗でも移動を戻さない。元フォルダーに残る同一バッチがあればレビュー状態を維持し、次の調整とFinalizeを許可する。移動済みアイテムはソースに存在せず、再Finalize対象にならない。全件処理済みか、明示的な `EndMailSorterReview` の確認後に状態を消す。

致命的なOutlookエラーでは成功済み移動先をベストエフォートで再集計する。レビュー状態を再読込してバッチと元フォルダーが一致する場合にのみ再実行を案内する。

## 修正学習とPR #14の4件

通常メールで空のCorrectionSignatureと空の保存値が一致しても5倍にしない。署名が非空で、実際の移動先と元予測が異なる場合だけ認証済み修正を5倍とする。候補なしからの手動指定は、読み込み時だけ `(no candidate)` を予測識別用に補う。元の予測UserPropertyは保持する。

修正は成功したMoveの戻り値のアイテム、またはソース外の履歴を検証して認識する。プルダウンの操作だけでは認証しない。履歴は30日制限を維持する。通常走査の除外先であっても、Finalizeで明示的に選ばれた移動先は軽量更新の対象になる。

差分の4倍加算を廃止し、対象フォルダーの既存統計を削除して実メールから全寄与を再構成する。これにより初回から5倍、同じ修正の再実行は5倍のまま、再修正は旧フォルダーの寄与を除去する。元の予測先へ戻す修正も照合する。

アイテムの修正署名を保存する前に、実際の移動先と以前の署名に含まれる旧移動先を `correction_pending.tsv` へ記録する。スキャンまたはモデル保存失敗時も記録を残す。再試行では署名が一致していても記録のフォルダーを再集計する。モデル保存成功後だけ記録を消すため、保存失敗で学習が永久にスキップされない。途中で複数回修正されても未保存の全移動先が記録に残る。再集計なので、モデル保存直後・記録消去直前の中断も重複加算を生まない。軽量保存は全体更新時刻を変えない。

### 修復記録のSource分離（PR #15 P2）

修復記録はschema 2（先頭行 `#correction-journal<TAB>2`）で、各行を `pending<TAB>Source StoreID<TAB>Source Folder EntryID<TAB>Destination FolderKey` とする。同一Storeでも元フォルダーが違えば別モデルとして扱う。Runの元フォルダー、またはFinalizeの保存済みレビュー元フォルダーから両IDを渡し、読込・再処理・消去のすべてで両方が一致する記録だけを選ぶ。移動後アイテムの親をSourceとして使わない。移動先も同一Storeかつ元フォルダー以外であることを検証し、再処理対象に入る前に除外する。Finalizeでモデルを読み込む際も保存済みモデルのSourceとの一致を確認する。

複数Sourceの記録を同じファイルに保持する。モデル保存成功後も消去するのはそのSourceの有効な記録だけで、他Sourceと不正・所属不明の行は保持する。保存は全記録を `.tmp` へ書き、再読込で全内容・schema・行数を検証した後、旧ファイルを `.previous` に退避して置換する。昇格失敗時は旧ファイルへ戻す。置換途中で中断した場合は次回に旧ファイルを復元するか、昇格済みファイルを使って旧スナップショットを隔離・保持する。

schemaのない旧ファイルや未対応schemaはSourceを推定しない。読み込みでは何も適用せず、消去もしない。新しい記録を書く必要がある場合のみ元ファイル全体を `.unscoped-*` へrenameして保持し、トレースに保存先を記録してから新形式を作る。schema 2内の不正行も読込対象から除外し、他の記録を更新する際に残す。隔離ファイルは自動再処理・自動消去しない。内容確認とSourceの特定なしに新形式へ移し替えない。

## 保存安全性

`model.tsv` と `folders.tsv` は非空pair ID、ヘッダー、レコード構造、全モデルフォルダーキーを検証する。生成済みゼロ件モデルと破損を区別する。正常なモデルペアだけがバックアップ候補になり、両ファイルをステージング・検証してから昇格する。昇格失敗時のロールバックと正常な旧バックアップの保持を維持する。予測器バージョン5で旧重みのモデルを再構築する。

`review.tsv` はschema、batch、StoreID、source EntryIDを必須とし、欠損・重複・未対応schema・余分な行を拒否する。`review.tmp` へ書き、クローズ後に解析・検証してから昇格する。tmpは有効状態として読み込まない。

`decision_trace.tsv` はEntryID、StoreID、BatchID、予測先、各スコア、decision_reasonを保存する。manual行のスコアは0で、候補決定の根拠行とは理由で識別する。閾値の引き下げは行わず、candidate / no-content / ambiguous / weakを根拠に今後の精度改善を判断する。
