# Outlook Classic VBA Mail Sorter

Outlook Classic for Windowsの標準メール一覧で振り分け先を確認する、ローカル完結のVBAです。通常メールとMeeting Request・更新・キャンセル・応答・転送通知を扱います。CalendarのAppointmentItem、New Outlookは対象外です。本文・HTML本文・添付・Outlookルールには触れず、外部EXE、Pythonランタイム、Graph、DBを必要としません。

## 導入

1. Outlook Classicで `Alt+F11` を開く。
2. VBEの **File > Import File...** から `src/` の `.bas`、`.cls`、`frmDestination.frm` をインポートする。更新時は同名の旧モジュールを置き換える。
3. フォームはソース管理できるテキスト形式。空のフォーム上に標準MSFormsのComboBoxとボタンを実行時生成するため、別配布の `.frx` はない。VBE標準のMicrosoft Forms参照を使用する。
4. **Debug > Compile** を行う。テストには `tests/modSelfTests.bas` もインポートし、VBEから `RunAllMailSorterTests` を実行する。
5. 必要なら以下の公開マクロをQuick Access Toolbarに追加する。

`git clone`だけではインストールされません。`VbaProject.OTM`は配布しません。フォームのインポートを含むOutlook実機確認は未実施です。

## 3段階の使い方

**STEP 1 — 予測：`RunMailSorter`**

元フォルダーを開いて実行します。対象メールの移動先を予測し、専用TableViewの **MailSorterDestination** 列に表示します。候補なしは `(no candidate)` です。この段階でメールは移動しません。

**STEP 2 — 確認・部分修正：`ChangeMailSorterDestination`**

一覧で1件または複数件を選択して実行します。プルダウンから同一Storeの有効なメールフォルダーをフルパスで選び、OKを押すと選択対象へ反映します。元フォルダー自身は選べません。

- `Use original automatic prediction`：元の自動予測へ戻す。
- `(no candidate) - do not move`：指定を解除し、移動対象外にする。
- フォルダーパス：手動指定先を使う。

キャンセルまたは右上の×では変更しません。自動予測は保持され、手動指定は別のUserPropertyに保存します。列は最終的に実行されるEffective Destinationを表示します。この段階でも移動・学習確定は行いません。複数件更新中のOutlookエラーでは、更新済み件数を表示します。

**STEP 3 — 明示的な実行：`FinalizeMailSorter`**

一覧を確認し、必要な修正が済んでから実行します。同一バッチで元フォルダーに残るメールのうち、有効なEffective Destinationがあり、KEEPフラグがないものだけを移動します。KEEPはOutlookの「フラグあり」で、完了済みフラグは含みません。無効な移動先は記録してスキップし、別バッチ・新着メールは処理しません。

120件中20件に候補があれば20件だけを移動し、候補なし100件は残します。その後10件を手動指定して再Finalizeすると、その10件だけが移動します。移動済みメールは元フォルダーにないため再処理されません。

未処理メール（KEEP・候補なし・エラーを含む）が残る間はBatch IDとレビュー状態を保持します。レビュー中のRun再実行は新規予測を開始せず、手動指定を保護します。全件処理済みなら状態を消去します。残したメールを含めて終了する場合は `EndMailSorterReview` を実行し、確認に回答します。終了だけでは移動しません。

## 予測・学習・保存

同一Storeの過去30日分の履歴を使い、72時間で全体モデルを更新します。元フォルダーと、そのStoreのDeleted Items・Drafts・Junk・Outbox・Sent Mailは通常の履歴走査から除外します。レビュー対象件数・期間には制限を設けません。会話トピック、件名（日本語2/3-gram）、送信者、To、CCなどを使い、頻度だけでは候補を作りません。閾値は下げていません。

表示名とは別にStoreID + EntryIDで識別します。`%LOCALAPPDATA%\OutlookMailSorter\` にモデル、バックアップ、レビュー状態、トレースを保存します。専用ビューは可能なら既存TableViewをコピーし、通常ビューとフラグを維持します。

手動修正は実際の移動が成功した後、30日学習対象なら正しい移動先へrecency weightの5倍で反映します。再修正時は旧・新フォルダーを再集計します。修復対象をSource StoreID＋Source Folder EntryID付きで `correction_pending.tsv` に先に記録し、そのSourceのモデル保存成功後に該当記録だけ消去するため、保存失敗後も重複加算せず再試行できます。別Sourceの未完了記録は混入・消去しません。旧形式など所属不明のファイルは適用せず、更新が必要な際は `.unscoped-*` として隔離・保持します。軽量更新は72時間の更新時刻を変更しません。

`decision_trace.tsv` の `decision_reason` は `candidate`（候補決定）、`no-content`（根拠不足）、`ambiguous`（競合）、`weak`（スコア不足）、`manual-auto/folder/none`（手動操作）を区別します。無効な移動先・Outlookエラーも記録します。

## 検証とクラウド起動

Linuxでは `bash tools/cloud_setup.sh` で静的チェック、Python構文チェック、差分チェックを実行できます。次回向けの起動コマンドとしても利用できます。クラウド管理画面の起動設定への保存は別途必要です。

検証範囲とOutlookでの受入手順は [docs/VERIFICATION.md](docs/VERIFICATION.md)、責務と保存方式は [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) を参照してください。LinuxではVBAセルフテスト、フォームインポート、UserProperties、TableView、実メールの移動は実行できません。

## Python移行（試験版）

VBA版を保持した独立MVPの起動・検証手順は [Python MailSorter](python_mail_sorter/README.md)。
