# Outlook Mail Sorter (Classic VBA)

Outlook Classic for Windows の通常のメール一覧をレビュー画面として使う、ローカル完結の振り分け支援マクロです。通常メールに加えて、受信フォルダー内の Meeting Request、更新、キャンセル、応答、転送通知を同じ workflow で扱います。本文、HTML 本文、添付ファイル、Outlook ルールには触れません。Calendar の AppointmentItem は対象外です。外部 DLL、実行ファイル、手動の参照設定は不要です。**New Outlook では動作しません。**

## 導入

> `git clone` だけでは Outlook VBA にインストールされません。`VbaProject.OTM` は配布していません。

1. Outlook Classic で `Alt+F11` を押す。
2. VBE の **File > Import File...** から `src/` の `.bas` と `.cls` をインポートする（標準モジュールを先に、クラスを後にします）。
3. テストを使う場合は `tests/modSelfTests.bas` もインポートする。

UserForm のインポートや作成は不要です。必要なら `RunMailSorter` と `FinalizeMailSorter` を Outlook の Quick Access Toolbar に追加できます。

## 使い方

1. Outlook Classic で Inbox または処理対象の元フォルダーを開く。
2. `RunMailSorter` を実行する。
3. Outlook 一覧の **MailSorterDestination** 列を確認する。
4. 予測が違うメールは、通常どおり正しい Outlook フォルダーへ手動で移動する。
5. 元フォルダーに残したいメールは、通常の Outlook フォローアップフラグを「フラグあり」に設定する（完了済みフラグは KEEP になりません）。
6. 予測が正しいメールは何もしない。
7. レビュー終了後に `FinalizeMailSorter` を実行する。
8. 元フォルダーに残る、現在のバッチの未フラグ・予測ありメールだけが自動移動される。

候補がない場合は `(no candidate)` と表示されます。未フラグの候補なしメールが残っていると Finalize は移動開始前に全体を中止するため、手動移動するかフラグを付けてから再実行してください。レビュー開始後に届いた新着メールには現在のバッチ ID がないため触れません。手動移動済みメールも元フォルダーにないため触れません。フラグは変更・解除しません。

## 予測と保存

学習対象は同一 Store の移動先フォルダーにある過去 30 日分の通常メールと Meeting/Invitation メッセージです。一方、レビュー対象は実行時に元フォルダーに存在する対象メッセージすべてであり、件数や30日には制限されません。会話トピック、送信者、To、件名（日本語 2/3-gram を含む）、CC、弱い移動先頻度を使い、頻度だけでは候補を出しません。

予測は `MailSorterDestination` に表示し、実際の移動先は表示名ではなく `StoreID + EntryID` の `MailSorterFolderKey` で識別します。モデルと現在のレビュー状態は `%LOCALAPPDATA%\OutlookMailSorter\` に保存します。専用の **Mail Sorter Review** TableView は初回に現在の TableView をコピーして作るため、通常ビューを破壊しません。Outlook 標準のフラグ列はそのまま利用できます。

## セルフテスト

`tests/modSelfTests.bas` をインポートして `RunAllMailSorterTests` を実行します。結果は VBE の Immediate Window (`Ctrl+G`) に `PASS` / `FAIL` で出力されます。Outlook の UserProperties、TableView、実移動は Outlook Classic 実機で確認してください。
