# Outlook Mail Sorter (Classic VBA)

Outlook Classic for Windows 内で動く、ローカル完結のメール振り分け支援ツールです。本文、HTML 本文、添付ファイル、Outlook ルールには触れません。実行時は VBA と標準 MSForms のみを使い、管理者権限、インストーラー、外部 DLL、手動の VBA 参照設定は不要です。**New Outlook では動作しません。**

## 導入

> `git clone` だけでは Outlook VBA にインストールされません。また `VbaProject.OTM` は配布していません。

1. リポジトリを clone する。
2. Outlook Classic を開き、`Alt+F11` を押す。
3. VBE の **File > Import File...** で次の標準モジュールとクラスを順にインポートする。
   1. `src/modConstants.bas`
   2. `src/modTextNormalize.bas`
   3. `src/modFolderResolver.bas`
   4. `src/modDataStore.bas`
   5. `src/modPredictor.bas`
   6. `src/modOutlookReader.bas`
   7. `src/modMailSorter.bas`
   8. `src/clsMailRecord.cls`
   9. `src/clsPrediction.cls`
   10. `src/clsRowActionHandler.cls`
   11. `src/clsGroupActionHandler.cls`
4. `src/frmMailSorter_Code.txt` のコードを、Outlook VBEで新規作成したUserFormへ貼り付ける。フォーム名は `frmMailSorter` とする。
5. そのUserFormを **File > Export File...** で `frmMailSorter.frm` としてエクスポートし、生成された同名の `.frx` とともに保管する。
6. Outlook で振り分け元フォルダーを表示する。
7. `Alt+F8` から `RunMailSorter` を実行する。

重要: このリポジトリには、Outlook Classic VBEで生成された本物のUserForm `.frm/.frx` は含まれていません。以前のhandcrafted `.frm` はVBEインポート非互換のため配布対象から削除しました。上記のUserForm作成・エクスポートは一度だけ実際のOutlook Classic VBEで行ってください。CodexはUserFormのImport、`Debug > Compile`、UI実行を検証していません。マクロが無効な環境では、組織のポリシーに従って VBA を許可してください。

## 動作

現在の Explorer フォルダーから受信日時の新しい順に最大 50 件のメタデータを読みます。初回は同一 Store 内の対象メールフォルダーを過去 30 日分走査します。モデル更新から 72 時間未満なら再走査せず即座に予測し、72 時間以上なら表示前に安全に再構築します（例: 金曜 18:00 から月曜 09:00 は 63 時間なので更新なし）。

データは `%LOCALAPPDATA%\OutlookMailSorter\` の Unicode 対応 TSV に保存されます。フォルダーは表示名ではなく StoreID と EntryID の組で識別します。

- **グループのフォルダー名**: 残っている行を第一候補へ一括移動
- **✓**: 第一候補へ直ちに移動
- **Alt**: 第二候補へ直ちに移動
- **×**: 移動せず、その行を除外

各操作は直ちに実行され、フィードバックも即時追記されます。処理済み行と空になったグループはその場で詰められ、終了後は移動先フォルダーだけを軽量再調整します。途中で右上の X を押しても完了済み操作は維持され、未操作メールはそのままです。スコアは比較用の信頼度であり確率として表示しません。

## セルフテスト

`tests/modSelfTests.bas` を最後にインポートし、`RunAllMailSorterTests` を実行します。結果は VBE の Immediate Window (`Ctrl+G`) に `PASS` / `FAIL` で出力されます。

## 検証範囲

Codexで静的に確認できる範囲は、VBAソースの変更、自己テストの追加、TSVモデル検証、走査失敗の伝播、正規化、アクション処理です。実際のOutlook Classic VBEでのUserForm Import、`.frx`生成、`Debug > Compile VBAProject`、`RunMailSorter`のUI/移動動作は未検証であり、導入後に確認が必要です。
