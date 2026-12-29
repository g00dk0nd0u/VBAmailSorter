# Python MailSorter MVP (Windows / Outlook Classic)

既存VBA版は変更しません。会社PCのローカル環境でのみ動作します。外部サーバー・LLM・本文・添付・削除機能なし。

## 起動

VS Codeでリポジトリルートを開き、既存の Python 3.10+ を選択。社内規定で許可される場合のみ `python -m pip install pywin32`（仮想環境、管理者権限は不要。既存環境にインストール）。Python標準の tkinter が必要です。

1. Outlook Classicを起動。
2. `python -m python_mail_sorter --diagnose`：Python、COM、フォルダー、受信トレイのメタデータ読み取りだけを確認。変更なし。
3. `python -m python_mail_sorter`：レビューGUIを起動。
4. 予測 → 複数選択して移動先を修正 → 確認ダイアログで明示的に確定。候補なしとKEEPは残す。途中終了・再起動後もSQLiteに保持される。
5. 例外の pending は自動再試行しない。元フォルダーに存在することを確認して「復旧」、または Outlook で移動元と先を照合して「手動確認済み」にする。
6. 「レビュー終了」はメールを移動・削除しない。未確定エラーを先に解決する。

`--data-dir` でテスト用ローカル保存先を変えられる。初期設定は必ず Dry Run。最後の確定ボタン以外から移動しない。会社実メールの移動試験は行わないこと。テスト専用プロファイル／コピーのみ。

## VBAとの対応

- modTextNormalize / modPredictor v5：全角ASCII、RE/FW除去、日本語2/3-gram、64 token上限、件名7、会話4、token 2.5、人物上限2、prior 0.4、content上限9、根拠3.5、スコア4、差1を移植。件名と会話の重複加算なし。
- 同一Storeの受信トレイを対象、特殊フォルダーとその配下を除いた履歴30日、指数減衰、通常72時間キャッシュ。移動成功時はキャッシュ無効化し次回全履歴を再構築（VBAの軽量増分更新とは異なる）。
- #15のAUTO/FOLDER/NONE、部分確定、候補なし、KEEP、既処理・新着除外、明示終了をSQLiteで保持。フラグ取得不能は保留。
- 手動訂正が実際に成功した場合に限り、移動後EntryIDを学習対象として5倍（元予測先と異なる場合のみ）。同一EntryIDは重複加算しない。Outlook上で後日移動されEntryIDが変わった場合、古い修正重みを引き継がない。
- SQLiteは予定→結果の監査を残す。Move成功直後にプロセスが停止した場合は pending として手動照合する。結果不明を成功扱いしない。別Store／別元フォルダーのDB再使用を拒否する。
- GUIの候補件数と手動修正件数は負担の代理指標。真の誤分類率はユーザーが全候補の正否を判定するまで測定できない。自動予測されたが「移動しない」を選んだ件数も手動件数に含む。
- VBAの外部手動移動検知、過去のUserProperty訂正の移行、Outlookプロパティ／既存VBAレビュー状態の引継ぎは未実装。履歴自体はOutlook内の実際の分類結果から再学習する。

## 試験

`python -m unittest discover -s tests -p "test_*.py" -v`

Linuxで実メールを使用しない合成テスト（120件中20→10件の部分確定、KEEP、新着、曖昧、30日、5倍、モックCOMの失敗・復旧等）および既存VBA静的ガードを実行。Windows/Outlook COM、実MeetingItemのプロパティ、tkinterを含む実機受入は未確認。実プロファイルでの初回は診断と予測表示のみ。
