# 次世代通信Eラーニング 構築手順書（Code.gs 単一貼り付け版）

この手順書は、`all_in_one.gs` を `Code.gs` に貼り付けて最短で稼働させるための手順です。  
初心者向けに、実施順でそのまま進められる形にしています。

---

## 0. 事前に用意するもの

- Googleアカウント（可能なら Google Workspace 管理者権限あり）
- 新規Googleスプレッドシート 1つ
- 以下のID/情報
  - 修了証テンプレートGoogleドキュメントID
  - 修了証PDF保存先フォルダID
  - 録画保存先フォルダID
  - 研修用カレンダーID
  - 管理者メールアドレス
  - Google WorkspaceカスタマーID

---

## 1. スプレッドシートとApps Scriptを作成

1. Googleスプレッドシートを新規作成  
   例: `次世代通信Eラーニング_本番`
2. スプレッドシート上部メニューから `拡張機能` → `Apps Script` を開く

---

## 2. Code.gs に単一ファイルを貼り付け

1. Apps Scriptエディタで `Code.gs` を開く
2. 既存コードを全削除
3. ローカルの `all_in_one.gs` の内容を**全てコピー**
4. `Code.gs` に**全貼り付け**
5. 保存（`Ctrl + S`）

重要:
- `00_constants.gs` 〜 `06_utils_triggers.gs` は同時に置かないでください  
  （同名関数の重複エラーになります）

---

## 3. appsscript.json（マニフェスト）を設定

1. Apps Script 左サイドで `プロジェクトの設定` を開く
2. `appsscript.json`（マニフェスト）を表示できる状態にする
3. `appsscript.json` を開き、ローカルの `appsscript.json` 内容に置き換えて保存

---

## 4. サービス（Advanced Services）を追加

Apps Script 左の `サービス` から以下を追加します。

- `Admin SDK API`
- `Calendar API`

---

## 5. 初回実行（シート初期化）

1. 関数選択で `initSystem` を選んで実行
2. 権限承認ダイアログが出たら許可
3. スプレッドシートに以下シートが生成されることを確認
   - `設定`
   - `コースマスタ`
   - `受講者マスタ`
   - `参加履歴`
   - `修了管理`

---

## 6. 「設定」シートを入力

`設定` シートの `値` 列に以下を入力します。

- `CERT_TEMPLATE_DOC_ID`
- `CERT_OUTPUT_FOLDER_ID`
- `REC_FOLDER_ID`
- `TRAINING_CALENDAR_ID`
- `ADMIN_EMAIL`
- `CUSTOMER_ID`
- `LOG_FETCH_DELAY_HOURS`（推奨: `24`）
- `COMPLETE_NOTIFY_CC`（不要なら空欄）

---

## 7. スクリプトプロパティ設定（重要）

このシステムで使うスクリプトプロパティは次です。

- `CAL_SYNC_TOKEN`（カレンダー差分同期トークン）

### 設定方針

- **初回構築時は手動設定不要**です。  
  `syncCalendarToCourseMaster()` 実行時に自動で保存されます。
- **通常は空のままでOK**です。

### 手動で触るケース（例外）

- 差分同期が壊れた/取り直したい場合
  - `CAL_SYNC_TOKEN` を削除して再同期すると、初回相当の全件取得になります。
- 旧環境から同期状態を移行する場合
  - 旧環境のトークンを入れる運用も可能ですが、通常は非推奨です。

### 確認/編集場所

1. Apps Script の `プロジェクトの設定`
2. `スクリプト プロパティ` を開く
3. `CAL_SYNC_TOKEN` の有無を確認（必要時のみ削除/編集）

---

## 8. 設定検証とトリガー作成

1. 関数 `validateConfig` を実行  
   - 設定漏れがないかチェック
2. 関数 `setupAllTriggers` を実行  
   - トリガーを自動作成
3. 関数 `listTriggers` を実行  
   - 以下が登録されていることを確認
     - `syncCalendarToCourseMaster`（30分毎）
     - `fetchAllPendingMeetLogs`（毎日 3:00）
     - `runDailyCompletion`（毎日 4:00）

---

## 9. 最低限の動作確認（本番前）

1. 研修カレンダーにMeet付きイベントを1件作成
2. `syncCalendarToCourseMaster` を手動実行  
   - `コースマスタ` に反映されるか確認
3. `受講者マスタ` にテスト受講者を1名追加
4. 必要なら `dryRunCertificate` を実行  
   - PDF生成が通るか確認（メール送信はしない）

---

## 10. トラブル時の復旧コマンド

- トリガー再作成
  1. `deleteAllTriggers`
  2. `setupAllTriggers`
  3. `listTriggers`
- カレンダー差分同期を初期化
  1. スクリプトプロパティから `CAL_SYNC_TOKEN` を削除
  2. `syncCalendarToCourseMaster` を再実行

---

## 11. 運用ルール（事故防止）

- `Code.gs` はこのシステム専用として運用する
- 関数名変更は、トリガー設定関数との整合を必ず確認する
- 変更後は必ず `listTriggers` で登録状態を再確認する

