# 次世代通信Eラーニング（GAS）

Google Apps Script（GAS）で構築した、社内eラーニング運用自動化システムです。

## ファイル構成

- `00_constants.gs`  
  シート名、列定義、設定キー、ステータス定数を管理
- `01_init.gs`  
  初期化（シート作成・ヘッダー・入力規則・条件付き書式）
- `02_calendar_sync.gs`  
  カレンダー差分同期でコースを自動登録
- `03_meet_logs.gs`  
  Admin SDK Reports APIでMeet参加ログを取得し参加履歴に記録
- `04_completion.gs`  
  受講時間集計と修了判定、修了証発行フロー起動
- `05_certificate.gs`  
  修了証発行（テンプレ複製、差し込み、PDF化、メール送信）
- `06_utils_triggers.gs`  
  共通ユーティリティ、設定読み出し、トリガー管理
- `all_in_one.gs`  
  00〜06を1ファイルに統合した単一版（コピー配布・移行用）
- `appsscript.json`  
  マニフェスト（スコープ、Advanced Service、ランタイム）

## 分割版 / 単一版の使い分け

- 分割版（推奨）  
  `00_constants.gs` 〜 `06_utils_triggers.gs` を使う
- 単一版  
  `all_in_one.gs` のみを使う
- 重要  
  分割版と単一版を同時に同じGASプロジェクトへ置くと、関数名重複エラーになります。

## 初期セットアップ

1. GASプロジェクトで「分割版」または「単一版」のどちらか一方を配置する
2. `appsscript.json` が有効になっていることを確認する
3. GASエディタの「サービス」から以下を追加する  
   - `Admin SDK API`  
   - `Calendar API`
4. `initSystem()` を手動実行する
5. スプレッドシートの「設定」シートで必要項目を入力する
6. `validateConfig()` を実行して設定漏れを確認する
7. `setupAllTriggers()` を実行して定期実行を登録する

## 切替手順（分割版 ⇔ 単一版）

1. 現在使わない側の `.gs` をGASプロジェクトから外す  
   - 分割版にする場合: `all_in_one.gs` を外す  
   - 単一版にする場合: `00_constants.gs`〜`06_utils_triggers.gs` を外す
2. `appsscript.json` は共通なのでそのまま残す
3. `listTriggers()` を実行し、トリガー状態を確認する
4. 必要に応じて `deleteAllTriggers()` → `setupAllTriggers()` を再実行する
5. `validateConfig()` を実行して設定漏れがないことを確認する

## 運用フロー

1. `syncCalendarToCourseMaster()`（30分毎）  
   研修カレンダーからMeet付きイベントをコースマスタへ登録
2. `fetchAllPendingMeetLogs()`（毎日3:00）  
   受講ログを取得して参加履歴へ反映
3. `runDailyCompletion()`（毎日4:00）  
   修了判定を行い、対象者に修了証を発行

## 補足

- 設定値はスプレッドシートの「設定」シートから取得します。
- API遅延・一時障害時は `notifyAdmin()` で管理者に通知します。
- 修了証の再発行は `reissueUnissuedCertificates()` で実施できます。
