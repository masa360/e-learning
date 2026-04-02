/**
 * @fileoverview ユーティリティ＆トリガー管理
 * @description 全スクリプト共通のユーティリティ関数と、
 *              システム全体のトリガーを一括設定・管理する関数を定義する。
 */

// ============================================================
// 共通ユーティリティ
// ============================================================

/**
 * 設定シートから指定キーの値を取得する。
 * 全スクリプトから参照する共通関数。
 *
 * @param {string} key CFG定数で指定するキー名
 * @returns {string} 設定値（空欄なら空文字を返す）
 * @throws {Error} キーが設定シートに存在しない場合
 *
 * @example
 * const folderId = getConfig(CFG.CERT_OUTPUT_FOLDER_ID);
 */
function getConfig(key) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.CONFIG);
  if (!sheet) throw new Error('「設定」シートが見つかりません。initSystem() を実行してください。');

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) {
      return String(data[i][1]).trim();
    }
  }
  throw new Error(`設定キー "${key}" が見つかりません。「設定」シートを確認してください。`);
}

/**
 * 管理者にエラー通知メールを送信する。
 * エラーハンドラから呼び出す共通関数。
 * 管理者メールが未設定の場合はログのみ出力してエラーにしない。
 *
 * @param {string} subject メール件名
 * @param {string} body    メール本文
 *
 * @example
 * notifyAdmin('[eラーニング] ログ取得エラー', 'コース: XXX でエラーが発生しました。');
 */
function notifyAdmin(subject, body) {
  try {
    const adminEmail = getConfig(CFG.ADMIN_EMAIL);
    if (!adminEmail) { Logger.log(`管理者通知スキップ（ADMIN_EMAIL未設定）: ${subject}`); return; }
    GmailApp.sendEmail(adminEmail, subject, body, { name: 'eラーニングシステム（自動通知）' });
    Logger.log(`管理者通知送信: ${subject}`);
  } catch (e) {
    Logger.log(`管理者通知送信失敗: ${e.message}`);
  }
}

// ============================================================
// トリガー管理
// ============================================================

/**
 * システム全体のトリガーを一括設定する。
 * 初回セットアップ時と、トリガーが消えてしまった場合に手動実行する。
 * 既存の重複トリガーは削除してから新規作成する（冪等）。
 *
 * 設定されるトリガー:
 *   - syncCalendarToCourseMaster : 30分毎（カレンダー→コースマスタ同期）
 *   - fetchAllPendingMeetLogs    : 毎日 3:00（Meetログ取得）
 *   - runDailyCompletion         : 毎日 4:00（修了判定・修了証発行）
 *
 * @example
 * setupAllTriggers(); // GASエディタから手動実行
 */
function setupAllTriggers() {
  // まず既存の同名トリガーをすべて削除（重複防止）
  _deleteTriggersFor('syncCalendarToCourseMaster');
  _deleteTriggersFor('fetchAllPendingMeetLogs');
  _deleteTriggersFor('runDailyCompletion');

  // ① カレンダー同期: 30分毎
  ScriptApp.newTrigger('syncCalendarToCourseMaster')
    .timeBased()
    .everyMinutes(30)
    .create();

  // ② Meetログ取得: 毎日 3:00〜4:00（GASは時間帯で指定）
  ScriptApp.newTrigger('fetchAllPendingMeetLogs')
    .timeBased()
    .atHour(3)
    .everyDays(1)
    .create();

  // ③ 修了判定・修了証発行: 毎日 4:00〜5:00（ログ取得の後に実行）
  ScriptApp.newTrigger('runDailyCompletion')
    .timeBased()
    .atHour(4)
    .everyDays(1)
    .create();

  Logger.log('✅ トリガー設定完了');
  _listTriggers();

  SpreadsheetApp.getUi().alert(
    '✅ トリガー設定完了\n\n' +
    '・カレンダー同期: 30分毎\n' +
    '・Meetログ取得: 毎日 3:00\n' +
    '・修了判定: 毎日 4:00\n\n' +
    'GASエディタの「トリガー」画面でも確認できます。'
  );
}

/**
 * 全トリガーを削除する（システムリセット用）
 * 手動実行専用。削除後は setupAllTriggers() で再設定する。
 *
 * @example
 * deleteAllTriggers(); // 全削除後、setupAllTriggers() で再設定
 */
function deleteAllTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('✅ 全トリガー削除完了');
}

/**
 * 現在設定中のトリガー一覧をログに出力する（確認用）
 *
 * @example
 * listTriggers(); // ログで確認
 */
function listTriggers() {
  _listTriggers();
}

/**
 * 指定関数名のトリガーをすべて削除する（内部用）
 * @param {string} funcName 関数名
 */
function _deleteTriggersFor(funcName) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === funcName)
    .forEach(t => {
      ScriptApp.deleteTrigger(t);
      Logger.log(`削除: ${funcName}`);
    });
}

/**
 * トリガー一覧をログに出力する（内部用）
 */
function _listTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  Logger.log(`--- 設定中のトリガー (${triggers.length}件) ---`);
  triggers.forEach(t => {
    Logger.log(`  ${t.getHandlerFunction()} / タイプ: ${t.getTriggerSource()}`);
  });
}

// ============================================================
// appsscript.json に追記が必要な設定（参考）
// GASエディタ > プロジェクトの設定 > appsscript.json を表示 でコピーする
// ============================================================
/*
{
  "timeZone": "Asia/Tokyo",
  "dependencies": {
    "enabledAdvancedServices": [
      {
        "userSymbol": "AdminReports",
        "version": "reports_v1",
        "serviceId": "admin"
      },
      {
        "userSymbol": "Calendar",
        "version": "v3",
        "serviceId": "calendar"
      }
    ]
  },
  "oauthScopes": [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/calendar.readonly",
    "https://www.googleapis.com/auth/admin.reports.audit.readonly",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/documents",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/script.external_request"
  ],
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8"
}
*/

// ============================================================
// 動作確認用テスト関数（開発・デバッグ時に手動実行）
// ============================================================

/**
 * 設定シートの全キーが入力済みか確認する
 *
 * @example
 * validateConfig(); // 設定漏れチェック
 */
function validateConfig() {
  const requiredKeys = [
    CFG.CERT_TEMPLATE_DOC_ID,
    CFG.CERT_OUTPUT_FOLDER_ID,
    CFG.REC_FOLDER_ID,
    CFG.TRAINING_CALENDAR_ID,
    CFG.ADMIN_EMAIL,
    CFG.CUSTOMER_ID,
  ];

  const errors = [];
  requiredKeys.forEach(key => {
    try {
      const val = getConfig(key);
      if (!val) errors.push(`⚠️  ${key}: 未入力`);
      else Logger.log(`✅ ${key}: 設定済み`);
    } catch (e) {
      errors.push(`❌ ${key}: キーが見つかりません`);
    }
  });

  if (errors.length > 0) {
    const msg = '設定漏れがあります:\n' + errors.join('\n');
    Logger.log(msg);
    SpreadsheetApp.getUi().alert(msg);
  } else {
    SpreadsheetApp.getUi().alert('✅ 全設定が入力済みです。');
  }
}

/**
 * 受講者マスタの先頭1件で修了証発行のドライランを実行する。
 * テンプレート・フォルダの設定確認に使う。実際にメールは送信されない。
 *
 * @example
 * dryRunCertificate(); // メール送信なしで動作確認
 */
function dryRunCertificate() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('受講者マスタが空です'); return; }

  const row = sheet.getRange(2, 1, 1, 6).getValues()[0];
  const member = {
    empNo: String(row[C_MEMBER.EMP_NO - 1]),
    name:  String(row[C_MEMBER.NAME - 1]),
    email: String(row[C_MEMBER.EMAIL - 1]),
    dept:  String(row[C_MEMBER.DEPT - 1]),
  };
  const course = { id: 'TEST-001', name: 'テストコース（ドライラン）', reqMin: 600 };
  const completeDate = new Date();

  Logger.log(`ドライラン対象: ${member.name} (${member.email})`);

  const templateDocId = getConfig(CFG.CERT_TEMPLATE_DOC_ID);
  const folderId      = getConfig(CFG.CERT_OUTPUT_FOLDER_ID);

  const fileName  = `【DRY_RUN】修了証_${member.name}_${Utilities.formatDate(completeDate,'Asia/Tokyo','yyyyMMdd')}`;
  const copiedDoc = _copyTemplate(templateDocId, fileName, folderId);
  _fillPlaceholders(copiedDoc, member, course, completeDate);
  const pdfFile = _exportAsPdf(copiedDoc, fileName, folderId);
  DriveApp.getFileById(copiedDoc.getId()).setTrashed(true);

  Logger.log(`✅ ドライラン完了。PDF URL: ${pdfFile.getUrl()}`);
  SpreadsheetApp.getUi().alert(
    `✅ ドライラン完了\n対象: ${member.name}\nPDF: ${pdfFile.getUrl()}\n\n※メールは送信していません。`
  );
}
