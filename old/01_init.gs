/**
 * @fileoverview フェーズ1: スプレッドシート初期化
 * @description 新規スプレッドシートに全シートを作成し、
 *              ヘッダー・書式・入力規則・条件付き書式を設定する。
 *              initSystem() を一度だけ手動実行する。冪等設計（再実行しても安全）。
 */

/**
 * システム初期化エントリポイント
 * GASエディタから手動実行する。既存シートはスキップ。
 *
 * @example
 * initSystem(); // ← GASエディタの実行ボタンから呼び出す
 */
function initSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('=== eラーニングシステム 初期化開始 ===');

  _setupConfigSheet(ss);   // 設定を最初に（他シートの初期化で参照しないが慣例として）
  _setupCourseSheet(ss);
  _setupMemberSheet(ss);
  _setupAttendSheet(ss);
  _setupCompleteSheet(ss);
  _removeDefaultSheet(ss);

  Logger.log('=== 初期化完了 ===');
  SpreadsheetApp.getUi().alert(
    '✅ 初期化完了\n\n' +
    '次のステップ:\n' +
    '1. 「設定」シートの各IDを入力する\n' +
    '2. 修了証テンプレート（Googleドキュメント）を作成する\n' +
    '3. setupAllTriggers() を実行してトリガーを登録する'
  );
}

// ============================================================
// 各シート初期化
// ============================================================

/**
 * 設定シートを作成・設定する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function _setupConfigSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.CONFIG);
  if (_hasHeader(sheet)) return;

  // [キー, デフォルト値, 説明]
  const configs = [
    ['キー', '値', '説明'],
    [CFG.CERT_TEMPLATE_DOC_ID,  '', '修了証テンプレートのGoogleドキュメントID（URLの /d/xxxxx/ 部分）'],
    [CFG.CERT_OUTPUT_FOLDER_ID, '', '修了証PDF保存先フォルダのID'],
    [CFG.REC_FOLDER_ID,         '', '録画ファイル整理先フォルダのID'],
    [CFG.TRAINING_CALENDAR_ID,  '', '研修専用カレンダーのID（カレンダー設定 > カレンダーの統合で確認）'],
    [CFG.ADMIN_EMAIL,           '', 'エラー通知先の管理者メールアドレス'],
    [CFG.CUSTOMER_ID,           '', 'Google WorkspaceカスタマーID（管理コンソール > アカウント設定）'],
    [CFG.LOG_FETCH_DELAY_HOURS, '24', 'Meetログが揃うまでの待機時間（時間）。通常24〜48。'],
    [CFG.COMPLETE_NOTIFY_CC,    '', '修了証送信時のCC（カンマ区切り複数可、不要なら空欄）'],
  ];

  const dataRange = sheet.getRange(1, 1, configs.length, 3);
  dataRange.setValues(configs);

  // ヘッダー行
  sheet.getRange(1, 1, 1, 3)
    .setBackground('#434343').setFontColor('#ffffff')
    .setFontWeight('bold').setHorizontalAlignment('center');

  // キー列（A列）: 編集禁止の視覚的ヒント
  sheet.getRange(2, 1, configs.length - 1, 1)
    .setBackground('#f3f3f3').setFontColor('#555555');

  // 値列（B列）: 入力しやすい幅
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 320);
  sheet.setColumnWidth(3, 420);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.CONFIG} 設定完了`);
}

/**
 * コースマスタシートを作成・設定する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function _setupCourseSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.COURSE);
  if (_hasHeader(sheet)) return;

  const headers = [
    'コースID', 'コース名', 'Meetコード',
    '修了必要時間（分）', 'カレンダーイベントID', '研修開始日時', '研修終了日時',
    'ログ取得ステータス', 'ログ取得実行日時', '登録日時',
  ];
  _setHeaders(sheet, headers, '#1155cc');

  // 数値・日付書式
  sheet.getRange(2, C_COURSE.REQ_MIN,   1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COURSE.START_AT,  1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COURSE.END_AT,    1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COURSE.FETCHED_AT,1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COURSE.CREATED_AT,1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');

  // ログ取得ステータスのドロップダウン
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(Object.values(LOG_STATUS), true)
    .setAllowInvalid(false).build();
  sheet.getRange(2, C_COURSE.LOG_STATUS, 1000, 1).setDataValidation(statusRule);

  // ステータス別の条件付き書式（行全体を色分け）
  const rules = [];
  const allRange = sheet.getRange('A2:J1001');
  [
    { val: LOG_STATUS.FETCHED, bg: '#d9ead3' }, // 緑：完了
    { val: LOG_STATUS.ERROR,   bg: '#fce5cd' }, // オレンジ：エラー
    { val: LOG_STATUS.PENDING, bg: '#fff2cc' }, // 黄：未取得
  ].forEach(({ val, bg }) => {
    rules.push(
      SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied(`=$H2="${val}"`)
        .setBackground(bg)
        .setRanges([allRange]).build()
    );
  });
  sheet.setConditionalFormatRules(rules);

  // サンプル行（カレンダー連携前に構造確認用）
  sheet.getRange(2, 1, 1, 10).setValues([[
    'COURSE-001', '情報セキュリティ基礎', 'abc-defg-hij',
    600, '', new Date(), new Date(Date.now() + 3600000),
    LOG_STATUS.PENDING, '', new Date(),
  ]]);

  _setColumnWidths(sheet, [170, 200, 160, 120, 260, 140, 140, 120, 140, 140]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.COURSE} 設定完了`);
}

/**
 * 受講者マスタシートを作成・設定する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function _setupMemberSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.MEMBER);
  if (_hasHeader(sheet)) return;

  const headers = ['社員番号', '氏名', 'メールアドレス', '部署', '雇用区分', '有効フラグ'];
  _setHeaders(sheet, headers, '#38761d');

  // 雇用区分ドロップダウン
  const typeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['正社員', '契約社員'], true)
    .setAllowInvalid(false).build();
  sheet.getRange(2, C_MEMBER.TYPE, 1000, 1).setDataValidation(typeRule);

  // 有効フラグ チェックボックス
  sheet.getRange(2, C_MEMBER.ACTIVE, 1000, 1).insertCheckboxes();

  // 有効フラグ FALSE の行をグレーアウト
  const inactiveRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$F2=FALSE')
    .setFontColor('#aaaaaa').setBackground('#f3f3f3')
    .setRanges([sheet.getRange('A2:F1001')]).build();
  sheet.setConditionalFormatRules([inactiveRule]);

  // サンプル行
  sheet.getRange(2, 1, 1, 6).setValues([
    ['EMP-001', '山田 太郎', 'yamada@yourdomain.com', '営業部', '正社員', true]
  ]);

  _setColumnWidths(sheet, [120, 150, 250, 150, 100, 80]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.MEMBER} 設定完了`);
}

/**
 * 参加履歴シートを作成・設定する
 * Admin SDKから取得したMeetログを格納する。GASが自動書き込みするため手動編集は不要。
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function _setupAttendSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.ATTEND);
  if (_hasHeader(sheet)) return;

  const headers = [
    'ログID', 'コースID', 'コース名', '社員番号', '氏名',
    'メールアドレス', '入室日時', '退室日時', '参加時間（分）', '録画URL', '取得日時',
  ];
  _setHeaders(sheet, headers, '#b45f06');

  sheet.getRange(2, C_ATTEND.JOIN_AT,    1000, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  sheet.getRange(2, C_ATTEND.LEAVE_AT,   1000, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  sheet.getRange(2, C_ATTEND.DUR_MIN,    1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_ATTEND.FETCHED_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');

  // ログIDにノート説明
  sheet.getRange(1, C_ATTEND.LOG_ID)
    .setNote('ログID = コースID + メールアドレス + 入室時刻(ms) のSHA的なキー。重複挿入防止に使用。');

  _setColumnWidths(sheet, [220, 140, 180, 100, 120, 220, 150, 150, 90, 280, 130]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.ATTEND} 設定完了`);
}

/**
 * 修了管理シートを作成・設定する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function _setupCompleteSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.COMPLETE);
  if (_hasHeader(sheet)) return;

  const headers = [
    '社員番号', '氏名', 'メールアドレス', 'コースID', 'コース名',
    '累計受講時間（分）', '修了必要時間（分）', '修了日', '発行済みフラグ', '修了証URL', '最終更新日時',
  ];
  _setHeaders(sheet, headers, '#990000');

  sheet.getRange(2, C_COMPLETE.TOTAL_MIN,     1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COMPLETE.REQ_MIN,       1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COMPLETE.COMPLETE_DATE, 1000, 1).setNumberFormat('yyyy/MM/dd');
  sheet.getRange(2, C_COMPLETE.UPDATED_AT,    1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COMPLETE.ISSUED,        1000, 1).insertCheckboxes();

  // 条件付き書式：修了済み（累計≥必要時間）→緑、未発行→黄
  const rules = [
    // 修了＋発行済み → 緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2>=$G2,$I2=TRUE)')
      .setBackground('#d9ead3')
      .setRanges([sheet.getRange('A2:K1001')]).build(),
    // 修了＋未発行 → 黄（要対応）
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2>=$G2,$I2=FALSE)')
      .setBackground('#fff2cc')
      .setRanges([sheet.getRange('A2:K1001')]).build(),
  ];
  sheet.setConditionalFormatRules(rules);

  _setColumnWidths(sheet, [100, 130, 220, 140, 180, 120, 120, 100, 90, 280, 130]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.COMPLETE} 設定完了`);
}

// ============================================================
// ユーティリティ（初期化専用）
// ============================================================

/**
 * 指定名のシートを取得、なければ作成する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function _getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

/**
 * ヘッダー行が既に設定済みか確認（冪等制御）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {boolean}
 */
function _hasHeader(sheet) {
  const v = sheet.getRange(1, 1).getValue();
  return v !== '' && v !== null;
}

/**
 * ヘッダー行を設定し書式を適用する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string[]} headers
 * @param {string} bgColor CSSカラー
 */
function _setHeaders(sheet, headers, bgColor) {
  const r = sheet.getRange(1, 1, 1, headers.length);
  r.setValues([headers]);
  r.setBackground(bgColor)
   .setFontColor('#ffffff')
   .setFontWeight('bold')
   .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

/**
 * 各列の幅を配列で一括設定する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number[]} widths 各列の幅（ピクセル）
 */
function _setColumnWidths(sheet, widths) {
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

/**
 * デフォルトシート（シート1/Sheet1）を削除する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function _removeDefaultSheet(ss) {
  ['シート1', 'Sheet1'].forEach(name => {
    const s = ss.getSheetByName(name);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}
