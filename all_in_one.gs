/**
 * 次世代通信Eラーニング - オールインワン版
 * このファイルは既存の分割ファイル（00〜06）を1つにまとめたものです。
 * 分割版と同時運用すると関数重複になるため、GASに配置する際はどちらか一方を使ってください。
 */

/**
 * @fileoverview 全スクリプト共通定数定義
 * @description シート名・列インデックス・設定キーをここに集約する。
 *              列の追加・順序変更はこのファイルだけを修正すれば全体に反映される。
 */

// ============================================================
// シート名
// ============================================================
const SHEET = {
  COURSE: 'コースマスタ',
  MEMBER: '受講者マスタ',
  ATTEND: '参加履歴',
  COMPLETE: '修了管理',
  CONFIG: '設定',
  /** コース別の単元定義（進捗・申請説明用） */
  MODULE: '単元マスタ',
  /** 受講者×単元の完了記録 */
  MODULE_DONE: '単元完了',
  /** スクリプト起因の追記のみ（改ざん耐性の補助） */
  AUDIT: '監査ログ',
};

// ============================================================
// 列インデックス（1始まり = getRange の col 引数に直接使える）
// ============================================================

/** コースマスタ列 */
const C_COURSE = {
  ID: 1, // A コースID          例: COURSE-20240401-001
  NAME: 2, // B コース名
  MEET_CODE: 3, // C Meetコード        例: abc-defg-hij (URLの末尾部分)
  REQ_MIN: 4, // D 修了必要時間（分） 例: 600 (=10h)
  CAL_EVENT_ID: 5, // E カレンダーイベントID
  START_AT: 6, // F 研修開始日時
  END_AT: 7, // G 研修終了日時
  LOG_STATUS: 8, // H ログ取得ステータス PENDING/FETCHED/ERROR/SKIP
  FETCHED_AT: 9, // I ログ取得実行日時
  CREATED_AT: 10, // J 登録日時
  /** K 受講案内等の標準学習時間（分）。空欄時は D列と同一とみなす（申請・整合性チェック用） */
  STD_MIN: 11,
  /** L 標準学習時間の根拠（受講案内名・版・URL 等） */
  STD_DOC_REF: 12,
  /** M 申請用メモ（任意） */
  APPLY_NOTE: 13,
};

/** 受講者マスタ列 */
const C_MEMBER = {
  EMP_NO: 1, // A 社員番号
  NAME: 2, // B 氏名
  EMAIL: 3, // C メールアドレス（Google Workspaceアカウント）
  DEPT: 4, // D 部署
  TYPE: 5, // E 雇用区分 正社員/契約社員
  ACTIVE: 6, // F 有効フラグ TRUE/FALSE
};

/** 参加履歴列 */
const C_ATTEND = {
  LOG_ID: 1, // A ログID（重複防止キー）courseId_email_joinAtMs
  COURSE_ID: 2, // B コースID
  COURSE_NAME: 3, // C コース名
  EMP_NO: 4, // D 社員番号
  NAME: 5, // E 氏名
  EMAIL: 6, // F メールアドレス
  JOIN_AT: 7, // G 入室日時
  LEAVE_AT: 8, // H 退室日時
  DUR_MIN: 9, // I 参加時間（分）
  REC_URL: 10, // J 録画URL
  FETCHED_AT: 11, // K 取得日時
};

/** 修了管理列 */
const C_COMPLETE = {
  EMP_NO: 1, // A 社員番号
  NAME: 2, // B 氏名
  EMAIL: 3, // C メールアドレス
  COURSE_ID: 4, // D コースID
  COURSE_NAME: 5, // E コース名
  TOTAL_MIN: 6, // F 累計受講時間（分）
  REQ_MIN: 7, // G 修了必要時間（分）
  COMPLETE_DATE: 8, // H 修了日（Date型）
  ISSUED: 9, // I 発行済みフラグ TRUE/FALSE
  CERT_URL: 10, // J 修了証Drive URL
  UPDATED_AT: 11, // K 最終更新日時
  /** L TRUE の行は runDailyCompletion で数値・修了日を更新しない（確定） */
  LOCKED: 12,
  /** M 修了証メール送信日時（スクリプトが送信成功時に記録） */
  CERT_MAIL_SENT_AT: 13,
  /** N 理解度チェック等のメモ（任意・手入力または別運用） */
  QUIZ_NOTE: 14,
};

/** 単元マスタ列 */
const C_MOD = {
  COURSE_ID: 1,
  MODULE_ID: 2,
  MODULE_NAME: 3,
  EST_MIN: 4,
  SORT: 5,
};

/** 単元完了列 */
const C_MOD_DONE = {
  LOG_ID: 1,
  COURSE_ID: 2,
  MODULE_ID: 3,
  EMAIL: 4,
  EMP_NO: 5,
  DONE_AT: 6,
  NOTE: 7,
};

// ============================================================
// ログ取得ステータス定数
// ============================================================
const LOG_STATUS = {
  PENDING: 'PENDING', // 研修終了待ち or ログ未取得
  FETCHED: 'FETCHED', // ログ取得完了
  ERROR: 'ERROR', // 取得エラー（管理者に通知済み）
  SKIP: 'SKIP', // 参加者0人など取得不要と判断
};

// ============================================================
// 設定シートのキー名（CFG.xxx で参照）
// ============================================================
const CFG = {
  CERT_TEMPLATE_DOC_ID: 'CERT_TEMPLATE_DOC_ID', // 修了証テンプレートのDocumentID
  CERT_OUTPUT_FOLDER_ID: 'CERT_OUTPUT_FOLDER_ID', // 修了証PDF保存先フォルダID
  REC_FOLDER_ID: 'REC_FOLDER_ID', // 録画保存先フォルダID
  TRAINING_CALENDAR_ID: 'TRAINING_CALENDAR_ID', // 研修専用カレンダーID
  ADMIN_EMAIL: 'ADMIN_EMAIL', // 管理者メール（エラー通知先）
  CUSTOMER_ID: 'CUSTOMER_ID', // Google WorkspaceカスタマーID
  LOG_FETCH_DELAY_HOURS: 'LOG_FETCH_DELAY_HOURS', // Meetログが揃うまでの待機時間（時）デフォルト24
  COMPLETE_NOTIFY_CC: 'COMPLETE_NOTIFY_CC', // 修了証送信CC（カンマ区切り）
  /** 任意。設定すると申請パッケージ用スプレッドシートをこのフォルダに移動する */
  EXPORT_FOLDER_ID: 'EXPORT_FOLDER_ID',
  /** TRUE のとき、単元マスタに行があるコースは「全単元完了」がないと修了にしない */
  REQUIRE_ALL_MODULES: 'REQUIRE_ALL_MODULES',
};

// ============================================================
// スクリプトプロパティキー（機密情報・IDはここで管理）
// ScriptApp.getScriptProperties().setProperty(PROP.xxx, 値) で設定
// ============================================================
const PROP = {
  CAL_SYNC_TOKEN: 'CAL_SYNC_TOKEN', // カレンダー差分同期トークン
  // 将来外部APIキー追加はここへ
};

// ============================================================
// 修了証テンプレートのプレースホルダ文字列
// Googleドキュメントテンプレート内で {{氏名}} のように使う
// ============================================================
const PLACEHOLDER = {
  NAME: '{{氏名}}',
  COURSE_NAME: '{{コース名}}',
  COMPLETE_DATE: '{{修了日}}',
  EMP_NO: '{{社員番号}}',
  DEPT: '{{部署}}',
  ISSUE_DATE: '{{発行日}}',
};

/**
 * @fileoverview フェーズ1: スプレッドシート初期化
 * @description 新規スプレッドシートに全シートを作成し、
 *              ヘッダー・書式・入力規則・条件付き書式を設定する。
 *              initSystem() を一度だけ手動実行する。冪等設計（再実行しても安全）。
 */

/**
 * システム初期化エントリポイント
 * GASエディタから手動実行する。既存シートはスキップ。
 */
function initSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('=== eラーニングシステム 初期化開始 ===');

  _setupConfigSheet(ss);
  _setupCourseSheet(ss);
  _setupMemberSheet(ss);
  _setupAttendSheet(ss);
  _setupCompleteSheet(ss);
  _setupModuleMasterSheet(ss);
  _setupModuleDoneSheet(ss);
  _setupAuditSheet(ss);
  _removeDefaultSheet(ss);

  Logger.log('=== 初期化完了 ===');
  SpreadsheetApp.getUi().alert(
    '✅ 初期化完了\n\n' +
      '次のステップ:\n' +
      '1. 「設定」シートの各IDを入力する\n' +
      '2. 修了証テンプレート（Googleドキュメント）を作成する\n' +
      '3. setupAllTriggers() を実行してトリガーを登録する\n' +
      '4. 助成金申請用の一覧出力は、シートを開き直して「申請・エクスポート」メニューから実行'
  );
}

function _setupConfigSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.CONFIG);
  if (_hasHeader(sheet)) return;

  const configs = [
    ['キー', '値', '説明'],
    [CFG.CERT_TEMPLATE_DOC_ID, '', '修了証テンプレートのGoogleドキュメントID（URLの /d/xxxxx/ 部分）'],
    [CFG.CERT_OUTPUT_FOLDER_ID, '', '修了証PDF保存先フォルダのID'],
    [CFG.REC_FOLDER_ID, '', '録画ファイル整理先フォルダのID'],
    [CFG.TRAINING_CALENDAR_ID, '', '研修専用カレンダーのID（カレンダー設定 > カレンダーの統合で確認）'],
    [CFG.ADMIN_EMAIL, '', 'エラー通知先の管理者メールアドレス'],
    [CFG.CUSTOMER_ID, '', 'Google WorkspaceカスタマーID（管理コンソール > アカウント設定）'],
    [CFG.LOG_FETCH_DELAY_HOURS, '24', 'Meetログが揃うまでの待機時間（時間）。通常24〜48。'],
    [CFG.COMPLETE_NOTIFY_CC, '', '修了証送信時のCC（カンマ区切り複数可、不要なら空欄）'],
    [CFG.EXPORT_FOLDER_ID, '', '任意。申請パッケージ出力スプレッドシートの保存先フォルダID（空欄＝マイドライブ直下）'],
    [CFG.REQUIRE_ALL_MODULES, 'FALSE', 'TRUE のとき、単元マスタに定義があるコースは全単元の「単元完了」がないと修了にしない'],
  ];

  const dataRange = sheet.getRange(1, 1, configs.length, 3);
  dataRange.setValues(configs);

  sheet.getRange(1, 1, 1, 3).setBackground('#434343').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(2, 1, configs.length - 1, 1).setBackground('#f3f3f3').setFontColor('#555555');
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 320);
  sheet.setColumnWidth(3, 420);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.CONFIG} 設定完了`);
}

function _setupCourseSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.COURSE);
  if (_hasHeader(sheet)) return;

  const headers = [
    'コースID',
    'コース名',
    'Meetコード',
    '修了必要時間（分）',
    'カレンダーイベントID',
    '研修開始日時',
    '研修終了日時',
    'ログ取得ステータス',
    'ログ取得実行日時',
    '登録日時',
    '標準学習時間（分）',
    '標準学習根拠（受講案内等）',
    '申請用メモ',
  ];
  _setHeaders(sheet, headers, '#1155cc');

  sheet.getRange(2, C_COURSE.REQ_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COURSE.STD_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COURSE.START_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COURSE.END_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COURSE.FETCHED_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COURSE.CREATED_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');

  const statusRule = SpreadsheetApp.newDataValidation().requireValueInList(Object.values(LOG_STATUS), true).setAllowInvalid(false).build();
  sheet.getRange(2, C_COURSE.LOG_STATUS, 1000, 1).setDataValidation(statusRule);

  const rules = [];
  const allRange = sheet.getRange('A2:M1001');
  [
    { val: LOG_STATUS.FETCHED, bg: '#d9ead3' },
    { val: LOG_STATUS.ERROR, bg: '#fce5cd' },
    { val: LOG_STATUS.PENDING, bg: '#fff2cc' },
  ].forEach(({ val, bg }) => {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=$H2="${val}"`).setBackground(bg).setRanges([allRange]).build());
  });
  sheet.setConditionalFormatRules(rules);

  sheet
    .getRange(2, 1, 1, C_COURSE.APPLY_NOTE)
    .setValues([['COURSE-001', '情報セキュリティ基礎', 'abc-defg-hij', 600, '', new Date(), new Date(Date.now() + 3600000), LOG_STATUS.PENDING, '', new Date(), '', '', '']]);

  _setColumnWidths(sheet, [170, 200, 160, 120, 260, 140, 140, 120, 140, 140, 110, 220, 160]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.COURSE} 設定完了`);
}

function _setupMemberSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.MEMBER);
  if (_hasHeader(sheet)) return;

  const headers = ['社員番号', '氏名', 'メールアドレス', '部署', '雇用区分', '有効フラグ'];
  _setHeaders(sheet, headers, '#38761d');

  const typeRule = SpreadsheetApp.newDataValidation().requireValueInList(['正社員', '契約社員'], true).setAllowInvalid(false).build();
  sheet.getRange(2, C_MEMBER.TYPE, 1000, 1).setDataValidation(typeRule);
  sheet.getRange(2, C_MEMBER.ACTIVE, 1000, 1).insertCheckboxes();

  const inactiveRule = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$F2=FALSE').setFontColor('#aaaaaa').setBackground('#f3f3f3').setRanges([sheet.getRange('A2:F1001')]).build();
  sheet.setConditionalFormatRules([inactiveRule]);

  sheet.getRange(2, 1, 1, 6).setValues([['EMP-001', '山田 太郎', 'yamada@yourdomain.com', '営業部', '正社員', true]]);
  _setColumnWidths(sheet, [120, 150, 250, 150, 100, 80]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.MEMBER} 設定完了`);
}

function _setupAttendSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.ATTEND);
  if (_hasHeader(sheet)) return;

  const headers = ['ログID', 'コースID', 'コース名', '社員番号', '氏名', 'メールアドレス', '入室日時', '退室日時', '参加時間（分）', '録画URL', '取得日時'];
  _setHeaders(sheet, headers, '#b45f06');

  sheet.getRange(2, C_ATTEND.JOIN_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  sheet.getRange(2, C_ATTEND.LEAVE_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  sheet.getRange(2, C_ATTEND.DUR_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_ATTEND.FETCHED_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(1, C_ATTEND.LOG_ID).setNote('ログID = コースID + メールアドレス + 入室時刻(ms) のSHA的なキー。重複挿入防止に使用。');

  _setColumnWidths(sheet, [220, 140, 180, 100, 120, 220, 150, 150, 90, 280, 130]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.ATTEND} 設定完了`);
}

function _setupCompleteSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.COMPLETE);
  if (_hasHeader(sheet)) return;

  const headers = [
    '社員番号',
    '氏名',
    'メールアドレス',
    'コースID',
    'コース名',
    '累計受講時間（分）',
    '修了必要時間（分）',
    '修了日',
    '発行済みフラグ',
    '修了証URL',
    '最終更新日時',
    '確定（自動更新停止）',
    '修了証メール送信日時',
    '理解度チェックメモ',
  ];
  _setHeaders(sheet, headers, '#990000');

  sheet.getRange(2, C_COMPLETE.TOTAL_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COMPLETE.REQ_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_COMPLETE.COMPLETE_DATE, 1000, 1).setNumberFormat('yyyy/MM/dd');
  sheet.getRange(2, C_COMPLETE.UPDATED_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COMPLETE.CERT_MAIL_SENT_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COMPLETE.ISSUED, 1000, 1).insertCheckboxes();
  sheet.getRange(2, C_COMPLETE.LOCKED, 1000, 1).insertCheckboxes();

  sheet.getRange(1, C_COMPLETE.LOCKED).setNote('チェックすると、この行は自動集計で上書きされません（申請確定後など）。');
  sheet.getRange(1, C_COMPLETE.QUIZ_NOTE).setNote('例：理解度テスト 80点・2025/04/01 など。運用に合わせて手入力。');

  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F2>=$G2,$I2=TRUE)').setBackground('#d9ead3').setRanges([sheet.getRange('A2:N1001')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F2>=$G2,$I2=FALSE)').setBackground('#fff2cc').setRanges([sheet.getRange('A2:N1001')]).build(),
  ];
  sheet.setConditionalFormatRules(rules);

  _setColumnWidths(sheet, [100, 130, 220, 140, 180, 120, 120, 100, 90, 240, 130, 100, 150, 160]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.COMPLETE} 設定完了`);
}

function _setupModuleMasterSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.MODULE);
  if (_hasHeader(sheet)) return;

  const headers = ['コースID', '単元ID', '単元名', '想定所要（分）', '表示順'];
  _setHeaders(sheet, headers, '#674ea7');
  sheet.getRange(2, C_MOD.EST_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet.getRange(2, C_MOD.SORT, 1000, 1).setNumberFormat('0');
  sheet.getRange(1, C_MOD.COURSE_ID).setNote('このコースに紐づく単元。行が無いコースは単元要件なしとみなします。');
  _setColumnWidths(sheet, [140, 100, 260, 100, 70]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.MODULE} 設定完了`);
}

function _setupModuleDoneSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.MODULE_DONE);
  if (_hasHeader(sheet)) return;

  const headers = ['ログID', 'コースID', '単元ID', 'メールアドレス', '社員番号', '完了日時', '備考'];
  _setHeaders(sheet, headers, '#351c75');
  sheet.getRange(2, C_MOD_DONE.DONE_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(1, C_MOD_DONE.LOG_ID).setNote('重複防止用。例: コースID_単元ID_メールの小文字_完了日時ms');
  _setColumnWidths(sheet, [220, 120, 80, 220, 100, 140, 160]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.MODULE_DONE} 設定完了`);
}

function _setupAuditSheet(ss) {
  const sheet = _getOrCreateSheet(ss, SHEET.AUDIT);
  if (_hasHeader(sheet)) return;

  const headers = ['発生日時', '実行者', 'アクション', '詳細', '対象シート', '行・補足'];
  _setHeaders(sheet, headers, '#666666');
  sheet.getRange(2, 1, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  _setColumnWidths(sheet, [150, 200, 160, 420, 130, 160]);
  sheet.setFrozenRows(1);
  Logger.log(`✅ ${SHEET.AUDIT} 設定完了`);
}

/**
 * 監査ログシートを用意する（未作成なら作成）
 */
function _ensureAuditSheet(ss) {
  let sheet = ss.getSheetByName(SHEET.AUDIT);
  if (!sheet) sheet = ss.insertSheet(SHEET.AUDIT);
  if (!_hasHeader(sheet)) {
    const headers = ['発生日時', '実行者', 'アクション', '詳細', '対象シート', '行・補足'];
    _setHeaders(sheet, headers, '#666666');
    sheet.getRange(2, 1, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
    _setColumnWidths(sheet, [150, 200, 160, 420, 130, 160]);
  }
  return sheet;
}

/**
 * スクリプトから追記する監査ログ（手動編集は別途シート履歴で管理）
 */
function _appendAuditLog(ss, action, detail, targetSheet, rowHint) {
  try {
    const sh = _ensureAuditSheet(ss);
    let actor = 'system';
    try {
      const u = Session.getActiveUser().getEmail();
      if (u) actor = u;
    } catch (e) {
      /* トリガー・権限なし実行 */
    }
    sh.appendRow([new Date(), actor, String(action), String(detail), targetSheet || '', rowHint || '']);
  } catch (e) {
    Logger.log(`監査ログ失敗: ${e.message}`);
  }
}

function _requireAllModulesEnabled(ss) {
  const v = _getConfigValueOptional(ss, CFG.REQUIRE_ALL_MODULES).toUpperCase();
  return v === 'TRUE' || v === '1' || v === 'はい';
}

function _getModuleIdsForCourse(ss, courseId) {
  const sheet = ss.getSheetByName(SHEET.MODULE);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, C_MOD.SORT).getValues();
  const ids = [];
  rows.forEach(row => {
    const cid = String(row[C_MOD.COURSE_ID - 1]).trim();
    if (cid !== courseId) return;
    const mid = String(row[C_MOD.MODULE_ID - 1]).trim();
    if (mid) ids.push(mid);
  });
  return ids;
}

function _getCompletedModuleIdsForUser(ss, courseId, emailLower) {
  const sheet = ss.getSheetByName(SHEET.MODULE_DONE);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, C_MOD_DONE.NOTE).getValues();
  const done = new Set();
  rows.forEach(row => {
    const cid = String(row[C_MOD_DONE.COURSE_ID - 1]).trim();
    const em = String(row[C_MOD_DONE.EMAIL - 1]).trim().toLowerCase();
    if (cid !== courseId || em !== emailLower) return;
    const mid = String(row[C_MOD_DONE.MODULE_ID - 1]).trim();
    if (mid) done.add(mid);
  });
  return done;
}

/**
 * REQUIRE_ALL_MODULES が有効かつ単元定義があるときだけ、全単元完了を要請する。
 */
function _allRequiredModulesCompleted(ss, courseId, email) {
  if (!_requireAllModulesEnabled(ss)) return true;
  const required = _getModuleIdsForCourse(ss, courseId);
  if (required.length === 0) return true;
  const done = _getCompletedModuleIdsForUser(ss, courseId, email.trim().toLowerCase());
  return required.every(id => done.has(id));
}

/**
 * 既存「修了管理」に L〜N 列（確定・メール送信日時・理解度メモ）を追加する
 */
function upgradeCompleteManagementColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.COMPLETE);
  if (!sheet) {
    try {
      SpreadsheetApp.getUi().alert('修了管理シートがありません。');
    } catch (e) {
      Logger.log('修了管理シートがありません。');
    }
    return;
  }

  const l1 = sheet.getRange(1, C_COMPLETE.LOCKED).getValue();
  if (!l1 || String(l1).trim() === '') {
    sheet.getRange(1, C_COMPLETE.LOCKED, 1, C_COMPLETE.QUIZ_NOTE).setValues([['確定（自動更新停止）', '修了証メール送信日時', '理解度チェックメモ']]);
    sheet
      .getRange(1, C_COMPLETE.LOCKED, 1, C_COMPLETE.QUIZ_NOTE)
      .setBackground('#990000')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
  }

  sheet.getRange(2, C_COMPLETE.CERT_MAIL_SENT_AT, 1000, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  sheet.getRange(2, C_COMPLETE.LOCKED, 1000, 1).insertCheckboxes();
  sheet.getRange(1, C_COMPLETE.LOCKED).setNote('チェックすると、この行は自動集計で上書きされません（申請確定後など）。');
  sheet.getRange(1, C_COMPLETE.QUIZ_NOTE).setNote('例：理解度テスト 80点・2025/04/01 など。');

  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F2>=$G2,$I2=TRUE)').setBackground('#d9ead3').setRanges([sheet.getRange('A2:N1001')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F2>=$G2,$I2=FALSE)').setBackground('#fff2cc').setRanges([sheet.getRange('A2:N1001')]).build(),
  ];
  sheet.setConditionalFormatRules(rules);

  const msg = '修了管理の L〜N 列を確認しました。';
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 単元・監査ログ・修了管理拡張をまとめて用意する（既存ブック向け）
 */
function upgradeEnhancementSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  _setupModuleMasterSheet(ss);
  _setupModuleDoneSheet(ss);
  _setupAuditSheet(ss);
  upgradeCompleteManagementColumns();
  const msg = '単元マスタ・単元完了・監査ログ・修了管理(L〜N)を用意しました。設定に REQUIRE_ALL_MODULES を追加する場合は手動で行を足してください。';
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

function _getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function _hasHeader(sheet) {
  const v = sheet.getRange(1, 1).getValue();
  return v !== '' && v !== null;
}

function _setHeaders(sheet, headers, bgColor) {
  const r = sheet.getRange(1, 1, 1, headers.length);
  r.setValues([headers]);
  r.setBackground(bgColor).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

function _setColumnWidths(sheet, widths) {
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

function _removeDefaultSheet(ss) {
  ['シート1', 'Sheet1'].forEach(name => {
    const s = ss.getSheetByName(name);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

/**
 * @fileoverview フェーズ2: カレンダー同期
 */
function syncCalendarToCourseMaster() {
  const calendarId = getConfig(CFG.TRAINING_CALENDAR_ID);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const courseSheet = ss.getSheetByName(SHEET.COURSE);

  Logger.log('カレンダー同期開始');
  const { events, nextSyncToken } = _fetchCalendarEventsDelta(calendarId);
  Logger.log(`取得イベント数: ${events.length}`);

  if (events.length === 0) {
    Logger.log('差分なし。終了。');
    return;
  }

  const existingEventIds = _getExistingCalendarEventIds(courseSheet);
  let registered = 0;
  let skipped = 0;

  events.forEach(event => {
    if (event.status === 'cancelled') return;
    const meetCode = _extractMeetCode(event);
    if (!meetCode) {
      skipped++;
      return;
    }
    if (existingEventIds.has(event.id)) {
      Logger.log(`スキップ（既登録）: ${event.summary}`);
      skipped++;
      return;
    }

    const courseId = _generateCourseId(event.start);
    const startAt = new Date(event.start.dateTime || event.start.date);
    const endAt = new Date(event.end.dateTime || event.end.date);

    courseSheet.appendRow([
      courseId,
      event.summary || '（タイトル未設定）',
      meetCode,
      600,
      event.id,
      startAt,
      endAt,
      LOG_STATUS.PENDING,
      '',
      new Date(),
      '',
      '',
      '',
    ]);
    Logger.log(`登録: [${courseId}] ${event.summary || '（タイトル未設定）'} / Meet: ${meetCode}`);
    registered++;
  });

  if (nextSyncToken) {
    PropertiesService.getScriptProperties().setProperty(PROP.CAL_SYNC_TOKEN, nextSyncToken);
  }

  Logger.log(`カレンダー同期完了 - 登録: ${registered}件, スキップ: ${skipped}件`);
}

function _fetchCalendarEventsDelta(calendarId, retried) {
  const props = PropertiesService.getScriptProperties();
  const storedToken = props.getProperty(PROP.CAL_SYNC_TOKEN);
  const params = {
    maxResults: 500,
    singleEvents: true,
    orderBy: 'startTime',
  };

  if (storedToken) {
    params.syncToken = storedToken;
  } else {
    params.timeMin = new Date(Date.now() - 30 * 86400000).toISOString();
    params.timeMax = new Date(Date.now() + 180 * 86400000).toISOString();
  }

  const allEvents = [];
  let pageToken = null;
  let nextSyncToken = null;

  try {
    do {
      if (pageToken) params.pageToken = pageToken;
      const response = Calendar.Events.list(calendarId, params);
      allEvents.push(...(response.items || []));
      pageToken = response.nextPageToken || null;
      nextSyncToken = response.nextSyncToken || nextSyncToken;
    } while (pageToken);
  } catch (e) {
    if (e.message && e.message.includes('410')) {
      Logger.log('syncToken 失効。全件再取得します。');
      props.deleteProperty(PROP.CAL_SYNC_TOKEN);
      if (retried === true) {
        throw new Error('syncTokenを再取得しても410エラーが継続しました。手動で再実行してください。');
      }
      return _fetchCalendarEventsDelta(calendarId, true);
    }
    throw e;
  }

  return { events: allEvents, nextSyncToken };
}

function _extractMeetCode(event) {
  const cd = event.conferenceData;
  if (cd && cd.entryPoints) {
    const videoEp = cd.entryPoints.find(ep => ep.entryPointType === 'video');
    if (videoEp && videoEp.uri) {
      const m = videoEp.uri.match(/meet\.google\.com\/([a-z]{3}-[a-z]{4}-[a-z]{3})/i);
      if (m) return m[1].toLowerCase();
    }
  }
  if (event.description) {
    const m = event.description.match(/meet\.google\.com\/([a-z]{3}-[a-z]{4}-[a-z]{3})/i);
    if (m) return m[1].toLowerCase();
  }
  return null;
}

function _getExistingCalendarEventIds(courseSheet) {
  const lastRow = courseSheet.getLastRow();
  if (lastRow < 2) return new Set();

  const ids = courseSheet.getRange(2, C_COURSE.CAL_EVENT_ID, lastRow - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
  return new Set(ids);
}

function _generateCourseId(start) {
  const d = new Date(start.dateTime || start.date);
  const dateStr = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyyMMdd');
  const seq = String(Date.now()).slice(-3);
  return `COURSE-${dateStr}-${seq}`;
}

/**
 * @fileoverview フェーズ3: Meet 参加ログ取得
 */
function fetchAllPendingMeetLogs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const courseSheet = ss.getSheetByName(SHEET.COURSE);
  const delayHours = Number(getConfig(CFG.LOG_FETCH_DELAY_HOURS)) || 24;
  const now = new Date();

  _appendAuditLog(ss, 'Meetログ取得開始', `待機時間 ${delayHours}h`, SHEET.COURSE, '');
  Logger.log(`=== Meetログ取得開始 (待機時間: ${delayHours}h) ===`);

  const courseData = _getPendingCourses(courseSheet, delayHours, now);
  Logger.log(`対象コース数: ${courseData.length}`);

  courseData.forEach(course => {
    try {
      _fetchAndSaveLogsForCourse(ss, courseSheet, course);
    } catch (e) {
      Logger.log(`ERROR [${course.id}]: ${e.message}`);
      _setCourseLogStatus(courseSheet, course.rowIndex, LOG_STATUS.ERROR, now);
      notifyAdmin(`[eラーニング] Meetログ取得エラー: ${course.name}`, `コースID: ${course.id}\nコース名: ${course.name}\nエラー: ${e.message}\n\nスタック:\n${e.stack}`);
      _appendAuditLog(ss, 'Meetログ取得エラー', `${course.id}: ${e.message}`, SHEET.COURSE, String(course.rowIndex));
    }
  });

  _appendAuditLog(ss, 'Meetログ取得完了', `評価対象コース数: ${courseData.length}`, SHEET.ATTEND, '');
  Logger.log('=== Meetログ取得完了 ===');
}

function _fetchAndSaveLogsForCourse(ss, courseSheet, course) {
  Logger.log(`取得開始: [${course.id}] ${course.name} / Meet: ${course.meetCode}`);
  const participants = _fetchMeetParticipants(course.meetCode, course.startAt, course.endAt);
  Logger.log(`  参加者数: ${participants.length}人`);

  if (participants.length === 0) {
    Logger.log(`  参加者なし → SKIP`);
    _setCourseLogStatus(courseSheet, course.rowIndex, LOG_STATUS.SKIP, new Date());
    return;
  }

  const memberMap = _getMemberEmailMap(ss);
  const attendSheet = ss.getSheetByName(SHEET.ATTEND);
  const existingLogIds = _getExistingLogIds(attendSheet);
  const recUrl = _findRecordingUrl(course);

  const newRows = [];
  participants.forEach(p => {
    const logId = _buildLogId(course.id, p.email, p.joinAt);
    if (existingLogIds.has(logId)) {
      Logger.log(`  重複スキップ: ${p.email}`);
      return;
    }

    const member = memberMap[p.email.toLowerCase()] || {};
    const durMin = Math.round(p.durationSec / 60);
    newRows.push([logId, course.id, course.name, member.empNo || '', member.name || p.displayName, p.email, p.joinAt, p.leaveAt, durMin, recUrl, new Date()]);
  });

  if (newRows.length > 0) {
    attendSheet.getRange(attendSheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    Logger.log(`  ${newRows.length}行 追記`);
    _appendAuditLog(ss, '参加履歴追記', `コース ${course.id} に ${newRows.length} 行`, SHEET.ATTEND, `コース行 ${course.rowIndex}`);
  }

  _setCourseLogStatus(courseSheet, course.rowIndex, LOG_STATUS.FETCHED, new Date());
  Logger.log(`  完了: [${course.id}]`);
}

function _fetchMeetParticipants(meetCode, courseStartAt, courseEndAt) {
  const searchStart = new Date(courseStartAt.getTime() - 3600000);
  const searchEnd = new Date(courseEndAt.getTime() + 172800000);
  const params = {
    eventName: 'call_ended',
    startTime: searchStart.toISOString(),
    endTime: searchEnd.toISOString(),
    maxResults: 1000,
  };

  const participants = [];
  let pageToken = null;
  do {
    if (pageToken) params.pageToken = pageToken;
    const resp = AdminReports.Activities.list('all', 'meet', params);
    const items = resp.items || [];

    items.forEach(activity => {
      (activity.events || []).forEach(event => {
        const p = _parseAdminParams(event.parameters);
        if ((p.meeting_code || '').toLowerCase() !== meetCode.toLowerCase()) return;

        const durationSec = parseInt(p.duration_seconds || 0, 10);
        if (durationSec <= 0) return;

        const leaveAt = new Date(activity.id.time);
        const joinAt = new Date(leaveAt.getTime() - durationSec * 1000);

        participants.push({
          email: activity.actor.email || '',
          displayName: p.display_name || activity.actor.email || '',
          joinAt,
          leaveAt,
          durationSec,
        });
      });
    });

    pageToken = resp.nextPageToken || null;
  } while (pageToken);

  return participants;
}

function _parseAdminParams(parameters) {
  if (!parameters) return {};
  return parameters.reduce((acc, param) => {
    const val =
      param.value !== undefined
        ? param.value
        : param.intValue !== undefined
          ? param.intValue
          : param.boolValue !== undefined
            ? param.boolValue
            : '';
    acc[param.name] = val;
    return acc;
  }, {});
}

function _findRecordingUrl(course) {
  try {
    const folderId = getConfig(CFG.REC_FOLDER_ID);
    if (!folderId) return '';
    const folder = DriveApp.getFolderById(folderId);
    const dateStr = Utilities.formatDate(course.startAt, 'Asia/Tokyo', 'yyyy-MM-dd');
    const files = folder.searchFiles(`title contains "Meet Recording" and title contains "${dateStr}" and mimeType contains "video"`);
    if (files.hasNext()) {
      const file = files.next();
      Logger.log(`  録画URL: ${file.getUrl()}`);
      return file.getUrl();
    }
  } catch (e) {
    Logger.log(`  録画検索エラー（スキップ）: ${e.message}`);
  }
  return '';
}

function _getPendingCourses(courseSheet, delayHours, now) {
  const lastRow = courseSheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = courseSheet.getRange(2, 1, lastRow - 1, C_COURSE.APPLY_NOTE).getValues();
  const courses = [];

  rows.forEach((row, i) => {
    const id = String(row[C_COURSE.ID - 1]).trim();
    const meetCode = String(row[C_COURSE.MEET_CODE - 1]).trim();
    const endAt = row[C_COURSE.END_AT - 1];
    const status = String(row[C_COURSE.LOG_STATUS - 1]).trim();

    if (!id || !meetCode) return;
    if (status !== LOG_STATUS.PENDING) return;
    if (!endAt || !(endAt instanceof Date)) return;

    const fetchableAfter = new Date(endAt.getTime() + delayHours * 3600000);
    if (now < fetchableAfter) {
      Logger.log(`スキップ（待機中）: [${id}] 取得可能: ${fetchableAfter.toLocaleString()}`);
      return;
    }

    courses.push({
      rowIndex: i + 2,
      id,
      name: String(row[C_COURSE.NAME - 1]),
      meetCode,
      reqMin: Number(row[C_COURSE.REQ_MIN - 1]) || 600,
      startAt: row[C_COURSE.START_AT - 1],
      endAt,
    });
  });

  return courses;
}

function _setCourseLogStatus(sheet, rowIndex, status, fetchedAt) {
  sheet.getRange(rowIndex, C_COURSE.LOG_STATUS).setValue(status);
  sheet.getRange(rowIndex, C_COURSE.FETCHED_AT).setValue(fetchedAt);
}

function _getMemberEmailMap(ss) {
  const sheet = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();

  return rows.reduce((map, row) => {
    const email = String(row[C_MEMBER.EMAIL - 1]).trim().toLowerCase();
    const active = row[C_MEMBER.ACTIVE - 1];
    if (email && active !== false) {
      map[email] = {
        empNo: String(row[C_MEMBER.EMP_NO - 1]),
        name: String(row[C_MEMBER.NAME - 1]),
        dept: String(row[C_MEMBER.DEPT - 1]),
      };
    }
    return map;
  }, {});
}

function _getExistingLogIds(attendSheet) {
  const lastRow = attendSheet.getLastRow();
  if (lastRow < 2) return new Set();
  return new Set(attendSheet.getRange(2, C_ATTEND.LOG_ID, lastRow - 1, 1).getValues().map(r => String(r[0])).filter(Boolean));
}

function _buildLogId(courseId, email, joinAt) {
  const ts = joinAt instanceof Date ? joinAt.getTime() : joinAt;
  return `${courseId}_${email.toLowerCase()}_${ts}`;
}

/**
 * @fileoverview フェーズ4: 受講時間累計・修了判定
 */
function runDailyCompletion() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    Logger.log('ロック取得失敗。別の実行が進行中の可能性があります。');
    return;
  }

  try {
    Logger.log('=== 修了判定開始 ===');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const members = _getActiveMembers(ss);
    const courses = _getAllCourses(ss);
    const attendLogs = _getAllAttendLogs(ss);
    const completeMap = _getCompleteMap(ss);

    Logger.log(`受講者: ${members.length}人 / コース: ${courses.length}件 / ログ: ${attendLogs.length}行`);
    if (members.length === 0 || courses.length === 0) {
      Logger.log('受講者またはコースが0件。終了。');
      return;
    }

    _appendAuditLog(ss, '修了判定開始', `受講者 ${members.length} / コース ${courses.length}`, SHEET.COMPLETE, '');

    const timeMap = _buildTimeMap(attendLogs);
    const newlyCompleted = [];
    const completeSheet = ss.getSheetByName(SHEET.COMPLETE);
    const modRequired = _requireAllModulesEnabled(ss);

    members.forEach(member => {
      courses.forEach(course => {
        const key = `${course.id}_${member.email.toLowerCase()}`;
        const totalMin = timeMap[key] || 0;
        const reqMin = course.reqMin;
        const mapKey = `${member.empNo}_${course.id}`;
        const existing = completeMap[mapKey];
        const modulesOk = _allRequiredModulesCompleted(ss, course.id, member.email);
        const timeOk = totalMin >= reqMin;
        const eligible = timeOk && modulesOk;

        if (!existing) {
          const completeDate = eligible ? new Date() : '';
          const issued = false;
          const row = [
            member.empNo,
            member.name,
            member.email,
            course.id,
            course.name,
            totalMin,
            reqMin,
            completeDate,
            issued,
            '',
            new Date(),
            false,
            '',
            '',
          ];
          completeSheet.appendRow(row);
          const newRowIndex = completeSheet.getLastRow();
          if (eligible) {
            newlyCompleted.push({ member, course, completeDate, rowIndex: newRowIndex });
            Logger.log(`🎓 初回修了: ${member.name} / ${course.name} (${totalMin}分)`);
          } else if (timeOk && modRequired && !modulesOk) {
            Logger.log(`⏳ 時間充足・単元未完了: ${member.name} / ${course.name} (${totalMin}分)`);
          }
        } else {
          if (existing.locked) {
            return;
          }

          const wasComplete = existing.completeDate !== '';
          const nowComplete = eligible;
          completeSheet.getRange(existing.rowIndex, C_COMPLETE.TOTAL_MIN).setValue(totalMin);
          completeSheet.getRange(existing.rowIndex, C_COMPLETE.UPDATED_AT).setValue(new Date());

          if (!wasComplete && nowComplete) {
            const completeDate = new Date();
            completeSheet.getRange(existing.rowIndex, C_COMPLETE.COMPLETE_DATE).setValue(completeDate);
            newlyCompleted.push({ member, course, completeDate, rowIndex: existing.rowIndex });
            Logger.log(`🎓 修了達成: ${member.name} / ${course.name} (${totalMin}分 / 必要: ${reqMin}分)`);
          } else if (!wasComplete && timeOk && modRequired && !modulesOk) {
            Logger.log(`⏳ 時間充足・単元未完了: ${member.name} / ${course.name}`);
          }
        }
      });
    });

    Logger.log(`新規修了者: ${newlyCompleted.length}人`);
    if (newlyCompleted.length > 0) {
      issueCertificatesForList(newlyCompleted);
    }
    _appendAuditLog(ss, '修了判定完了', `新規修了 ${newlyCompleted.length} 件`, SHEET.COMPLETE, '');
    Logger.log('=== 修了判定完了 ===');
  } finally {
    lock.releaseLock();
  }
}

function _getActiveMembers(ss) {
  const sheet = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet
    .getRange(2, 1, lastRow - 1, 6)
    .getValues()
    .filter(row => row[C_MEMBER.ACTIVE - 1] === true && String(row[C_MEMBER.EMAIL - 1]).trim())
    .map(row => ({
      empNo: String(row[C_MEMBER.EMP_NO - 1]).trim(),
      name: String(row[C_MEMBER.NAME - 1]).trim(),
      email: String(row[C_MEMBER.EMAIL - 1]).trim(),
      dept: String(row[C_MEMBER.DEPT - 1]).trim(),
      type: String(row[C_MEMBER.TYPE - 1]).trim(),
    }));
}

function _getAllCourses(ss) {
  const sheet = ss.getSheetByName(SHEET.COURSE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet
    .getRange(2, 1, lastRow - 1, C_COURSE.APPLY_NOTE)
    .getValues()
    .filter(row => String(row[C_COURSE.ID - 1]).trim())
    .map(row => ({
      id: String(row[C_COURSE.ID - 1]).trim(),
      name: String(row[C_COURSE.NAME - 1]).trim(),
      reqMin: Number(row[C_COURSE.REQ_MIN - 1]) || 600,
      stdMin: _effectiveStdMin(row),
      stdDocRef: String(row[C_COURSE.STD_DOC_REF - 1] || '').trim(),
    }));
}

function _getAllAttendLogs(ss) {
  const sheet = ss.getSheetByName(SHEET.ATTEND);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet
    .getRange(2, 1, lastRow - 1, 11)
    .getValues()
    .filter(row => String(row[C_ATTEND.COURSE_ID - 1]).trim())
    .map(row => ({
      courseId: String(row[C_ATTEND.COURSE_ID - 1]).trim(),
      email: String(row[C_ATTEND.EMAIL - 1]).trim().toLowerCase(),
      durMin: Number(row[C_ATTEND.DUR_MIN - 1]) || 0,
    }));
}

function _getCompleteMap(ss) {
  const sheet = ss.getSheetByName(SHEET.COMPLETE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const rows = sheet.getRange(2, 1, lastRow - 1, C_COMPLETE.QUIZ_NOTE).getValues();
  const map = {};

  rows.forEach((row, i) => {
    const empNo = String(row[C_COMPLETE.EMP_NO - 1]).trim();
    const courseId = String(row[C_COMPLETE.COURSE_ID - 1]).trim();
    if (!empNo || !courseId) return;
    map[`${empNo}_${courseId}`] = {
      rowIndex: i + 2,
      totalMin: Number(row[C_COMPLETE.TOTAL_MIN - 1]) || 0,
      completeDate: row[C_COMPLETE.COMPLETE_DATE - 1],
      issued: row[C_COMPLETE.ISSUED - 1] === true,
      locked: row[C_COMPLETE.LOCKED - 1] === true,
    };
  });
  return map;
}

function _buildTimeMap(logs) {
  return logs.reduce((map, log) => {
    const key = `${log.courseId}_${log.email}`;
    map[key] = (map[key] || 0) + log.durMin;
    return map;
  }, {});
}

/**
 * @fileoverview フェーズ5: 修了証自動発行
 */
function issueCertificatesForList(completedList) {
  Logger.log(`=== 修了証発行開始: ${completedList.length}件 ===`);
  completedList.forEach((item, idx) => {
    try {
      Logger.log(`  [${idx + 1}/${completedList.length}] ${item.member.name} / ${item.course.name}`);
      _issueSingleCertificate(item.member, item.course, item.completeDate, item.rowIndex);
      Utilities.sleep(2000);
    } catch (e) {
      Logger.log(`  ERROR: ${item.member.name} - ${e.message}`);
      notifyAdmin(`[eラーニング] 修了証発行エラー: ${item.member.name}`, `受講者: ${item.member.name} (${item.member.empNo})\nコース: ${item.course.name}\nエラー: ${e.message}`);
    }
  });
  Logger.log('=== 修了証発行完了 ===');
}

function reissueUnissuedCertificates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.COMPLETE);
  const members = _buildMemberMap(ss);
  const courses = _buildCourseMap(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('修了管理にデータなし');
    return;
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, C_COMPLETE.QUIZ_NOTE).getValues();
  const targets = [];
  rows.forEach((row, i) => {
    const issued = row[C_COMPLETE.ISSUED - 1];
    const completeDate = row[C_COMPLETE.COMPLETE_DATE - 1];
    if (issued === true || !completeDate) return;
    const empNo = String(row[C_COMPLETE.EMP_NO - 1]).trim();
    const courseId = String(row[C_COMPLETE.COURSE_ID - 1]).trim();
    const member = members[empNo];
    const course = courses[courseId];
    if (!member || !course) return;
    targets.push({ member, course, completeDate, rowIndex: i + 2 });
  });

  Logger.log(`未発行件数: ${targets.length}件`);
  if (targets.length > 0) issueCertificatesForList(targets);
}

function _issueSingleCertificate(member, course, completeDate, rowIndex) {
  const templateDocId = getConfig(CFG.CERT_TEMPLATE_DOC_ID);
  const folderId = getConfig(CFG.CERT_OUTPUT_FOLDER_ID);
  const fileName = `修了証_${member.name}_${course.name}_${_formatDate(completeDate)}`;
  const copiedDoc = _copyTemplate(templateDocId, fileName, folderId);
  _fillPlaceholders(copiedDoc, member, course, completeDate);
  const pdfFile = _exportAsPdf(copiedDoc, fileName, folderId);
  DriveApp.getFileById(copiedDoc.getId()).setTrashed(true);

  const ccEmails = _parseCcEmails(getConfig(CFG.COMPLETE_NOTIFY_CC));
  _sendCertificateEmail(member, course, completeDate, pdfFile, ccEmails);

  if (rowIndex) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET.COMPLETE);
    sheet.getRange(rowIndex, C_COMPLETE.ISSUED).setValue(true);
    sheet.getRange(rowIndex, C_COMPLETE.CERT_URL).setValue(pdfFile.getUrl());
    sheet.getRange(rowIndex, C_COMPLETE.UPDATED_AT).setValue(new Date());
    sheet.getRange(rowIndex, C_COMPLETE.CERT_MAIL_SENT_AT).setValue(new Date());
  }
  Logger.log(`  ✅ 発行完了: ${member.name} / ${course.name} → ${pdfFile.getUrl()}`);
}

function _copyTemplate(templateDocId, fileName, folderId) {
  const templateFile = DriveApp.getFileById(templateDocId);
  const folder = DriveApp.getFolderById(folderId);
  const copiedFile = templateFile.makeCopy(fileName, folder);
  return DocumentApp.openById(copiedFile.getId());
}

function _fillPlaceholders(doc, member, course, completeDate) {
  const body = doc.getBody();
  const issueDate = new Date();
  const replacements = {
    [PLACEHOLDER.NAME]: member.name,
    [PLACEHOLDER.COURSE_NAME]: course.name,
    [PLACEHOLDER.COMPLETE_DATE]: _formatDate(completeDate),
    [PLACEHOLDER.EMP_NO]: member.empNo,
    [PLACEHOLDER.DEPT]: member.dept || '',
    [PLACEHOLDER.ISSUE_DATE]: _formatDate(issueDate),
  };

  Object.entries(replacements).forEach(([placeholder, value]) => {
    body.replaceText(placeholder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), value);
  });
  doc.saveAndClose();
}

function _exportAsPdf(doc, fileName, folderId) {
  const blob = DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF);
  blob.setName(`${fileName}.pdf`);
  const folder = DriveApp.getFolderById(folderId);
  return folder.createFile(blob);
}

function _sendCertificateEmail(member, course, completeDate, pdfFile, ccEmails) {
  const subject = `【修了証】${course.name} 修了のお知らせ`;
  const body = [
    `${member.name} 様`,
    '',
    'この度、下記の研修を修了されましたのでお知らせします。',
    '',
    `■ コース名：${course.name}`,
    `■ 修了日　：${_formatDate(completeDate)}`,
    `■ 社員番号：${member.empNo}`,
    '',
    '修了証を添付にてお送りします。',
    'お疲れ様でした。',
    '',
    '---',
    '社内研修管理システム（eラーニング）',
  ].join('\n');

  const options = {
    name: '社内研修管理システム',
    attachments: [pdfFile.getBlob()],
    replyTo: getConfig(CFG.ADMIN_EMAIL),
  };
  if (ccEmails.length > 0) options.cc = ccEmails.join(',');
  GmailApp.sendEmail(member.email, subject, body, options);
  Logger.log(`  メール送信: ${member.email}`);
}

function _formatDate(date) {
  return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy年MM月dd日');
}

function _parseCcEmails(ccStr) {
  if (!ccStr) return [];
  return ccStr
    .split(',')
    .map(s => s.trim())
    .filter(Boolean);
}

function _buildMemberMap(ss) {
  const sheet = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  return sheet
    .getRange(2, 1, lastRow - 1, 6)
    .getValues()
    .reduce((map, row) => {
      const empNo = String(row[C_MEMBER.EMP_NO - 1]).trim();
      if (empNo) {
        map[empNo] = {
          empNo,
          name: String(row[C_MEMBER.NAME - 1]).trim(),
          email: String(row[C_MEMBER.EMAIL - 1]).trim(),
          dept: String(row[C_MEMBER.DEPT - 1]).trim(),
        };
      }
      return map;
    }, {});
}

function _buildCourseMap(ss) {
  const sheet = ss.getSheetByName(SHEET.COURSE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  return sheet
    .getRange(2, 1, lastRow - 1, C_COURSE.APPLY_NOTE)
    .getValues()
    .reduce((map, row) => {
      const id = String(row[C_COURSE.ID - 1]).trim();
      if (id) {
        map[id] = {
          id,
          name: String(row[C_COURSE.NAME - 1]).trim(),
          reqMin: Number(row[C_COURSE.REQ_MIN - 1]) || 600,
        };
      }
      return map;
    }, {});
}

/**
 * コース行の標準学習時間（分）。K列が空なら修了必要時間（D列）を返す。
 */
function _effectiveStdMin(row) {
  const raw = row[C_COURSE.STD_MIN - 1];
  const n = Number(raw);
  if (raw !== '' && raw !== null && !Number.isNaN(n) && n > 0) return n;
  return Number(row[C_COURSE.REQ_MIN - 1]) || 600;
}

/**
 * @fileoverview 申請パッケージ用エクスポート・コースマスタ拡張
 * @description 助成金申請の「LMS情報の写し」相当として、一覧を新規スプレッドシートにまとめる。
 *              既存ブックは upgradeCourseMasterColumns() で K〜M 列ヘッダを追加する。
 */

/**
 * 既存のコースマスタに K〜M 列（標準学習時間・根拠・申請メモ）を追加する。
 * ヘッダがある場合はスキップ。initSystem 済みの古いブック向け。
 */
function upgradeCourseMasterColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.COURSE);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('コースマスタシートが見つかりません。');
    return;
  }

  const k1 = sheet.getRange(1, C_COURSE.STD_MIN).getValue();
  if (!k1 || String(k1).trim() === '') {
    sheet.getRange(1, C_COURSE.STD_MIN, 1, C_COURSE.APPLY_NOTE).setValues([['標準学習時間（分）', '標準学習根拠（受講案内等）', '申請用メモ']]);
    sheet
      .getRange(1, C_COURSE.STD_MIN, 1, C_COURSE.APPLY_NOTE)
      .setBackground('#1155cc')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
  }

  sheet.getRange(2, C_COURSE.STD_MIN, 1000, 1).setNumberFormat('0"分"');
  sheet
    .getRange(1, C_COURSE.STD_MIN)
    .setNote('受講案内等に記載の標準学習時間（分）。空欄の場合は「修了必要時間（D列）」と同一とみなします。');
  sheet.getRange(1, C_COURSE.STD_DOC_REF).setNote('例：受講案内PDF名・改訂日・URL 等');
  sheet.getRange(1, C_COURSE.APPLY_NOTE).setNote('申請担当用の任意メモ');

  const msg = 'コースマスタの K〜M 列を確認しました。標準学習時間・根拠を入力してください。';
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 標準学習時間（K）と修了必要時間（D）が両方数値で異なる行を検出し、ダイアログで通知する。
 */
function checkCourseStdMinVsReqMin() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.COURSE);
  if (!sheet) return;

  upgradeCourseMasterColumns();

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const rows = sheet.getRange(2, 1, lastRow - 1, C_COURSE.APPLY_NOTE).getValues();
  const mismatches = [];
  rows.forEach((row, i) => {
    const id = String(row[C_COURSE.ID - 1]).trim();
    if (!id) return;
    const req = Number(row[C_COURSE.REQ_MIN - 1]) || 0;
    const stdRaw = row[C_COURSE.STD_MIN - 1];
    if (stdRaw === '' || stdRaw === null || stdRaw === undefined) return;
    const std = Number(stdRaw);
    if (Number.isNaN(std) || std <= 0) return;
    if (std !== req) {
      mismatches.push(`行${i + 2}: ${id} … 修了必要=${req}分 / 標準学習=${std}分`);
    }
  });

  const msg =
    mismatches.length === 0
      ? '標準学習時間（K）が入力されている行で、修了必要時間（D）と不一致はありません。'
      : '以下のコースで D列と K列が異なります。申請前に受講案内との整合を確認してください。\n\n' + mismatches.join('\n');
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 申請用：本ブックのコース・参加履歴・修了管理を新規スプレッドシートにコピーする（日付フィルタ任意）。
 * @param {Date|null|undefined} optAttendFrom 参加履歴の入室日時（G列）がこの日以降
 * @param {Date|null|undefined} optAttendTo 入室日時がこの日以前（終日含む）
 * @param {Date|null|undefined} optCompleteFrom 修了管理の修了日（H列）がこの日以降（空の行は除外対象外で残す）
 * @param {Date|null|undefined} optCompleteTo 修了日がこの日以前（終日含む）
 * @returns {string} 新規スプレッドシートのURL
 */
function exportApplicationPackageToNewSpreadsheet(optAttendFrom, optAttendTo, optCompleteFrom, optCompleteTo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  upgradeCourseMasterColumns();
  _setupModuleMasterSheet(ss);
  _setupModuleDoneSheet(ss);
  _ensureAuditSheet(ss);

  const name = `申請用_LMS情報_${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmm')}`;
  const newSs = SpreadsheetApp.create(name);

  const sheets = newSs.getSheets();
  const meta = sheets[0];
  meta.setName('00_説明と判定ルール');
  _fillExportMetaSheet(meta, optAttendFrom, optAttendTo, optCompleteFrom, optCompleteTo);

  const courseDest = newSs.insertSheet('01_コースマスタ');
  _copySheetBlock(ss.getSheetByName(SHEET.COURSE), courseDest, C_COURSE.APPLY_NOTE);

  const attendDest = newSs.insertSheet('02_参加履歴');
  _copyAttendWithOptionalDateFilter(ss.getSheetByName(SHEET.ATTEND), attendDest, optAttendFrom, optAttendTo);

  const completeDest = newSs.insertSheet('03_修了管理');
  _copyCompleteWithOptionalDateFilter(ss.getSheetByName(SHEET.COMPLETE), completeDest, optCompleteFrom, optCompleteTo);

  const modDest = newSs.insertSheet('04_単元マスタ');
  _copySheetBlock(ss.getSheetByName(SHEET.MODULE), modDest, C_MOD.SORT);

  const modDoneDest = newSs.insertSheet('05_単元完了');
  _copySheetBlock(ss.getSheetByName(SHEET.MODULE_DONE), modDoneDest, C_MOD_DONE.NOTE);

  const auditDest = newSs.insertSheet('06_監査ログ');
  _copySheetBlock(ss.getSheetByName(SHEET.AUDIT), auditDest, 6);

  newSs.setActiveSheet(meta);
  newSs.setSpreadsheetTimeZone(ss.getSpreadsheetTimeZone() || 'Asia/Tokyo');

  const file = DriveApp.getFileById(newSs.getId());
  const folderId = _getConfigValueOptional(ss, CFG.EXPORT_FOLDER_ID);
  if (folderId) {
    try {
      file.moveTo(DriveApp.getFolderById(folderId));
    } catch (e) {
      Logger.log(`EXPORT_FOLDER_ID 移動スキップ: ${e.message}`);
    }
  }

  _appendAuditLog(ss, '申請パッケージ出力', `新規ブック: ${name}`, 'EXPORT', newSs.getUrl());

  const url = newSs.getUrl();
  const doneMsg = `申請用スプレッドシートを作成しました。\n\n${url}`;
  try {
    SpreadsheetApp.getUi().alert(doneMsg);
  } catch (e) {
    Logger.log(doneMsg);
  }
  return url;
}

/** メニューから：フィルタなしで全件エクスポート */
function exportApplicationPackageAll() {
  exportApplicationPackageToNewSpreadsheet(null, null, null, null);
}

function _getConfigValueOptional(ss, key) {
  const sheet = ss.getSheetByName(SHEET.CONFIG);
  if (!sheet) return '';
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return String(data[i][1] || '').trim();
  }
  return '';
}

function _endOfDay(d) {
  const x = new Date(d.getTime());
  x.setHours(23, 59, 59, 999);
  return x;
}

function _fillExportMetaSheet(sheet, attendFrom, attendTo, completeFrom, completeTo) {
  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  const fmt = d => (d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy/MM/dd') : '（指定なし）');

  const lines = [
    ['項目', '内容'],
    ['出力日時', Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm:ss')],
    ['参加履歴フィルタ（入室日時）', `${fmt(attendFrom)} 〜 ${fmt(attendTo)}`],
    ['修了管理フィルタ（修了日）', `${fmt(completeFrom)} 〜 ${fmt(completeTo)}`],
    ['', ''],
    ['修了判定（時間）', '同一コースID・同一メールの参加時間（分）を合算し、修了必要時間以上で時間要件を満たす。'],
    ['修了判定（単元）', '設定 REQUIRE_ALL_MODULES が TRUE かつ単元マスタに当該コースの行がある場合、単元完了シートに全単元IDの完了行が必要。'],
    ['確定行', '修了管理の「確定」チェックが入った行は自動集計で上書きしない。'],
    ['参加ログの取得元', 'Google Workspace 管理コンソールの Meet アクティビティ（call_ended 等）を Admin Reports API で取得。'],
    ['追加シート', '04_単元マスタ / 05_単元完了 / 06_監査ログ（スクリプトが追記した処理履歴）。'],
    ['', ''],
    ['申請上の注意', '本書は社内LMS相当の記録の写し用です。助成金の最終適合は管轄労働局の判断によります。'],
  ];
  sheet.getRange(1, 1, lines.length, 2).setValues(lines);
  sheet.getRange(1, 1, 1, 2).setBackground('#434343').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setColumnWidth(1, 280);
  sheet.setColumnWidth(2, 720);
  sheet.setFrozenRows(1);
}

function _copySheetBlock(srcSheet, destSheet, maxCol) {
  if (!srcSheet || srcSheet.getLastRow() < 1) {
    destSheet.getRange(1, 1).setValue('（元シートにデータなし）');
    return;
  }
  const lr = srcSheet.getLastRow();
  const lc = Math.max(srcSheet.getLastColumn(), maxCol);
  const values = srcSheet.getRange(1, 1, lr, lc).getValues();
  destSheet.getRange(1, 1, values.length, values[0].length).setValues(values);
  destSheet.setFrozenRows(1);
}

function _copyAttendWithOptionalDateFilter(srcSheet, destSheet, from, to) {
  if (!srcSheet || srcSheet.getLastRow() < 1) {
    destSheet.getRange(1, 1).setValue('（参加履歴なし）');
    return;
  }
  const lr = srcSheet.getLastRow();
  const values = srcSheet.getRange(1, 1, lr, C_ATTEND.FETCHED_AT).getValues();
  if (!from && !to) {
    destSheet.getRange(1, 1, values.length, values[0].length).setValues(values);
    destSheet.setFrozenRows(1);
    return;
  }
  const header = values[0];
  const rest = values.slice(1).filter(row => {
    const d = row[C_ATTEND.JOIN_AT - 1];
    if (!(d instanceof Date)) return true;
    if (from && d < from) return false;
    if (to && d > _endOfDay(to)) return false;
    return true;
  });
  const out = [header, ...rest];
  if (out.length < 2) {
    destSheet.getRange(1, 1, 1, header.length).setValues([header]);
    destSheet.getRange(2, 1).setValue('（指定範囲に該当する参加履歴はありません）');
    destSheet.setFrozenRows(1);
    return;
  }
  destSheet.getRange(1, 1, out.length, out[0].length).setValues(out);
  destSheet.setFrozenRows(1);
}

function _copyCompleteWithOptionalDateFilter(srcSheet, destSheet, from, to) {
  if (!srcSheet || srcSheet.getLastRow() < 1) {
    destSheet.getRange(1, 1).setValue('（修了管理なし）');
    return;
  }
  const lr = srcSheet.getLastRow();
  const values = srcSheet.getRange(1, 1, lr, C_COMPLETE.QUIZ_NOTE).getValues();
  if (!from && !to) {
    destSheet.getRange(1, 1, values.length, values[0].length).setValues(values);
    destSheet.setFrozenRows(1);
    return;
  }
  const header = values[0];
  const rest = values.slice(1).filter(row => {
    const d = row[C_COMPLETE.COMPLETE_DATE - 1];
    if (!(d instanceof Date)) return true;
    if (from && d < from) return false;
    if (to && d > _endOfDay(to)) return false;
    return true;
  });
  const out = [header, ...rest];
  if (out.length < 2) {
    destSheet.getRange(1, 1, 1, header.length).setValues([header]);
    destSheet.getRange(2, 1).setValue('（指定範囲に該当する修了行はありません）');
    destSheet.setFrozenRows(1);
    return;
  }
  destSheet.getRange(1, 1, out.length, out[0].length).setValues(out);
  destSheet.setFrozenRows(1);
}

/**
 * スプレッドシートを開いたときのカスタムメニュー
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('申請・エクスポート')
    .addItem('コースマスタ列を最新化（K〜M）', 'upgradeCourseMasterColumns')
    .addItem('標準学習時間と修了必要時間の整合チェック', 'checkCourseStdMinVsReqMin')
    .addItem('拡張シート・修了管理(L〜N)を最新化', 'upgradeEnhancementSheets')
    .addSeparator()
    .addItem('申請パッケージを新規スプレッドシートに出力（全件）', 'exportApplicationPackageAll')
    .addToUi();
}

/**
 * @fileoverview ユーティリティ＆トリガー管理
 */
function getConfig(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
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

function notifyAdmin(subject, body) {
  try {
    const adminEmail = getConfig(CFG.ADMIN_EMAIL);
    if (!adminEmail) {
      Logger.log(`管理者通知スキップ（ADMIN_EMAIL未設定）: ${subject}`);
      return;
    }
    GmailApp.sendEmail(adminEmail, subject, body, { name: 'eラーニングシステム（自動通知）' });
    Logger.log(`管理者通知送信: ${subject}`);
  } catch (e) {
    Logger.log(`管理者通知送信失敗: ${e.message}`);
  }
}

function setupAllTriggers() {
  _deleteTriggersFor('syncCalendarToCourseMaster');
  _deleteTriggersFor('fetchAllPendingMeetLogs');
  _deleteTriggersFor('runDailyCompletion');

  ScriptApp.newTrigger('syncCalendarToCourseMaster').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('fetchAllPendingMeetLogs').timeBased().atHour(3).everyDays(1).create();
  ScriptApp.newTrigger('runDailyCompletion').timeBased().atHour(4).everyDays(1).create();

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

function deleteAllTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('✅ 全トリガー削除完了');
}

function listTriggers() {
  _listTriggers();
}

function _deleteTriggersFor(funcName) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === funcName)
    .forEach(t => {
      ScriptApp.deleteTrigger(t);
      Logger.log(`削除: ${funcName}`);
    });
}

function _listTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  Logger.log(`--- 設定中のトリガー (${triggers.length}件) ---`);
  triggers.forEach(t => {
    Logger.log(`  ${t.getHandlerFunction()} / タイプ: ${t.getTriggerSource()}`);
  });
}

function validateConfig() {
  const requiredKeys = [CFG.CERT_TEMPLATE_DOC_ID, CFG.CERT_OUTPUT_FOLDER_ID, CFG.REC_FOLDER_ID, CFG.TRAINING_CALENDAR_ID, CFG.ADMIN_EMAIL, CFG.CUSTOMER_ID];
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

function dryRunCertificate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('受講者マスタが空です');
    return;
  }

  const row = sheet.getRange(2, 1, 1, 6).getValues()[0];
  const member = {
    empNo: String(row[C_MEMBER.EMP_NO - 1]),
    name: String(row[C_MEMBER.NAME - 1]),
    email: String(row[C_MEMBER.EMAIL - 1]),
    dept: String(row[C_MEMBER.DEPT - 1]),
  };
  const course = { id: 'TEST-001', name: 'テストコース（ドライラン）', reqMin: 600 };
  const completeDate = new Date();

  Logger.log(`ドライラン対象: ${member.name} (${member.email})`);

  const templateDocId = getConfig(CFG.CERT_TEMPLATE_DOC_ID);
  const folderId = getConfig(CFG.CERT_OUTPUT_FOLDER_ID);
  const fileName = `【DRY_RUN】修了証_${member.name}_${Utilities.formatDate(completeDate, 'Asia/Tokyo', 'yyyyMMdd')}`;
  const copiedDoc = _copyTemplate(templateDocId, fileName, folderId);
  _fillPlaceholders(copiedDoc, member, course, completeDate);
  const pdfFile = _exportAsPdf(copiedDoc, fileName, folderId);
  DriveApp.getFileById(copiedDoc.getId()).setTrashed(true);

  Logger.log(`✅ ドライラン完了。PDF URL: ${pdfFile.getUrl()}`);
  SpreadsheetApp.getUi().alert(`✅ ドライラン完了\n対象: ${member.name}\nPDF: ${pdfFile.getUrl()}\n\n※メールは送信していません。`);
}

/**
 * @fileoverview 全シート用ダミーデータ投入（動作確認・受託デモ用）
 * 1行目はヘッダーのため壊さず、2行目に1行書き込み。
 */

const DUMMY = {
  COURSE_ID: 'DUMMY-COURSE-001',
  COURSE_NAME: '【ダミー】動作確認用コース',
  MEET_CODE: 'dum-myda-tst',
  CAL_EVENT_ID: 'dummy-calendar-event-id-0001',
  EMP_NO: 'DUMMY-EMP-001',
  MEMBER_NAME: 'ダミー 太郎',
  MEMBER_EMAIL: 'dummy.training@example.com',
  DEPT: '研修部（ダミー）',
};

function seedDummyDataAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName(SHEET.CONFIG);
  if (!configSheet) {
    throw new Error('「設定」シートがありません。先に initSystem() を実行してください。');
  }

  _seedDummyConfig(configSheet);
  _seedDummyCourseRow(ss);
  _seedDummyMemberRow(ss);
  _seedDummyModuleRows(ss);
  _seedDummyAttendRow(ss);
  _seedDummyCompleteRow(ss);

  Logger.log('✅ ダミーデータ投入完了（各シート2行目）。本番IDに必ず差し替えてください。');
  SpreadsheetApp.getUi().alert(
    '✅ ダミーデータ投入完了\n\n' +
      '・設定シートのB列（値）をダミーで埋めました\n' +
      '・コース/受講者/参加履歴/修了管理の2行目に1行ずつ入れました\n\n' +
      '※1行目はヘッダーです。本番のドキュメントID・フォルダID等に必ず置き換えてください。'
  );
}

function _seedDummyConfig(sheet) {
  const dummyValues = {
    [CFG.CERT_TEMPLATE_DOC_ID]: '1dummyDocId_replaceWithRealGoogleDocId0000',
    [CFG.CERT_OUTPUT_FOLDER_ID]: '1dummyFolderId_replaceWithRealOutputFolder00',
    [CFG.REC_FOLDER_ID]: '1dummyFolderId_replaceWithRealRecordingFolder0',
    [CFG.TRAINING_CALENDAR_ID]: 'dummy_training_calendar_id_replace_me_here',
    [CFG.ADMIN_EMAIL]: 'admin-dummy@example.com',
    [CFG.CUSTOMER_ID]: 'C00dummy_customer_id_replace_me_000000',
    [CFG.LOG_FETCH_DELAY_HOURS]: '24',
    [CFG.COMPLETE_NOTIFY_CC]: '',
    [CFG.REQUIRE_ALL_MODULES]: 'FALSE',
    [CFG.EXPORT_FOLDER_ID]: '',
  };
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    const key = String(data[r][0]).trim();
    if (dummyValues[key] !== undefined) {
      sheet.getRange(r + 1, 2).setValue(dummyValues[key]);
    }
  }
}

function _seedDummyCourseRow(ss) {
  const sheet = ss.getSheetByName(SHEET.COURSE);
  if (!sheet || sheet.getLastRow() < 1) return;
  const now = new Date();
  const end = new Date(now.getTime() + 3600000);
  sheet.getRange(2, 1, 1, C_COURSE.APPLY_NOTE).setValues([[
    DUMMY.COURSE_ID,
    DUMMY.COURSE_NAME,
    DUMMY.MEET_CODE,
    60,
    DUMMY.CAL_EVENT_ID,
    now,
    end,
    LOG_STATUS.PENDING,
    '',
    now,
    60,
    'ダミー受講案内_v1',
    '',
  ]]);
}

function _seedDummyMemberRow(ss) {
  const sheet = ss.getSheetByName(SHEET.MEMBER);
  if (!sheet || sheet.getLastRow() < 1) return;
  sheet.getRange(2, 1, 1, 6).setValues([[
    DUMMY.EMP_NO,
    DUMMY.MEMBER_NAME,
    DUMMY.MEMBER_EMAIL,
    DUMMY.DEPT,
    '正社員',
    true,
  ]]);
}

function _seedDummyModuleRows(ss) {
  const master = ss.getSheetByName(SHEET.MODULE);
  if (!master || master.getLastRow() < 1) return;
  master.getRange(2, 1, 1, C_MOD.SORT).setValues([[DUMMY.COURSE_ID, 'U01', '第1単元（ダミー）', 30, 1]]);
  const done = ss.getSheetByName(SHEET.MODULE_DONE);
  if (!done || done.getLastRow() < 1) return;
  const now = new Date();
  const logId = `${DUMMY.COURSE_ID}_U01_${DUMMY.MEMBER_EMAIL.toLowerCase()}_${now.getTime()}`;
  done.getRange(2, 1, 1, C_MOD_DONE.NOTE).setValues([[logId, DUMMY.COURSE_ID, 'U01', DUMMY.MEMBER_EMAIL, DUMMY.EMP_NO, now, 'ダミー完了']]);
}

function _seedDummyAttendRow(ss) {
  const sheet = ss.getSheetByName(SHEET.ATTEND);
  if (!sheet || sheet.getLastRow() < 1) return;
  const joinAt = new Date();
  const leaveAt = new Date(joinAt.getTime() + 45 * 60000);
  const logId = `${DUMMY.COURSE_ID}_${DUMMY.MEMBER_EMAIL.toLowerCase()}_${joinAt.getTime()}`;
  sheet.getRange(2, 1, 1, 11).setValues([[
    logId,
    DUMMY.COURSE_ID,
    DUMMY.COURSE_NAME,
    DUMMY.EMP_NO,
    DUMMY.MEMBER_NAME,
    DUMMY.MEMBER_EMAIL,
    joinAt,
    leaveAt,
    45,
    'https://drive.google.com/file/d/dummy_recording_id/view',
    new Date(),
  ]]);
}

function _seedDummyCompleteRow(ss) {
  const sheet = ss.getSheetByName(SHEET.COMPLETE);
  if (!sheet || sheet.getLastRow() < 1) return;
  const now = new Date();
  sheet.getRange(2, 1, 1, C_COMPLETE.QUIZ_NOTE).setValues([[
    DUMMY.EMP_NO,
    DUMMY.MEMBER_NAME,
    DUMMY.MEMBER_EMAIL,
    DUMMY.COURSE_ID,
    DUMMY.COURSE_NAME,
    45,
    60,
    '',
    false,
    '',
    now,
    false,
    '',
    '',
  ]]);
}

