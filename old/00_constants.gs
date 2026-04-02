/**
 * @fileoverview 全スクリプト共通定数定義
 * @description シート名・列インデックス・設定キーをここに集約する。
 *              列の追加・順序変更はこのファイルだけを修正すれば全体に反映される。
 */

// ============================================================
// シート名
// ============================================================
const SHEET = {
  COURSE:   'コースマスタ',
  MEMBER:   '受講者マスタ',
  ATTEND:   '参加履歴',
  COMPLETE: '修了管理',
  CONFIG:   '設定',
};

// ============================================================
// 列インデックス（1始まり = getRange の col 引数に直接使える）
// ============================================================

/** コースマスタ列 */
const C_COURSE = {
  ID:           1,  // A コースID          例: COURSE-20240401-001
  NAME:         2,  // B コース名
  MEET_CODE:    3,  // C Meetコード        例: abc-defg-hij (URLの末尾部分)
  REQ_MIN:      4,  // D 修了必要時間（分） 例: 600 (=10h)
  CAL_EVENT_ID: 5,  // E カレンダーイベントID
  START_AT:     6,  // F 研修開始日時
  END_AT:       7,  // G 研修終了日時
  LOG_STATUS:   8,  // H ログ取得ステータス PENDING/FETCHED/ERROR/SKIP
  FETCHED_AT:   9,  // I ログ取得実行日時
  CREATED_AT:   10, // J 登録日時
};

/** 受講者マスタ列 */
const C_MEMBER = {
  EMP_NO: 1,  // A 社員番号
  NAME:   2,  // B 氏名
  EMAIL:  3,  // C メールアドレス（Google Workspaceアカウント）
  DEPT:   4,  // D 部署
  TYPE:   5,  // E 雇用区分 正社員/契約社員
  ACTIVE: 6,  // F 有効フラグ TRUE/FALSE
};

/** 参加履歴列 */
const C_ATTEND = {
  LOG_ID:      1,  // A ログID（重複防止キー）courseId_email_joinAtMs
  COURSE_ID:   2,  // B コースID
  COURSE_NAME: 3,  // C コース名
  EMP_NO:      4,  // D 社員番号
  NAME:        5,  // E 氏名
  EMAIL:       6,  // F メールアドレス
  JOIN_AT:     7,  // G 入室日時
  LEAVE_AT:    8,  // H 退室日時
  DUR_MIN:     9,  // I 参加時間（分）
  REC_URL:     10, // J 録画URL
  FETCHED_AT:  11, // K 取得日時
};

/** 修了管理列 */
const C_COMPLETE = {
  EMP_NO:        1,  // A 社員番号
  NAME:          2,  // B 氏名
  EMAIL:         3,  // C メールアドレス
  COURSE_ID:     4,  // D コースID
  COURSE_NAME:   5,  // E コース名
  TOTAL_MIN:     6,  // F 累計受講時間（分）
  REQ_MIN:       7,  // G 修了必要時間（分）
  COMPLETE_DATE: 8,  // H 修了日（Date型）
  ISSUED:        9,  // I 発行済みフラグ TRUE/FALSE
  CERT_URL:      10, // J 修了証Drive URL
  UPDATED_AT:    11, // K 最終更新日時
};

// ============================================================
// ログ取得ステータス定数
// ============================================================
const LOG_STATUS = {
  PENDING: 'PENDING', // 研修終了待ち or ログ未取得
  FETCHED: 'FETCHED', // ログ取得完了
  ERROR:   'ERROR',   // 取得エラー（管理者に通知済み）
  SKIP:    'SKIP',    // 参加者0人など取得不要と判断
};

// ============================================================
// 設定シートのキー名（CFG.xxx で参照）
// ============================================================
const CFG = {
  CERT_TEMPLATE_DOC_ID:  'CERT_TEMPLATE_DOC_ID',  // 修了証テンプレートのDocumentID
  CERT_OUTPUT_FOLDER_ID: 'CERT_OUTPUT_FOLDER_ID',  // 修了証PDF保存先フォルダID
  REC_FOLDER_ID:         'REC_FOLDER_ID',           // 録画保存先フォルダID
  TRAINING_CALENDAR_ID:  'TRAINING_CALENDAR_ID',   // 研修専用カレンダーID
  ADMIN_EMAIL:           'ADMIN_EMAIL',             // 管理者メール（エラー通知先）
  CUSTOMER_ID:           'CUSTOMER_ID',             // Google WorkspaceカスタマーID
  LOG_FETCH_DELAY_HOURS: 'LOG_FETCH_DELAY_HOURS',  // Meetログが揃うまでの待機時間（時）デフォルト24
  COMPLETE_NOTIFY_CC:    'COMPLETE_NOTIFY_CC',      // 修了証送信CC（カンマ区切り）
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
  NAME:          '{{氏名}}',
  COURSE_NAME:   '{{コース名}}',
  COMPLETE_DATE: '{{修了日}}',
  EMP_NO:        '{{社員番号}}',
  DEPT:          '{{部署}}',
  ISSUE_DATE:    '{{発行日}}',
};
