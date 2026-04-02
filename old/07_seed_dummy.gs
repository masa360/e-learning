/**
 * @fileoverview 全シート用ダミーデータ投入（動作確認・受託デモ用）
 * @description
 *   - スプレッドシートの**1行目はヘッダー**のため破壊しません。
 *   - ダミーは**2行目（最初のデータ行）**に書き込みます。
 *   - 再度実行すると同じ2行目を上書きします（冪等に近い）。
 *
 * 実行: seedDummyDataAllSheets()
 *
 * 前提: initSystem() 済み（各シートのヘッダーが存在すること）
 */

/** ダミー行で共通利用するID（関連シート間で一致させる） */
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

/**
 * 設定・コース・受講者・参加履歴・修了管理にダミー1行ずつ投入する。
 */
function seedDummyDataAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName(SHEET.CONFIG);
  if (!configSheet) {
    throw new Error('「設定」シートがありません。先に initSystem() を実行してください。');
  }

  _seedDummyConfig(configSheet);
  _seedDummyCourseRow(ss);
  _seedDummyMemberRow(ss);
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

/**
 * 設定シート: キー行を探してB列（値）だけ上書き
 */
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
  sheet.getRange(2, 1, 1, 10).setValues([[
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
  sheet.getRange(2, 1, 1, 11).setValues([[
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
  ]]);
}
