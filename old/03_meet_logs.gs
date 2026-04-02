/**
 * @fileoverview フェーズ3: Meet 参加ログ取得（受講証明の核心）
 * @description Google Admin SDK Reports API を使い、
 *              各研修の Meet 参加者ログ（入退室時刻・参加時間）を取得して
 *              参加履歴シートに書き込む。
 *
 *              【Meet ログの遅延について】
 *              Admin SDK の Meet ログは退室後 24〜48 時間後に揃う。
 *              LOG_FETCH_DELAY_HOURS（設定シート）で待機時間を制御する。
 *
 *              【Admin SDK の有効化】
 *              GASエディタ > サービス > Admin SDK API を追加すること。
 *
 *              トリガー: setupAllTriggers() で毎日3:00に実行。
 */

/**
 * PENDINGかつ待機時間経過済みの全コースのMeetログを取得するメインエントリ
 *
 * @example
 * fetchAllPendingMeetLogs(); // 手動テスト実行も可
 */
function fetchAllPendingMeetLogs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const courseSheet = ss.getSheetByName(SHEET.COURSE);
  const delayHours  = Number(getConfig(CFG.LOG_FETCH_DELAY_HOURS)) || 24;
  const now         = new Date();

  Logger.log(`=== Meetログ取得開始 (待機時間: ${delayHours}h) ===`);

  const courseData = _getPendingCourses(courseSheet, delayHours, now);
  Logger.log(`対象コース数: ${courseData.length}`);

  courseData.forEach(course => {
    try {
      _fetchAndSaveLogsForCourse(ss, courseSheet, course);
    } catch (e) {
      Logger.log(`ERROR [${course.id}]: ${e.message}`);
      _setCourseLogStatus(courseSheet, course.rowIndex, LOG_STATUS.ERROR, now);
      notifyAdmin(
        `[eラーニング] Meetログ取得エラー: ${course.name}`,
        `コースID: ${course.id}\nコース名: ${course.name}\nエラー: ${e.message}\n\nスタック:\n${e.stack}`
      );
    }
  });

  Logger.log('=== Meetログ取得完了 ===');
}

// ============================================================
// コース単位のログ取得
// ============================================================

/**
 * 1コース分のMeetログを取得して参加履歴に書き込む
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {GoogleAppsScript.Spreadsheet.Sheet} courseSheet
 * @param {object} course _getPendingCourses が返すコースオブジェクト
 */
function _fetchAndSaveLogsForCourse(ss, courseSheet, course) {
  Logger.log(`取得開始: [${course.id}] ${course.name} / Meet: ${course.meetCode}`);

  // Admin SDK で参加者ログを取得
  const participants = _fetchMeetParticipants(course.meetCode, course.startAt, course.endAt);
  Logger.log(`  参加者数: ${participants.length}人`);

  if (participants.length === 0) {
    Logger.log(`  参加者なし → SKIP`);
    _setCourseLogStatus(courseSheet, course.rowIndex, LOG_STATUS.SKIP, new Date());
    return;
  }

  // 受講者マスタでメールアドレス→社員情報を紐づけ
  const memberMap = _getMemberEmailMap(ss);

  // 既存ログIDセット（重複挿入防止）
  const attendSheet  = ss.getSheetByName(SHEET.ATTEND);
  const existingLogIds = _getExistingLogIds(attendSheet);

  // 録画URL取得（Driveから検索）
  const recUrl = _findRecordingUrl(course);

  const newRows = [];
  participants.forEach(p => {
    const logId = _buildLogId(course.id, p.email, p.joinAt);
    if (existingLogIds.has(logId)) {
      Logger.log(`  重複スキップ: ${p.email}`);
      return;
    }

    const member  = memberMap[p.email.toLowerCase()] || {};
    const durMin  = Math.round(p.durationSec / 60);

    newRows.push([
      logId,                          // A ログID
      course.id,                      // B コースID
      course.name,                    // C コース名
      member.empNo || '',             // D 社員番号
      member.name  || p.displayName,  // E 氏名（マスタ優先・未登録は表示名）
      p.email,                        // F メールアドレス
      p.joinAt,                       // G 入室日時
      p.leaveAt,                      // H 退室日時
      durMin,                         // I 参加時間（分）
      recUrl,                         // J 録画URL
      new Date(),                     // K 取得日時
    ]);
  });

  if (newRows.length > 0) {
    attendSheet.getRange(attendSheet.getLastRow() + 1, 1, newRows.length, newRows[0].length)
      .setValues(newRows);
    Logger.log(`  ${newRows.length}行 追記`);
  }

  _setCourseLogStatus(courseSheet, course.rowIndex, LOG_STATUS.FETCHED, new Date());
  Logger.log(`  完了: [${course.id}]`);
}

// ============================================================
// Admin SDK Reports API 呼び出し
// ============================================================

/**
 * Admin SDK Reports API (Meet) から指定 Meetコードの全参加者ログを取得する。
 * ページネーション対応。
 *
 * 【必要なOAuth スコープ】
 * https://www.googleapis.com/auth/admin.reports.audit.readonly
 * （GASのマニフェスト appsscript.json の oauthScopes に追加が必要）
 *
 * @param {string} meetCode Meetコード（abc-defg-hij形式）
 * @param {Date} courseStartAt 研修開始日時（検索範囲の下限）
 * @param {Date} courseEndAt   研修終了日時
 * @returns {Array<{email:string, displayName:string, joinAt:Date, leaveAt:Date, durationSec:number}>}
 */
function _fetchMeetParticipants(meetCode, courseStartAt, courseEndAt) {
  // ログ検索範囲：開始1時間前〜終了48時間後（遅延考慮）
  const searchStart = new Date(courseStartAt.getTime() - 3600000);
  const searchEnd   = new Date(courseEndAt.getTime()   + 172800000); // +48h

  const params = {
    eventName:  'call_ended',           // 通話終了イベントに参加時間が記録される
    startTime:  searchStart.toISOString(),
    endTime:    searchEnd.toISOString(),
    maxResults: 1000,
  };

  const participants = [];
  let pageToken = null;

  do {
    if (pageToken) params.pageToken = pageToken;

    // AdminReports = Admin SDK Reports API (Advanced Service)
    const resp = AdminReports.Activities.list('all', 'meet', params);
    const items = resp.items || [];

    items.forEach(activity => {
      (activity.events || []).forEach(event => {
        const p = _parseAdminParams(event.parameters);

        // Meetコードでフィルタ（他の会議ログを除外）
        if ((p.meeting_code || '').toLowerCase() !== meetCode.toLowerCase()) return;

        // 参加時間0秒は除外（接続失敗等）
        const durationSec = parseInt(p.duration_seconds || 0, 10);
        if (durationSec <= 0) return;

        // activity.id.time = イベント発生時刻（退室時刻に近い）
        const leaveAt = new Date(activity.id.time);
        const joinAt  = new Date(leaveAt.getTime() - durationSec * 1000);

        participants.push({
          email:       activity.actor.email || '',
          displayName: p.display_name || activity.actor.email || '',
          joinAt,
          leaveAt,
          durationSec,
        });
      });
    });

    pageToken = resp.nextPageToken || null;
  } while (pageToken);

  // 同一人物の複数セッションを合算しない（別行として記録し、修了判定でSUMIF）
  return participants;
}

/**
 * Admin SDK parameters 配列をキー:値オブジェクトに変換する
 * parameters は [{name:'xxx', value:'yyy'}, ...] の形式
 *
 * @param {Array<{name:string, value?:string, intValue?:string, boolValue?:boolean}>} parameters
 * @returns {Object.<string, string>}
 *
 * @example
 * const p = _parseAdminParams(event.parameters);
 * p.meeting_code; // => "abc-defg-hij"
 */
function _parseAdminParams(parameters) {
  if (!parameters) return {};
  return parameters.reduce((acc, param) => {
    const val = param.value !== undefined ? param.value
              : param.intValue !== undefined ? param.intValue
              : param.boolValue !== undefined ? param.boolValue
              : '';
    acc[param.name] = val;
    return acc;
  }, {});
}

// ============================================================
// 録画 URL 取得
// ============================================================

/**
 * Google Drive から該当コースの録画ファイルを検索してURLを返す。
 * Meet クラウド録画は "Meet Recording YYYY-MM-DD" のような命名でDriveに保存される。
 *
 * @param {object} course
 * @returns {string} Drive URL（見つからなければ空文字）
 */
function _findRecordingUrl(course) {
  try {
    const folderId = getConfig(CFG.REC_FOLDER_ID);
    if (!folderId) return '';

    const folder = DriveApp.getFolderById(folderId);
    const dateStr = Utilities.formatDate(course.startAt, 'Asia/Tokyo', 'yyyy-MM-dd');

    // "Meet Recording" + 日付 で検索
    const files = folder.searchFiles(
      `title contains "Meet Recording" and title contains "${dateStr}" and mimeType contains "video"`
    );

    // 見つかった最初のファイルのURLを返す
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

// ============================================================
// ユーティリティ
// ============================================================

/**
 * 取得対象コース（PENDING かつ待機時間経過済み）を取得する
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} courseSheet
 * @param {number} delayHours 待機時間（時間）
 * @param {Date} now 現在時刻
 * @returns {Array<object>} コース情報オブジェクト配列
 */
function _getPendingCourses(courseSheet, delayHours, now) {
  const lastRow = courseSheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = courseSheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const courses = [];

  rows.forEach((row, i) => {
    const id        = String(row[C_COURSE.ID - 1]).trim();
    const meetCode  = String(row[C_COURSE.MEET_CODE - 1]).trim();
    const endAt     = row[C_COURSE.END_AT - 1];
    const status    = String(row[C_COURSE.LOG_STATUS - 1]).trim();

    if (!id || !meetCode) return;
    if (status !== LOG_STATUS.PENDING) return;

    // 研修終了後 delayHours 経過していないものはスキップ
    if (!endAt || !(endAt instanceof Date)) return;
    const fetchableAfter = new Date(endAt.getTime() + delayHours * 3600000);
    if (now < fetchableAfter) {
      Logger.log(`スキップ（待機中）: [${id}] 取得可能: ${fetchableAfter.toLocaleString()}`);
      return;
    }

    courses.push({
      rowIndex: i + 2, // スプレッドシートの実際の行番号（ヘッダー行=1を考慮）
      id,
      name:     String(row[C_COURSE.NAME - 1]),
      meetCode,
      reqMin:   Number(row[C_COURSE.REQ_MIN - 1]) || 600,
      startAt:  row[C_COURSE.START_AT - 1],
      endAt,
    });
  });

  return courses;
}

/**
 * コースマスタのログ取得ステータスと実行日時を更新する
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowIndex 行番号
 * @param {string} status LOG_STATUS 定数
 * @param {Date} fetchedAt
 */
function _setCourseLogStatus(sheet, rowIndex, status, fetchedAt) {
  sheet.getRange(rowIndex, C_COURSE.LOG_STATUS).setValue(status);
  sheet.getRange(rowIndex, C_COURSE.FETCHED_AT).setValue(fetchedAt);
}

/**
 * 受講者マスタから「メールアドレス（小文字）→受講者情報」のマップを生成する
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object.<string, {empNo:string, name:string, dept:string}>}
 */
function _getMemberEmailMap(ss) {
  const sheet   = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  return rows.reduce((map, row) => {
    const email  = String(row[C_MEMBER.EMAIL - 1]).trim().toLowerCase();
    const active = row[C_MEMBER.ACTIVE - 1];
    if (email && active !== false) {
      map[email] = {
        empNo: String(row[C_MEMBER.EMP_NO - 1]),
        name:  String(row[C_MEMBER.NAME - 1]),
        dept:  String(row[C_MEMBER.DEPT - 1]),
      };
    }
    return map;
  }, {});
}

/**
 * 参加履歴シートから既存ログIDのSetを取得する（重複防止）
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} attendSheet
 * @returns {Set<string>}
 */
function _getExistingLogIds(attendSheet) {
  const lastRow = attendSheet.getLastRow();
  if (lastRow < 2) return new Set();
  return new Set(
    attendSheet.getRange(2, C_ATTEND.LOG_ID, lastRow - 1, 1)
      .getValues().map(r => String(r[0])).filter(Boolean)
  );
}

/**
 * ログIDを生成する（コースID + メール + 入室時刻ms のハッシュ的キー）
 * 完全一致の重複行を防ぐ。
 *
 * @param {string} courseId
 * @param {string} email
 * @param {Date} joinAt
 * @returns {string}
 */
function _buildLogId(courseId, email, joinAt) {
  const ts = joinAt instanceof Date ? joinAt.getTime() : joinAt;
  return `${courseId}_${email.toLowerCase()}_${ts}`;
}
