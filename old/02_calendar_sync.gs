/**
 * @fileoverview フェーズ2: カレンダー同期
 * @description Googleカレンダーを差分同期し、Meetリンク付き研修イベントを
 *              コースマスタへ自動登録する。
 *
 *              同期方式: Calendar.Events.list() の syncToken を利用した差分同期。
 *              初回は全件取得し、次回以降は変更分のみ取得する（高速・API節約）。
 *              syncToken は ScriptProperties に保存。
 *
 *              トリガー: setupAllTriggers() で30分毎の時間ベーストリガーを設定。
 */

/**
 * カレンダーを差分同期してコースマスタを更新するメインエントリ
 * 30分毎のトリガーから呼ばれる。
 *
 * @example
 * syncCalendarToCourseMaster(); // 手動テスト実行も可
 */
function syncCalendarToCourseMaster() {
  const calendarId = getConfig(CFG.TRAINING_CALENDAR_ID);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const courseSheet = ss.getSheetByName(SHEET.COURSE);

  Logger.log('カレンダー同期開始');

  // syncToken を使った差分取得
  const { events, nextSyncToken } = _fetchCalendarEventsDelta(calendarId);
  Logger.log(`取得イベント数: ${events.length}`);

  if (events.length === 0) {
    Logger.log('差分なし。終了。');
    return;
  }

  // 既存コースマスタのカレンダーイベントIDセットを取得（重複登録防止）
  const existingEventIds = _getExistingCalendarEventIds(courseSheet);

  let registered = 0;
  let skipped = 0;

  events.forEach(event => {
    // 削除イベントはスキップ
    if (event.status === 'cancelled') return;

    // Meetリンクがないイベントはスキップ（研修以外の予定）
    const meetCode = _extractMeetCode(event);
    if (!meetCode) { skipped++; return; }

    // 既登録はスキップ
    if (existingEventIds.has(event.id)) {
      Logger.log(`スキップ（既登録）: ${event.summary}`);
      skipped++;
      return;
    }

    // コースIDを採番してコースマスタに追記
    const courseId = _generateCourseId(event.start);
    const startAt  = new Date(event.start.dateTime || event.start.date);
    const endAt    = new Date(event.end.dateTime   || event.end.date);

    courseSheet.appendRow([
      courseId,
      event.summary || '（タイトル未設定）',
      meetCode,
      600,                    // D: 修了必要時間（分）- 登録後に手動で変更する
      event.id,               // E: カレンダーイベントID
      startAt,                // F: 研修開始日時
      endAt,                  // G: 研修終了日時
      LOG_STATUS.PENDING,     // H: ログ取得ステータス
      '',                     // I: ログ取得実行日時（未取得）
      new Date(),             // J: 登録日時
    ]);

    Logger.log(`登録: [${courseId}] ${event.summary || '（タイトル未設定）'} / Meet: ${meetCode}`);
    registered++;
  });

  // 次回差分取得用 syncToken を保存
  if (nextSyncToken) {
    PropertiesService.getScriptProperties()
      .setProperty(PROP.CAL_SYNC_TOKEN, nextSyncToken);
  }

  Logger.log(`カレンダー同期完了 - 登録: ${registered}件, スキップ: ${skipped}件`);
}

// ============================================================
// カレンダー差分取得
// ============================================================

/**
 * Calendar Advanced Service を使い、差分イベントと次回 syncToken を返す。
 * 初回は全件取得（syncToken なし）、2回目以降は差分のみ取得。
 *
 * @param {string} calendarId
 * @returns {{ events: object[], nextSyncToken: string }}
 */
function _fetchCalendarEventsDelta(calendarId, retried) {
  const hasRetried = retried === true;
  const props = PropertiesService.getScriptProperties();
  const storedToken = props.getProperty(PROP.CAL_SYNC_TOKEN);

  let params = {
    maxResults: 500,
    singleEvents: true,   // 繰り返しイベントを展開
    orderBy: 'startTime',
  };

  if (storedToken) {
    // 差分取得モード
    params.syncToken = storedToken;
  } else {
    // 初回: 過去30日〜未来180日を取得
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
      // syncToken 失効（Gone）→ トークン削除して全件再取得
      // 2回目も410なら無限再帰を避けて異常終了する
      if (hasRetried) {
        throw new Error('syncTokenを再取得しても410エラーが継続しました。手動で再実行してください。');
      }
      Logger.log('syncToken 失効。全件再取得します。');
      props.deleteProperty(PROP.CAL_SYNC_TOKEN);
      return _fetchCalendarEventsDelta(calendarId, true); // 再試行は1回のみ
    }
    throw e;
  }

  return { events: allEvents, nextSyncToken };
}

// ============================================================
// Meetコード抽出
// ============================================================

/**
 * カレンダーイベントオブジェクトから Meetコード（abc-defg-hij形式）を抽出する。
 * conferenceData を持たないイベントは null を返す。
 *
 * @param {object} event Calendar.Events.list のアイテム
 * @returns {string|null} Meetコード
 *
 * @example
 * _extractMeetCode(event); // => "abc-defg-hij"
 */
function _extractMeetCode(event) {
  // パターン1: conferenceData から取得（最も確実）
  const cd = event.conferenceData;
  if (cd && cd.entryPoints) {
    const videoEp = cd.entryPoints.find(ep => ep.entryPointType === 'video');
    if (videoEp && videoEp.uri) {
      // "https://meet.google.com/abc-defg-hij" → "abc-defg-hij"
      const m = videoEp.uri.match(/meet\.google\.com\/([a-z]{3}-[a-z]{4}-[a-z]{3})/i);
      if (m) return m[1].toLowerCase();
    }
  }

  // パターン2: description に Meet URL が含まれる場合のフォールバック
  if (event.description) {
    const m = event.description.match(/meet\.google\.com\/([a-z]{3}-[a-z]{4}-[a-z]{3})/i);
    if (m) return m[1].toLowerCase();
  }

  return null;
}

// ============================================================
// ユーティリティ
// ============================================================

/**
 * コースマスタから登録済みカレンダーイベントIDのSetを返す
 * @param {GoogleAppsScript.Spreadsheet.Sheet} courseSheet
 * @returns {Set<string>}
 */
function _getExistingCalendarEventIds(courseSheet) {
  const lastRow = courseSheet.getLastRow();
  if (lastRow < 2) return new Set();

  const ids = courseSheet
    .getRange(2, C_COURSE.CAL_EVENT_ID, lastRow - 1, 1)
    .getValues()
    .map(r => String(r[0]).trim())
    .filter(Boolean);
  return new Set(ids);
}

/**
 * コースIDを採番する（日付ベース + 連番）
 * 例: COURSE-20240401-001
 *
 * @param {{ dateTime?: string, date?: string }} start カレンダーイベントの開始情報
 * @returns {string}
 */
function _generateCourseId(start) {
  const d = new Date(start.dateTime || start.date);
  const dateStr = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyyMMdd');
  const seq = String(Date.now()).slice(-3); // ミリ秒末3桁で衝突を減らす
  return `COURSE-${dateStr}-${seq}`;
}
