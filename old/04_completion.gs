/**
 * @fileoverview フェーズ4: 受講時間累計・修了判定
 * @description 参加履歴シートをもとに受講者×コースの累計受講時間を集計し、
 *              修了管理シートを更新する。修了条件（累計≥必要時間）に達した
 *              受講者は修了日を記録し、修了証発行フローを起動する。
 *
 *              トリガー: setupAllTriggers() で毎日4:00に実行。
 *              （Meetログ取得 3:00 → 修了判定 4:00 の順に動く）
 */

/**
 * 修了判定メインエントリ
 * 全アクティブ受講者×全FETCHEDコースの累計時間を計算し修了管理を更新する。
 *
 * @example
 * runDailyCompletion(); // 手動テスト実行も可
 */
function runDailyCompletion() {
  const lock = LockService.getScriptLock();
  try {
    // 同時実行防止（トリガー重複などで2重実行しないよう）
    lock.waitLock(30000);
  } catch (e) {
    Logger.log('ロック取得失敗。別の実行が進行中の可能性があります。');
    return;
  }

  try {
    Logger.log('=== 修了判定開始 ===');
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // データ取得
    const members     = _getActiveMembers(ss);
    const courses     = _getAllCourses(ss);
    const attendLogs  = _getAllAttendLogs(ss);
    const completeMap = _getCompleteMap(ss); // 既存の修了管理を Map で保持

    Logger.log(`受講者: ${members.length}人 / コース: ${courses.length}件 / ログ: ${attendLogs.length}行`);

    if (members.length === 0 || courses.length === 0) {
      Logger.log('受講者またはコースが0件。終了。');
      return;
    }

    // 参加履歴を [courseId_email → 合計分] のMapに集計
    const timeMap = _buildTimeMap(attendLogs);

    const newlyCompleted = [];
    const completeSheet  = ss.getSheetByName(SHEET.COMPLETE);

    members.forEach(member => {
      courses.forEach(course => {
        const key      = `${course.id}_${member.email.toLowerCase()}`;
        const totalMin = timeMap[key] || 0;
        const reqMin   = course.reqMin;
        const mapKey   = `${member.empNo}_${course.id}`;

        const existing = completeMap[mapKey];

        if (!existing) {
          // 修了管理に行がない → 新規挿入
          const completeDate = (totalMin >= reqMin) ? new Date() : '';
          const issued       = false;
          const row = [
            member.empNo, member.name, member.email,
            course.id, course.name,
            totalMin, reqMin,
            completeDate, issued, '', new Date(),
          ];
          completeSheet.appendRow(row);
          const newRowIndex = completeSheet.getLastRow();

          if (totalMin >= reqMin) {
            newlyCompleted.push({ member, course, completeDate, rowIndex: newRowIndex });
            Logger.log(`🎓 初回修了: ${member.name} / ${course.name} (${totalMin}分)`);
          }

        } else {
          // 既存行を更新（累計時間・最終更新日時）
          const wasComplete = existing.completeDate !== '';
          const nowComplete = totalMin >= reqMin;

          // 累計時間は常に更新
          completeSheet.getRange(existing.rowIndex, C_COMPLETE.TOTAL_MIN).setValue(totalMin);
          completeSheet.getRange(existing.rowIndex, C_COMPLETE.UPDATED_AT).setValue(new Date());

          if (!wasComplete && nowComplete) {
            // 今回初めて修了条件達成
            const completeDate = new Date();
            completeSheet.getRange(existing.rowIndex, C_COMPLETE.COMPLETE_DATE).setValue(completeDate);
            newlyCompleted.push({ member, course, completeDate, rowIndex: existing.rowIndex });
            Logger.log(`🎓 修了達成: ${member.name} / ${course.name} (${totalMin}分 / 必要: ${reqMin}分)`);
          }
        }
      });
    });

    Logger.log(`新規修了者: ${newlyCompleted.length}人`);

    // 修了証発行を起動
    if (newlyCompleted.length > 0) {
      issueCertificatesForList(newlyCompleted);
    }

    Logger.log('=== 修了判定完了 ===');
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// データ取得ヘルパー
// ============================================================

/**
 * 有効な受講者マスタを配列で返す
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Array<{empNo:string, name:string, email:string, dept:string, type:string}>}
 */
function _getActiveMembers(ss) {
  const sheet   = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 6).getValues()
    .filter(row => row[C_MEMBER.ACTIVE - 1] === true && String(row[C_MEMBER.EMAIL - 1]).trim())
    .map(row => ({
      empNo: String(row[C_MEMBER.EMP_NO - 1]).trim(),
      name:  String(row[C_MEMBER.NAME - 1]).trim(),
      email: String(row[C_MEMBER.EMAIL - 1]).trim(),
      dept:  String(row[C_MEMBER.DEPT - 1]).trim(),
      type:  String(row[C_MEMBER.TYPE - 1]).trim(),
    }));
}

/**
 * コースマスタを配列で返す（ステータス問わず全件）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Array<{id:string, name:string, reqMin:number}>}
 */
function _getAllCourses(ss) {
  const sheet   = ss.getSheetByName(SHEET.COURSE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 10).getValues()
    .filter(row => String(row[C_COURSE.ID - 1]).trim())
    .map(row => ({
      id:     String(row[C_COURSE.ID - 1]).trim(),
      name:   String(row[C_COURSE.NAME - 1]).trim(),
      reqMin: Number(row[C_COURSE.REQ_MIN - 1]) || 600,
    }));
}

/**
 * 参加履歴全件を配列で返す
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Array<{courseId:string, email:string, durMin:number}>}
 */
function _getAllAttendLogs(ss) {
  const sheet   = ss.getSheetByName(SHEET.ATTEND);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 11).getValues()
    .filter(row => String(row[C_ATTEND.COURSE_ID - 1]).trim())
    .map(row => ({
      courseId: String(row[C_ATTEND.COURSE_ID - 1]).trim(),
      email:    String(row[C_ATTEND.EMAIL - 1]).trim().toLowerCase(),
      durMin:   Number(row[C_ATTEND.DUR_MIN - 1]) || 0,
    }));
}

/**
 * 修了管理シートを「社員番号_コースID → 行情報」のMapとして返す
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object.<string, {rowIndex:number, completeDate:Date|string, issued:boolean}>}
 */
function _getCompleteMap(ss) {
  const sheet   = ss.getSheetByName(SHEET.COMPLETE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const rows = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  const map  = {};

  rows.forEach((row, i) => {
    const empNo    = String(row[C_COMPLETE.EMP_NO - 1]).trim();
    const courseId = String(row[C_COMPLETE.COURSE_ID - 1]).trim();
    if (!empNo || !courseId) return;
    map[`${empNo}_${courseId}`] = {
      rowIndex:     i + 2, // ヘッダー行=1を考慮した実際の行番号
      totalMin:     Number(row[C_COMPLETE.TOTAL_MIN - 1]) || 0,
      completeDate: row[C_COMPLETE.COMPLETE_DATE - 1],
      issued:       row[C_COMPLETE.ISSUED - 1] === true,
    };
  });
  return map;
}

/**
 * 参加履歴ログを「courseId_email → 合計受講分数」のMapに集計する
 * 複数セッションがある場合は合算（同日に接続切れ・再接続があった場合など）
 *
 * @param {Array<{courseId:string, email:string, durMin:number}>} logs
 * @returns {Object.<string, number>}
 */
function _buildTimeMap(logs) {
  return logs.reduce((map, log) => {
    const key  = `${log.courseId}_${log.email}`;
    map[key]   = (map[key] || 0) + log.durMin;
    return map;
  }, {});
}
