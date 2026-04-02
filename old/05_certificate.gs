/**
 * @fileoverview フェーズ5: 修了証自動発行
 * @description 修了判定で新規修了となった受講者に対し、
 *              1. Googleドキュメントテンプレートを複製
 *              2. プレースホルダに受講者情報を埋め込み
 *              3. PDF化してGoogle Driveに保存
 *              4. GmailでPDF添付メールを送信
 *              5. 修了管理シートの発行済みフラグとURLを更新
 *              の一連のフローを実行する。
 *
 *              【テンプレートの準備】
 *              Googleドキュメントで修了証を作成し、以下のプレースホルダを埋め込む:
 *              {{氏名}} {{コース名}} {{修了日}} {{社員番号}} {{部署}} {{発行日}}
 *              作成後、ドキュメントIDを設定シートの CERT_TEMPLATE_DOC_ID に入力する。
 */

/**
 * 修了判定から渡された新規修了者リストに対して修了証を発行する。
 * 04_completion.gs の runDailyCompletion() から呼ばれる。
 *
 * @param {Array<{member:object, course:object, completeDate:Date, rowIndex?:number}>} completedList
 */
function issueCertificatesForList(completedList) {
  Logger.log(`=== 修了証発行開始: ${completedList.length}件 ===`);

  completedList.forEach((item, idx) => {
    try {
      Logger.log(`  [${idx + 1}/${completedList.length}] ${item.member.name} / ${item.course.name}`);
      _issueSingleCertificate(item.member, item.course, item.completeDate, item.rowIndex);
      Utilities.sleep(2000); // Drive/Gmail API レート制限対策
    } catch (e) {
      Logger.log(`  ERROR: ${item.member.name} - ${e.message}`);
      notifyAdmin(
        `[eラーニング] 修了証発行エラー: ${item.member.name}`,
        `受講者: ${item.member.name} (${item.member.empNo})\nコース: ${item.course.name}\nエラー: ${e.message}`
      );
    }
  });

  Logger.log('=== 修了証発行完了 ===');
}

/**
 * 修了管理シートの未発行行を手動で再発行するためのエントリ。
 * GASエディタから手動実行する（発行失敗のリカバリ用）。
 *
 * @example
 * reissueUnissuedCertificates(); // 手動再発行
 */
function reissueUnissuedCertificates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet   = ss.getSheetByName(SHEET.COMPLETE);
  const members = _buildMemberMap(ss);
  const courses = _buildCourseMap(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('修了管理にデータなし'); return; }

  const rows = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  const targets = [];

  rows.forEach((row, i) => {
    const issued       = row[C_COMPLETE.ISSUED - 1];
    const completeDate = row[C_COMPLETE.COMPLETE_DATE - 1];
    if (issued === true || !completeDate) return; // 発行済み or 未修了はスキップ

    const empNo    = String(row[C_COMPLETE.EMP_NO - 1]).trim();
    const courseId = String(row[C_COMPLETE.COURSE_ID - 1]).trim();
    const member   = members[empNo];
    const course   = courses[courseId];
    if (!member || !course) return;

    targets.push({ member, course, completeDate, rowIndex: i + 2 });
  });

  Logger.log(`未発行件数: ${targets.length}件`);
  if (targets.length > 0) issueCertificatesForList(targets);
}

// ============================================================
// 修了証発行コア処理
// ============================================================

/**
 * 1件の修了証発行を実行する
 *
 * @param {object} member  { empNo, name, email, dept }
 * @param {object} course  { id, name, reqMin }
 * @param {Date}   completeDate 修了日
 * @param {number} [rowIndex]   修了管理シートの行番号（更新用）
 */
function _issueSingleCertificate(member, course, completeDate, rowIndex) {
  const templateDocId = getConfig(CFG.CERT_TEMPLATE_DOC_ID);
  const folderId      = getConfig(CFG.CERT_OUTPUT_FOLDER_ID);

  // ① テンプレートを複製
  const fileName  = `修了証_${member.name}_${course.name}_${_formatDate(completeDate)}`;
  const copiedDoc = _copyTemplate(templateDocId, fileName, folderId);

  // ② プレースホルダ置換
  _fillPlaceholders(copiedDoc, member, course, completeDate);

  // ③ PDF化してDriveに保存
  const pdfFile = _exportAsPdf(copiedDoc, fileName, folderId);

  // ④ 複製したDocxを削除（PDFだけ残す）
  DriveApp.getFileById(copiedDoc.getId()).setTrashed(true);

  // ⑤ Gmailで送信
  const ccEmails = _parseCcEmails(getConfig(CFG.COMPLETE_NOTIFY_CC));
  _sendCertificateEmail(member, course, completeDate, pdfFile, ccEmails);

  // ⑥ 修了管理シートを更新
  if (rowIndex) {
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET.COMPLETE);
    sheet.getRange(rowIndex, C_COMPLETE.ISSUED).setValue(true);
    sheet.getRange(rowIndex, C_COMPLETE.CERT_URL).setValue(pdfFile.getUrl());
    sheet.getRange(rowIndex, C_COMPLETE.UPDATED_AT).setValue(new Date());
  }

  Logger.log(`  ✅ 発行完了: ${member.name} / ${course.name} → ${pdfFile.getUrl()}`);
}

// ============================================================
// テンプレート操作
// ============================================================

/**
 * Googleドキュメントのテンプレートを複製して指定フォルダに保存する
 *
 * @param {string} templateDocId テンプレートのドキュメントID
 * @param {string} fileName      複製後のファイル名
 * @param {string} folderId      保存先フォルダID
 * @returns {GoogleAppsScript.Document.Document} 複製されたドキュメント
 */
function _copyTemplate(templateDocId, fileName, folderId) {
  const templateFile = DriveApp.getFileById(templateDocId);
  const folder       = DriveApp.getFolderById(folderId);
  const copiedFile   = templateFile.makeCopy(fileName, folder);
  return DocumentApp.openById(copiedFile.getId());
}

/**
 * ドキュメント内の全プレースホルダを受講者情報で置換する
 *
 * @param {GoogleAppsScript.Document.Document} doc
 * @param {object} member
 * @param {object} course
 * @param {Date}   completeDate
 */
function _fillPlaceholders(doc, member, course, completeDate) {
  const body    = doc.getBody();
  const issueDate = new Date();

  const replacements = {
    [PLACEHOLDER.NAME]:          member.name,
    [PLACEHOLDER.COURSE_NAME]:   course.name,
    [PLACEHOLDER.COMPLETE_DATE]: _formatDate(completeDate),
    [PLACEHOLDER.EMP_NO]:        member.empNo,
    [PLACEHOLDER.DEPT]:          member.dept || '',
    [PLACEHOLDER.ISSUE_DATE]:    _formatDate(issueDate),
  };

  Object.entries(replacements).forEach(([placeholder, value]) => {
    body.replaceText(
      placeholder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), // 特殊文字をエスケープ
      value
    );
  });

  doc.saveAndClose();
}

/**
 * Googleドキュメントを PDF に変換して Drive に保存する
 *
 * @param {GoogleAppsScript.Document.Document} doc
 * @param {string} fileName ファイル名（.pdf拡張子なしでOK）
 * @param {string} folderId 保存先フォルダID
 * @returns {GoogleAppsScript.Drive.File} 保存された PDF ファイル
 */
function _exportAsPdf(doc, fileName, folderId) {
  const blob   = DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF);
  blob.setName(`${fileName}.pdf`);
  const folder = DriveApp.getFolderById(folderId);
  return folder.createFile(blob);
}

// ============================================================
// メール送信
// ============================================================

/**
 * 修了証PDFを添付して受講者本人にメール送信する
 *
 * @param {object} member
 * @param {object} course
 * @param {Date}   completeDate
 * @param {GoogleAppsScript.Drive.File} pdfFile
 * @param {string[]} ccEmails
 */
function _sendCertificateEmail(member, course, completeDate, pdfFile, ccEmails) {
  const subject = `【修了証】${course.name} 修了のお知らせ`;

  const body = [
    `${member.name} 様`,
    '',
    `この度、下記の研修を修了されましたのでお知らせします。`,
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
    name:        '社内研修管理システム',
    attachments: [pdfFile.getBlob()],
    replyTo:     getConfig(CFG.ADMIN_EMAIL),
  };
  if (ccEmails.length > 0) options.cc = ccEmails.join(',');

  GmailApp.sendEmail(member.email, subject, body, options);
  Logger.log(`  メール送信: ${member.email}`);
}

// ============================================================
// ユーティリティ
// ============================================================

/**
 * 日付を「yyyy年MM月dd日」形式にフォーマットする
 * @param {Date} date
 * @returns {string}
 */
function _formatDate(date) {
  return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy年MM月dd日');
}

/**
 * CC設定文字列（カンマ区切り）をメールアドレス配列にパースする
 * @param {string} ccStr
 * @returns {string[]}
 */
function _parseCcEmails(ccStr) {
  if (!ccStr) return [];
  return ccStr.split(',').map(s => s.trim()).filter(Boolean);
}

/**
 * 受講者マスタを「社員番号 → 受講者情報」のMapとして返す（再発行用）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object.<string, object>}
 */
function _buildMemberMap(ss) {
  const sheet   = ss.getSheetByName(SHEET.MEMBER);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  return sheet.getRange(2, 1, lastRow - 1, 6).getValues()
    .reduce((map, row) => {
      const empNo = String(row[C_MEMBER.EMP_NO - 1]).trim();
      if (empNo) map[empNo] = {
        empNo,
        name:  String(row[C_MEMBER.NAME - 1]).trim(),
        email: String(row[C_MEMBER.EMAIL - 1]).trim(),
        dept:  String(row[C_MEMBER.DEPT - 1]).trim(),
      };
      return map;
    }, {});
}

/**
 * コースマスタを「コースID → コース情報」のMapとして返す（再発行用）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object.<string, object>}
 */
function _buildCourseMap(ss) {
  const sheet   = ss.getSheetByName(SHEET.COURSE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  return sheet.getRange(2, 1, lastRow - 1, 10).getValues()
    .reduce((map, row) => {
      const id = String(row[C_COURSE.ID - 1]).trim();
      if (id) map[id] = {
        id,
        name:   String(row[C_COURSE.NAME - 1]).trim(),
        reqMin: Number(row[C_COURSE.REQ_MIN - 1]) || 600,
      };
      return map;
    }, {});
}
