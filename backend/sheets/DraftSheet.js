/** 出力シートで編集中の内容。設定シートとは独立して保持する。 */
const DRAFT = {
  sheetName: '配置データ',
  legacySheetName: '作業データ',
  version: 'answer-paper-draft-v1',
  chunkSize: 20000,
  basicHeaderRow: 64,
  basicFirstRow: 65,
};

function draftSheet_(ss, create) {
  let sheet = ss.getSheetByName(DRAFT.sheetName);
  const legacy = ss.getSheetByName(DRAFT.legacySheetName);
  if (sheet && legacy) {
    throw new Error('「配置データ」と旧「作業データ」が両方あります。内容を確認してください。');
  }
  if (legacy) {
    legacy.setName(DRAFT.sheetName);
    sheet = legacy;
  }
  if (!sheet && create) {
    sheet = ss.insertSheet(DRAFT.sheetName);
  }
  if (sheet && sheet.isSheetHidden()) sheet.showSheet();
  return sheet;
}

function readDraft_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = draftSheet_(ss, false);
  if (!sheet) {
    const draft = initialDraft_(ss);
    writeDraft_(draft);
    logEvent_('info', 'draft_read', 'initialized', draftLogCounts_(draft));
    return draft;
  }
  const header = sheet.getRange('A1:B1').getValues()[0];
  if (header[0] !== DRAFT.version) {
    throw new Error('「配置データ」シートが別の形式です。内容を確認してください。');
  }
  const count = Number(header[1]);
  if (!Number.isInteger(count) || count < 1 || count > 100) {
    throw new Error('作業データの形式を確認してください。');
  }
  const raw = sheet.getRange(2, 1, count, 1).getValues()
    .map(function (row) { return String(row[0] || ''); }).join('');
  let draft;
  try { draft = JSON.parse(raw); }
  catch (_) { throw new Error('作業データを読み取れません。'); }
  if (!draft || !Array.isArray(draft.parts)) throw new Error('作業データの形式を確認してください。');
  logEvent_('info', 'draft_read', 'loaded', draftLogCounts_(draft));
  return draft;
}

function initialDraft_(ss) {
  return { parts: [] };
}

function writeDraft_(draft) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = draftSheet_(ss, true);
  const raw = JSON.stringify(draft);
  const chunks = raw.match(new RegExp('[\\s\\S]{1,' + DRAFT.chunkSize + '}', 'g')) || [''];
  if (chunks.length > 100) throw new Error('作業データが大きすぎます。');
  ensureSize_(sheet, chunks.length + 1, 2);
  const previous = Number(sheet.getRange('B1').getValue()) || 0;
  sheet.getRange(2, 1, Math.max(previous, chunks.length, 1), 1).clearContent();
  sheet.getRange(2, 1, chunks.length, 1).setValues(chunks.map(function (chunk) { return [chunk]; }));
  sheet.getRange('A1:B1').setValues([[DRAFT.version, chunks.length]]);
}
