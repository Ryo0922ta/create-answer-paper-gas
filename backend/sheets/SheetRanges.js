function ensureSize_(sheet, rows, columns) {
  if (sheet.getMaxRows() < rows) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      rows - sheet.getMaxRows()
    );
  }

  if (sheet.getMaxColumns() < columns) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      columns - sheet.getMaxColumns()
    );
  }
}

function getBasicSheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(EXAM.basicSheetName);
  if (!sheet) throw new Error("「基本パーツ」シートがありません。setupSheets() を実行してください。");
  return sheet;
}

function readBasicTemplateRows_() {
  return getBasicSheet_().getRange(EXAM.basicStartRow, 1, EXAM.basicRowCount, 7).getValues();
}

function outputA1_(rect) {
  function column(n) {
    let value = '';
    while (n) { n--; value = String.fromCharCode(65 + n % 26) + value; n = Math.floor(n / 26); }
    return value;
  }
  return column(rect.column) + rect.row + ':' +
    column(rect.column + rect.width - 1) + (rect.row + rect.height - 1);
}

function outputMergeRect_(m) {
  const row = m.startRowIndex == null ? 0 : m.startRowIndex;
  const col = m.startColumnIndex == null ? 0 : m.startColumnIndex;
  if (!Number.isInteger(row) || !Number.isInteger(col) || !Number.isInteger(m.endRowIndex) ||
      !Number.isInteger(m.endColumnIndex) || m.endRowIndex <= row || m.endColumnIndex <= col) {
    throw new Error('結合セルの範囲を読み取れませんでした。配置を中止しました。');
  }
  return { row: row + 1, column: col + 1, height: m.endRowIndex - row, width: m.endColumnIndex - col };
}
