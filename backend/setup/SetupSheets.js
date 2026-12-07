function setupSheetsLogged_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const created = [];
  if (!ss.getSheetByName(EXAM.basicSheetName)) {
    const basic = ss.insertSheet(EXAM.basicSheetName);
    ensureSize_(basic, 13, 8);
    configureBasicSheet_(basic, []);
    created.push('基本パーツ');
  } else {
    const heading = ss.getSheetByName(EXAM.basicSheetName).getRange('B3');
    if (heading.getDisplayValue() === '順番') {
      heading.setValue('配置の左上セル')
        .setNote('例：C12。空欄と旧形式の数値は自動配置。次回の追加から適用します。');
    }
  }
  if (!ss.getSheetByName(EXAM.outputSheetName)) {
    const createdOutput = withDraftLock_(function () {
      if (ss.getSheetByName(EXAM.outputSheetName)) return false;
      // 出力だけが削除された場合、残っている管理情報を勝手に上書きしない。
      const previous = readDraft_();
      if (previous.parts.length) {
        throw new Error('「出力」シートはありませんが、以前の作業データが残っています。作業データを確認してからセットアップしてください。');
      }
      const templates = new Map(listBasicTemplates().map(function (template) { return [template.type, template]; }));
      const next = { parts: ['考査見出し', '得点枠', '年組氏名欄'].map(function (type, index) {
        return basicPartFromTemplate_(templates.get(type), index + 1, index + 1);
      }) };
      const output = ss.insertSheet(EXAM.outputSheetName);
      try {
        configureOutputSheet_(output);
        SpreadsheetApp.flush();
        commitDraft_(next, null, previous);
      } catch (error) {
        // この実行で新規作成したシートだけを取り除き、再実行可能にする。
        ss.deleteSheet(output);
        throw error;
      }
      return true;
    });
    if (createdOutput) created.push('出力');
  }
  logEvent_('info', 'setup_sheets', 'sheets_created', { createdCount: created.length });
  SpreadsheetApp.getUi().alert(created.length
    ? '「' + created.join('」「') + '」シートを作成しました。'
    : '「基本パーツ」「出力」シートはすでに存在します。');
}

/** モーダルへ渡す考査見出し・氏名欄・得点枠の元データ。 */
function configureBasicSheet_(sheet, previousRows) {
  sheet.getRange("A1:G2").merge()
    .setValue("基本パーツの元データ\n出力への追加は「パーツ編集」→「基本パーツ」から行います。")
    .setBackground("#17375e").setFontColor("#ffffff")
    .setFontWeight("bold").setWrap(true);
  sheet.getRange("A3:G3").setValues([[
    "使用", "配置の左上セル", "パーツ種類", "表示文字", "幅（列）", "高さ（行）", "後の空き（行）"
  ]]).setBackground("#d9eaf7").setFontWeight("bold").setWrap(true);
  sheet.getRange(EXAM.basicStartRow, 1, EXAM.basicRowCount, 7)
    .setBackground("#fff9e6");
  sheet.getRange("A4:A13").insertCheckboxes();
  sheet.getRange("C4:C13").setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["考査見出し", "年組氏名欄", "得点枠"], true)
      .setAllowInvalid(false).build()
  );
  if (previousRows.length) {
    // checkbox の false を維持しつつ、旧設定の入力を引き継ぐ。
    sheet.getRange(EXAM.basicStartRow, 1, Math.min(previousRows.length, EXAM.basicRowCount), 7)
      .setValues(previousRows.slice(0, EXAM.basicRowCount).map(function (r) {
        return [r[0] === true, r[1], r[2], r[3], r[4], r[5], r[6]];
      }));
  }
  sheet.getRange("A3:G3").setNotes([[
    "出力する行だけチェック", "例：C12。空欄と旧形式の数値は自動配置。次回の追加から適用します。", "プルダウンから選択",
    "考査見出しに表示する文字", "3～33。年組氏名欄は8～33。空欄は33",
    "2～20。空欄は既定値", "0～10。空欄は1"
  ]]);
  sheet.setColumnWidths(1, 2, 75);
  sheet.setColumnWidth(3, 145);
  sheet.setColumnWidth(4, 360);
  sheet.setColumnWidths(5, 3, 115);
  sheet.setFrozenRows(3);
}

/**
 * 出力シートをB4横想定のグリッドにする。
 */
function configureOutputSheet_(sheet) {
  ensureSize_(
    sheet,
    EXAM.outputRows + 1,
    EXAM.outputColumns + 1
  );

  sheet.setHiddenGridlines(true);
  sheet.setColumnWidths(
    1,
    sheet.getMaxColumns(),
    EXAM.cellSizePx
  );
  sheet.setRowHeights(
    1,
    EXAM.outputRows,
    EXAM.cellSizePx
  );
  sheet.getRange(
    1,
    1,
    sheet.getMaxRows(),
    sheet.getMaxColumns()
  ).setBackground("#e6e6e6");
  sheet.getRange(
    1,
    1,
    EXAM.outputRows,
    EXAM.outputColumns
  ).setBackground("#ffffff");
}
