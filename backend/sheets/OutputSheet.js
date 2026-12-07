function outputReadGrid_(sheet) {
  return withOperationLog_('read_output', function () {
    return outputReadGridLogged_(sheet);
  });
}

function outputReadGridLogged_(sheet) {
  const ss = sheet.getParent();
  const result = Sheets.Spreadsheets.get(ss.getId(), {
    ranges: ["'" + sheet.getName().replace(/'/g, "''") + "'!A1:BT51"],
    fields: 'sheets(properties(sheetId,gridProperties(rowCount,columnCount)),data(startRow,startColumn,rowData(values(userEnteredValue,effectiveValue,userEnteredFormat,note,dataValidation,textFormatRuns))),merges)',
  });
  if (!result.sheets || result.sheets.length !== 1) throw new Error('出力シートを読み取れませんでした。');
  const data = result.sheets[0];
  const props = data.properties, block = data.data && data.data[0];
  if (!props || (props.sheetId == null ? 0 : props.sheetId) !== sheet.getSheetId() || !props.gridProperties ||
      props.gridProperties.rowCount < EXAM.outputRows || props.gridProperties.columnCount < EXAM.outputColumns ||
      !block || (block.startRow || 0) !== 0 || (block.startColumn || 0) !== 0 ||
      (block.rowData != null && !Array.isArray(block.rowData)) ||
      (data.merges != null && !Array.isArray(data.merges))) {
    throw new Error('出力シートの範囲を完全に読み取れませんでした。配置を中止しました。');
  }
  if (sheet.getImages().length || sheet.getDrawings().length) {
    throw new Error('出力シートに画像または図形があります。重なりを確認できないため配置を中止しました。');
  }
  const rows = block.rowData || [];
  if (rows.length > EXAM.outputRows || rows.some(function (row) {
    return !row || (row.values != null && (!Array.isArray(row.values) || row.values.length > EXAM.outputColumns));
  })) throw new Error('出力シートのセル情報を読み取れませんでした。');
  const merges = data.merges || [];
  merges.forEach(outputMergeRect_);
  return { rows: rows, merges: merges };
}

/** 配置先のみを読み取り、通常の出力グリッドと同じ座標へ戻す。 */
function outputReadRanges_(sheet, rects) {
  return withOperationLog_('read_output_ranges', function () {
    const prefix = "'" + sheet.getName().replace(/'/g, "''") + "'!";
    const result = Sheets.Spreadsheets.get(sheet.getParent().getId(), {
      ranges: rects.map(function (r) { return prefix + outputA1_(r); }),
      fields: 'sheets(properties(sheetId,gridProperties(rowCount,columnCount)),data(startRow,startColumn,rowData(values(userEnteredValue,effectiveValue,userEnteredFormat,note,dataValidation,textFormatRuns))),merges)',
    });
    if (sheet.getImages().length || sheet.getDrawings().length) {
      throw new Error('出力シートに画像または図形があります。重なりを確認できないため配置を中止しました。');
    }
    return outputGridFromRanges_(sheet, result, rects);
  });
}

function outputGridFromRanges_(sheet, result, rects) {
    const data = result && result.sheets && result.sheets.length === 1 && result.sheets[0];
    const props = data && data.properties;
    if (!props || (props.sheetId == null ? 0 : props.sheetId) !== sheet.getSheetId() || !props.gridProperties ||
        props.gridProperties.rowCount < EXAM.outputRows || props.gridProperties.columnCount < EXAM.outputColumns ||
        !Array.isArray(data.data) || data.data.length !== rects.length ||
        (data.merges != null && !Array.isArray(data.merges))) {
      throw new Error('配置先を完全に読み取れませんでした。配置を中止しました。');
    }
    const rows = [];
    data.data.forEach(function (block, index) {
      const rect = rects[index];
      if (!block || (block.startRow || 0) !== rect.row - 1 ||
          (block.startColumn || 0) !== rect.column - 1 ||
          (block.rowData != null && !Array.isArray(block.rowData)) ||
          (block.rowData || []).length > rect.height) {
        throw new Error('配置先のセル情報を読み取れませんでした。');
      }
      (block.rowData || []).forEach(function (row, rowOffset) {
        if (!row || (row.values != null && (!Array.isArray(row.values) || row.values.length > rect.width))) {
          throw new Error('配置先のセル情報を読み取れませんでした。');
        }
        const rowIndex = rect.row - 1 + rowOffset;
        if (!rows[rowIndex]) rows[rowIndex] = {values: []};
        (row.values || []).forEach(function (cell, colOffset) {
          rows[rowIndex].values[rect.column - 1 + colOffset] = cell;
        });
      });
    });
    const merges = data.merges || [];
    merges.forEach(outputMergeRect_);
    return {rows: rows, merges: merges};
}

function outputBatchUpdate_(ss, output, request, responseRects) {
  if (responseRects) {
    const prefix = "'" + output.getName().replace(/'/g, "''") + "'!";
    request.includeSpreadsheetInResponse = true;
    request.responseIncludeGridData = true;
    request.responseRanges = responseRects.map(function (r) { return prefix + outputA1_(r); });
    return Sheets.Spreadsheets.batchUpdate(request, ss.getId(), {fields:
      'updatedSpreadsheet(sheets(properties(sheetId,gridProperties(rowCount,columnCount)),data(startRow,startColumn,rowData(values(userEnteredValue,effectiveValue,userEnteredFormat,note,dataValidation,textFormatRuns))),merges))'});
  }
  return Sheets.Spreadsheets.batchUpdate(request, ss.getId());
}

/** 変更したセル範囲だけを、更新前に読み取った状態に戻す。 */
function restoreOutputRanges_(ss, sheet, grid, rects, drawnMerges) {
  const requests = [];
  const sheetId = sheet.getSheetId();
  const merges = [];
  if (drawnMerges) drawnMerges.forEach(function (range) {
    requests.push({ unmergeCells: { range: range } });
  });
  rects.forEach(function (r) {
    const range = { sheetId: sheetId, startRowIndex: r.row - 1,
      endRowIndex: r.row - 1 + r.height, startColumnIndex: r.column - 1,
      endColumnIndex: r.column - 1 + r.width };
    if (!drawnMerges) requests.push({ unmergeCells: { range: range } });
    const rows = [];
    for (let row = r.row - 1; row < r.row - 1 + r.height; row++) {
      const source = (grid.rows[row] && grid.rows[row].values) || [];
      const values = [];
      for (let col = r.column - 1; col < r.column - 1 + r.width; col++) {
        const cell = Object.assign({}, source[col] || {});
        delete cell.effectiveValue;
        values.push(cell);
      }
      rows.push({ values: values });
    }
    requests.push({ updateCells: { start: { sheetId: sheetId, rowIndex: r.row - 1,
      columnIndex: r.column - 1 }, rows: rows,
      fields: 'userEnteredValue,userEnteredFormat,note,dataValidation,textFormatRuns' } });
    grid.merges.forEach(function (merge) {
      const original = outputMergeRect_(merge);
      if (!outputOverlap_(r, original)) return;
      if (original.row < r.row || original.column < r.column ||
          original.row + original.height > r.row + r.height ||
          original.column + original.width > r.column + r.width) return;
      const key = outputA1_(original);
      if (!merges.some(function (item) { return item.key === key; })) {
        merges.push({ key: key, rect: original });
      }
    });
  });
  merges.forEach(function (item) {
    const r = item.rect;
    requests.push({ mergeCells: { range: { sheetId: sheetId, startRowIndex: r.row - 1,
      endRowIndex: r.row - 1 + r.height, startColumnIndex: r.column - 1,
      endColumnIndex: r.column - 1 + r.width }, mergeType: 'MERGE_ALL' } });
  });
  Sheets.Spreadsheets.batchUpdate({ requests: requests }, ss.getId());
}

/** 既存の描画関数を Sheets API の一括リクエストに変換する。 */
function outputDrawRequests_(sheetId, plan) {
  const requests = [];
  function rangeOf(row, column, height, width) {
    return { sheetId: sheetId, startRowIndex: row - 1, endRowIndex: row - 1 + height,
      startColumnIndex: column - 1, endColumnIndex: column - 1 + width };
  }
  plan.removals.forEach(function (entry) {
    const r = entry.rect, range = rangeOf(r.row, r.column, r.height, r.width);
    requests.push({ unmergeCells: { range: range } });
    requests.push({ updateCells: { range: range, fields: 'userEnteredValue,userEnteredFormat,note,dataValidation,textFormatRuns' } });
    requests.push({ repeatCell: { range: range, cell: { userEnteredFormat: { backgroundColor: {red:1,green:1,blue:1} } },
      fields: 'userEnteredFormat.backgroundColor' } });
  });
  const ranges = [];
  const sheet = { getRange: function (row, column, height, width) {
    const record = { range: rangeOf(row, column, height, width), format: {}, merge: false, border: false };
    ranges.push(record);
    const api = {};
    api.merge = function () { record.merge = true; return api; };
    api.setNumberFormat = function () { record.format.numberFormat = { type: 'TEXT' }; return api; };
    api.setValue = function (value) { record.value = String(value); return api; };
    api.setFontFamily = function (value) { record.format.textFormat = record.format.textFormat || {}; record.format.textFormat.fontFamily = value; return api; };
    api.setFontSize = function (value) { record.format.textFormat = record.format.textFormat || {}; record.format.textFormat.fontSize = value; return api; };
    api.setFontWeight = function (value) { record.format.textFormat = record.format.textFormat || {}; record.format.textFormat.bold = value === 'bold'; return api; };
    api.setHorizontalAlignment = function (value) { record.format.horizontalAlignment = value.toUpperCase(); return api; };
    api.setVerticalAlignment = function (value) { record.format.verticalAlignment = value === 'middle' ? 'MIDDLE' : value.toUpperCase(); return api; };
    api.setBorder = function () { record.border = true; return api; };
    return api;
  } };
  plan.additions.forEach(function (entry) {
    const r = entry.rect, placement = {part: entry.part, row: r.row, column: r.column};
    if (entry.part.kind === 'basic') drawBasic_(sheet, placement);
    else drawQuestion_(sheet, placement);
  });
  ranges.forEach(function (item) {
    if (item.merge) requests.push({mergeCells: {range:item.range, mergeType:'MERGE_ALL'}});
    const fields = Object.keys(item.format).map(function (key) { return 'userEnteredFormat.' + key; }).join(',');
    if (fields) requests.push({repeatCell: {range:item.range, cell:{userEnteredFormat:item.format}, fields:fields}});
    if (item.value !== undefined) requests.push({updateCells: {start: {sheetId:sheetId,
      rowIndex:item.range.startRowIndex, columnIndex:item.range.startColumnIndex},
      rows:[{values:[{userEnteredValue:{stringValue:item.value}}]}], fields:'userEnteredValue'}});
    if (item.border) {
      const line = {style:'SOLID'};
      requests.push({updateBorders: {range:item.range, top:line, bottom:line, left:line, right:line}});
    }
  });
  return requests;
}

/**
 * 基本パーツを描画する。
 */
function drawBasic_(sheet, placement) {
  const part = placement.part;
  const row = placement.row;
  const column = placement.column;

  if (part.type === "考査見出し") {
    drawBox_(
      sheet,
      row,
      column,
      part.height,
      part.width,
      part.text || "考査",
      true
    );
    return;
  }

  if (part.type === "年組氏名欄") {
    // 「年｜記入欄｜組｜記入欄｜番｜記入欄｜氏名｜広い記入欄」。
    // 幅20列では 1:2:1:2:1:2:2:9 列。氏名の記入欄を最も広くする。
    const items = ["年", "", "組", "", "番", "", "氏名", ""];
    const weights = [1, 3, 1, 3, 1, 3, 2, 11];
    let usedColumns = 0;

    items.forEach(function (value, index) {
      const remainingItems = items.length - index - 1;
      const segmentWidth = index === items.length - 1
        ? part.width - usedColumns
        : Math.min(
            part.width - usedColumns - remainingItems,
            Math.max(1, Math.round(part.width * weights[index] / 25))
          );
      drawBox_(sheet, row, column + usedColumns, part.height,
        segmentWidth, value, false);
      usedColumns += segmentWidth;
    });

    return;
  }

  if (part.type === "得点枠") {
    const labels = ["知・技", "思・判・表", "合計"];
    const baseWidth = Math.floor(part.width / labels.length);
    let currentColumn = column;

    labels.forEach(function (label, index) {
      const width = index === labels.length - 1
        ? column + part.width - currentColumn
        : baseWidth;

      drawBox_(sheet, row, currentColumn, 1, width, label, false);
      drawBox_(
        sheet,
        row + 1,
        currentColumn,
        part.height - 1,
        width,
        "",
        false
      );

      currentColumn += width;
    });
  }
}

/** 大問と、その解答欄を描画する。 */
function drawQuestion_(sheet, placement) {
  const question = placement.part;
  const row = placement.row;
  const column = placement.column;

  let title = "大問 " + question.number;

  if (question.rubric) {
    title += "　［" + question.rubric + "］";
  }

  if (question.points) {
    title += "　" + question.points + (/^\d+(?:\.\d+)?$/.test(question.points) ? "点" : "");
  }

  sheet.getRange(row, column, 1, question.width)
    .merge()
    .setNumberFormat("@")
    .setValue(title)
    .setFontFamily("Noto Sans JP")
    .setFontSize(10)
    .setFontWeight("bold")
    .setVerticalAlignment("middle");

  let currentRow = row + 1;

  questionAnswerLayout_(question.width, question.rows, question.answerLayout).lines.forEach(function (line) {
    drawAnswerBoxes_(sheet, currentRow, column, line.height, line.boxes);
    currentRow += line.height;
  });
}

function drawAnswerBoxes_(sheet, row, column, height, boxes) {
  let currentColumn = column;
  boxes.forEach(function (box) {
    drawBox_(sheet, row, currentColumn, height, box.width, box.value, false);
    currentColumn += box.width;
  });
}

function drawBox_(sheet, row, column, height, width, value, bold) {
  const range = sheet.getRange(
    row,
    column,
    height,
    width
  );

  if (height > 1 || width > 1) {
    range.merge();
  }

  range
    .setNumberFormat("@")
    .setValue(String(value === undefined || value === null ? "" : value))
    .setFontFamily("Noto Sans JP")
    .setFontSize(9)
    .setFontWeight(bold ? "bold" : "normal")
    .setHorizontalAlignment(bold ? "left" : "center")
    .setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false);
}
