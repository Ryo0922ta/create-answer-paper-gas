/** 旧一括生成の呼び出し元に、現在の操作方法を案内する。 */
function generateAnswerSheet() {
  throw new Error("出力の一括再生成は利用できません。パーツ編集から操作してください。");
  SpreadsheetApp.getUi().alert(
    "編集中の内容から出力シートを更新しました。\n" +
      "印刷するときは、出力シートのA1:BT51を選択してB4・横向き・1ページにしてください。"
  );
}

/** 既存の設定を消さずに Q 列のパターン設定だけを追加する。 */
function ensureDetailPatternColumn_(sheet) {
  const titleCell = sheet.getRange('I20');
  const titleHeading = String(titleCell.getDisplayValue()).trim();
  if (titleHeading && titleHeading !== '大問の題名') throw new Error('設定シートのI20に別の見出しがあります。');
  if (!titleHeading) titleCell.setValue('大問の題名').setBackground('#d9eaf7').setFontWeight('bold');
  ensureSize_(sheet, EXAM.detailStartRow + EXAM.detailRowCount - 1, 21);
  const headings = ['解答欄パターン', 'グループ経路', '枠数', '1枠の記入項目数', '判定根拠'];
  headings.forEach((heading, i) => {
    const cell = sheet.getRange(5, 17 + i);
    const actual = String(cell.getDisplayValue()).trim();
    if (actual && actual !== heading) throw new Error(`設定シートの${'QRSTU'[i]}5に別の見出しがあります。`);
    if (!actual) {
      cell.setValue(heading).setBackground('#d9eaf7').setFontWeight('bold');
      sheet.getRange(6, 17 + i, EXAM.detailRowCount, 1).setBackground('#fff9e6');
    }
  });
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['小問複合枠', '記述欄'], true).setAllowInvalid(false).build();
  sheet.getRange('Q6:Q155').setDataValidation(rule);
}

function effectiveFrameCount_(values, labels, pattern, sheetRow) {
  const fallback = pattern === '小問複合枠' ? labels.length : 1;
  const count = optionalInteger_(values[9], fallback, `小問行 ${sheetRow} 行目の枠数`, 1, 30);
  if (pattern === '小問複合枠' && count !== labels.length) {
    throw new Error(`小問行 ${sheetRow} 行目：枠数と小問ラベル数を一致させてください。`);
  }
  return count;
}

/**
 * 設定シートから使用中のパーツを読み取る。
 */
function readParts_(sheet) {
  const basicSheet = sheet.getParent().getSheetByName(EXAM.basicSheetName);
  if (
    sheet.getRange("A20").getDisplayValue() !== "使用" ||
    sheet.getRange("J5").getDisplayValue() !== "対象の大問番号"
  ) {
    throw new Error(
      "設定シートが旧形式です。setupSheets() で新しい設定シートを作成してください。"
    );
  }
  if (!basicSheet || basicSheet.getRange("A3").getDisplayValue() !== "使用") {
    throw new Error("「基本パーツ」シートがありません。setupSheets() で作成してください。");
  }

  const parts = [];

  const savedBasic = sheet.getRange(DRAFT.basicHeaderRow, 1).getDisplayValue() === '使用';
  const basicSource = savedBasic ? sheet : basicSheet;
  const basicStartRow = savedBasic ? DRAFT.basicFirstRow : EXAM.basicStartRow;
  const basicRows = basicSource.getRange(
    basicStartRow,
    1,
    EXAM.basicRowCount,
    7
  ).getValues();

  basicRows.forEach(function (values, index) {
    if (values[0] !== true) return;

    const sheetRow = basicStartRow + index;
    const type = String(values[2] || "").trim();

    if (!["考査見出し", "年組氏名欄", "得点枠"].includes(type)) {
      throw new Error(
        `基本パーツ ${sheetRow} 行目：パーツ種類を選択してください。`
      );
    }

    const defaultHeight =
      type === "考査見出し" ? 2 : 4;

    parts.push({
      kind: "basic",
      sheetRow: sheetRow,
      order: requiredInteger_(
        values[1], `基本パーツ ${sheetRow} 行目の順番`, 1, 999
      ),
      type: type,
      text: String(values[3] || ""),
      width: optionalInteger_(
        values[4], 33, `基本パーツ ${sheetRow} 行目の幅`,
        type === "年組氏名欄" ? 8 : 3, 33
      ),
      height: optionalInteger_(
        values[5],
        defaultHeight,
        `基本パーツ ${sheetRow} 行目の高さ`,
        2,
        20
      ),
      gap: optionalInteger_(
        values[6], 1, `基本パーツ ${sheetRow} 行目の後の空き`, 0, 10
      ),
    });
  });

  const questionRows = sheet.getRange(
    EXAM.questionStartRow,
    1,
    EXAM.questionRowCount,
    7
  ).getValues();

  const questionNumbers = new Set();

  questionRows.forEach(function (values, index) {
    if (values[0] !== true) return;

    const sheetRow = EXAM.questionStartRow + index;
    const number = String(values[2] || "").trim();

    if (!number) {
      throw new Error(
        `大問 ${sheetRow} 行目：大問番号を入力してください。`
      );
    }

    if (questionNumbers.has(number)) {
      throw new Error(
        `大問番号「${number}」が重複しています。大問 ${sheetRow} 行目を確認してください。`
      );
    }

    questionNumbers.add(number);

    parts.push({
      kind: "question",
      sheetRow: sheetRow,
      order: requiredInteger_(
        values[1], `大問 ${sheetRow} 行目の順番`, 1, 999
      ),
      number: number,
      rubric: String(values[3] || "").trim(),
      title: String(sheet.getRange(sheetRow, 9).getDisplayValue() || "").trim(),
      points: String(values[4] === "" ? "" : values[4]).trim(),
      width: optionalInteger_(
        values[5], 33, `大問 ${sheetRow} 行目の幅`, 6, 33
      ),
      gap: optionalInteger_(
        values[6], 1, `大問 ${sheetRow} 行目の後の空き`, 0, 10
      ),
      rows: [],
    });
  });

  const questionsByNumber = new Map();

  parts.forEach(function (part) {
    if (part.kind === "question") {
      questionsByNumber.set(part.number, part);
    }
  });

  // 表示文字をそのまま使い、(1) などを数値に変換しない。
  const detailRows = sheet.getRange(
    EXAM.detailStartRow,
    10,
    EXAM.detailRowCount,
    EXAM.detailColumnCount
  ).getDisplayValues();

  detailRows.forEach(function (values, index) {
    const number = String(values[0] || "").trim();

    // 対象大問が空欄、または使用しない大問なら出力対象にしない。
    if (!number || !questionsByNumber.has(number)) return;

    const sheetRow = EXAM.detailStartRow + index;
    const labelsText = String(values[3] || "").trim();
    const weightsText = String(values[4] || "").trim();

    const labels = labelsText
      ? labelsText.split(",").map(function (value) {
          return value.trim();
        })
      : [""];

    const emptyPositions = labels
      .map(function (label, index) {
        return label === "" ? index + 1 : null;
      })
      .filter(function (position) {
        return position !== null;
      });

    if (labelsText !== "" && emptyPositions.length > 0) {
      logEvent_('warn', 'read_settings', 'empty_labels', {
        sheetRow: sheetRow, emptyCount: emptyPositions.length,
      });

      throw new Error(
        `小問行 ${sheetRow} 行目（大問 ${number}）：` +
        `小問ラベルの ${emptyPositions.join("・")} 番目が空欄です。` +
        `入力値「${labelsText}」を確認してください。`
      );
    }

    const weights = weightsText
      ? weightsText.split(",").map(function (value) {
          return Number(value.trim());
        })
      : labels.map(function () { return 1; });

    if (
      weights.length !== labels.length ||
      weights.some(function (weight) {
        return !Number.isFinite(weight) || weight <= 0;
      })
    ) {
      throw new Error(
        `小問行 ${sheetRow} 行目：幅比は小問ラベルと同じ個数の正数にしてください。`
      );
    }

    questionsByNumber.get(number).rows.push({
      sheetRow: sheetRow,
      index: requiredInteger_(
        values[1], `小問行 ${sheetRow} 行目の行番号`, 1, 999
      ),
      rowLabel: String(values[2] || values[1]),
      labels: labels,
      weights: weights,
      height: optionalInteger_(
        values[5], 2, `小問行 ${sheetRow} 行目の高さ`, 1, 10
      ),
      pattern: answerPattern_(values[7], labelsText, sheetRow),
      path: String(values[8] || `${number}-${values[1]}`),
      frameCount: effectiveFrameCount_(values, labels, answerPattern_(values[7], labelsText, sheetRow), sheetRow),
      itemsPerFrame: optionalInteger_(values[10], 1, `小問行 ${sheetRow} 行目の記入項目数`, 1, 10),
      evidence: String(values[11] || ""),
    });
  });

  parts.forEach(function (part) {
    if (part.kind !== "question") return;

    if (part.rows.length === 0) {
      throw new Error(
        `大問 ${part.sheetRow} 行目「${part.number}」：対応する小問行を③の表に1行以上入力してください。`
      );
    }

    part.rows.sort(function (a, b) {
      return a.index - b.index || a.sheetRow - b.sheetRow;
    });

    const usedIndexes = new Set();

    part.rows.forEach(function (row) {
      if (usedIndexes.has(row.index)) {
        throw new Error(
          `大問「${part.number}」：小問行の行番号 ${row.index} が重複しています。`
        );
      }

      usedIndexes.add(row.index);
      if (row.pattern === "記述欄" && row.frameCount > part.width - 2) {
        throw new Error(`小問行 ${row.sheetRow} 行目：枠数に対して大問の幅が足りません。`);
      }
      if (row.pattern === "小問複合枠") {
        if (!labelsForQuestionRow_(row)) throw new Error(`小問行 ${row.sheetRow} 行目：小問複合枠にはラベルを入力してください。`);
        validateAnswerWidths_(part, row);
      }
    });

    part.height =
      1 +
      part.rows.reduce(function (total, row) {
        return total + row.height;
      }, 0);
  });

  if (parts.length === 0) {
    throw new Error(
      "使用する基本パーツまたは大問にチェックを付けてください。"
    );
  }

  parts.sort(function (a, b) {
    return a.order - b.order || a.sheetRow - b.sheetRow;
  });

  return parts;
}

/**
 * 左上から配置し、収まらないパーツから右上へ送る。
 * 最終位置を計算し、描画前に収まることを確認する。
 */
function calculatePlacements_(parts) {
  const placements = [];
  let side = "左";
  let nextRow = EXAM.firstRow;

  parts.forEach(function (part) {
    const height = part.height;

    if (height > EXAM.outputRows - EXAM.firstRow + 1) {
      throw new Error(
        `${partName_(part)}は1つの領域の高さを超えます。小問行の高さを減らしてください。`
      );
    }

    if (nextRow + height - 1 > EXAM.outputRows) {
      if (side === "右") {
        throw new Error(
          `${partName_(part)}がB4横の右側にも収まりません。行の高さや空きを減らしてください。`
        );
      }

      side = "右";
      nextRow = EXAM.firstRow;
    }

    placements.push({
      part: part,
      side: side,
      row: nextRow,
      column:
        side === "左" ? EXAM.leftColumn : EXAM.rightColumn,
    });

    // 後の空きは次のパーツとの間だけに使う。
    nextRow += height + part.gap;
  });

  return placements;
}

function resetSheet_(sheet) {
  const all = sheet.getRange(
    1,
    1,
    sheet.getMaxRows(),
    sheet.getMaxColumns()
  );

  all.breakApart();
  all.clearDataValidations();
  sheet.clear();
}
