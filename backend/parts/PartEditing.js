function withDraftLock_(callback) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) {
    logEvent_('warn', 'draft_lock', 'timeout');
    throw new Error('別の更新中です。少し待ってください。');
  }
  try { return callback(); } finally { lock.releaseLock(); }
}

function validateDraft_(draft) {
  if (!draft || !Array.isArray(draft.parts)) throw new Error('作業データの形式を確認してください。');
  const ids = new Set(), numbers = new Set();
  let basicCount = 0, questionCount = 0, detailCount = 0;
  draft.parts.forEach(function (part) {
    if (!part.id || ids.has(part.id)) throw new Error('パーツの識別情報が重複しています。');
    ids.add(part.id);
    requiredInteger_(part.order, '順番', 1, 999);
    requiredInteger_(part.gap, '後の空き', 0, 10);
    if (part.kind === 'basic') {
      basicCount++;
      if (!['考査見出し', '年組氏名欄', '得点枠'].includes(part.type)) {
        throw new Error('基本パーツの種類を確認してください。');
      }
      requiredInteger_(part.width, '基本パーツの幅', part.type === '年組氏名欄' ? 8 : 3, 33);
      requiredInteger_(part.height, '基本パーツの高さ', 2, 20);
    } else if (part.kind === 'question') {
      questionCount++;
      const number = String(part.number || '').trim();
      if (!number || /^[=+@-]/.test(number) || numbers.has(number)) {
        throw new Error('大問番号が空欄または重複しています。');
      }
      numbers.add(number);
      requiredInteger_(part.width, '大問の幅', 6, 33);
      if (!Array.isArray(part.rows) || !part.rows.length) throw new Error('大問には小問を1件以上入力してください。');
      detailCount += part.rows.length;
      part.rows.forEach(function (row, index) {
        requiredInteger_(row.height, '小問の高さ', 1, 10);
        requiredInteger_(row.frameCount, '小問の枠数', 1, 30);
        requiredInteger_(row.itemsPerFrame, '1枠の記入項目数', 1, 10);
        const labels = row.labels || [];
        const weights = row.weights || [];
        if (!Array.isArray(labels) || !Array.isArray(weights) ||
            labels.some(function (label) { return !label || String(label).includes(','); }) ||
            (row.pattern === '小問複合枠' && labels.length !== row.frameCount)) {
          throw new Error('小問' + (index + 1) + 'のラベルと枠数を確認してください。');
        }
        if (row.pattern === '記述欄' && row.frameCount > part.width - 2) {
          throw new Error('小問' + (index + 1) + 'の枠数に対して幅が足りません。');
        }
      });
      part.height = questionAnswerLayout_(part.width, part.rows, part.answerLayout).height;
    } else {
      throw new Error('パーツの種類を確認してください。');
    }
  });
  if (basicCount > EXAM.basicRowCount || questionCount > EXAM.questionRowCount ||
      detailCount > EXAM.detailRowCount) throw new Error('パーツの登録可能件数を超えています。');
}

function commitDraft_(draft, expectedSignature, previousDraft, selectedRemoval) {
  return withOperationLog_('update_output', function () {
    const previous = previousDraft || readDraft_();
    validateDraft_(draft);
    return updateOutputParts_(previous, draft, expectedSignature, selectedRemoval);
  }, function () { return draftLogCounts_(draft); });
}

/**
 * 編集対象のパーツ一覧を取得
 */
function getEditableParts() {
  return getDraftEditableParts_();
}

function getDraftEditableParts_() {
  return readDraft_().parts.slice().sort(function (a, b) { return a.order - b.order; })
    .map(function (part) {
      if (part.kind === 'basic') return {
        id: part.id, kind: 'basic', order: part.order, type: part.type,
        label: part.type + (part.text ? '：' + part.text : ''), text: part.text,
        width: part.width, height: part.height, gap: part.gap, range: outputRect_(part) ? outputA1_(outputRect_(part)) : '',
      };
      return {
        id: part.id, kind: 'question', order: part.order, number: part.number,
        label: '大問 ' + part.number, title: part.title, rubric: part.rubric,
        points: part.points, width: part.width, height: part.height, gap: part.gap, range: outputRect_(part) ? outputA1_(outputRect_(part)) : '',
        detailCount: part.rows.length, answerLayout: part.answerLayout || 'vertical',
        details: part.rows.map(function (row) { return {
          rowLabel: row.rowLabel, labels: row.labels.join(','), weights: row.weights.join(','),
          height: row.height, pattern: row.pattern, path: row.path,
          frameCount: row.frameCount, itemsPerFrame: row.itemsPerFrame, evidence: row.evidence,
          shortAnswer: row.shortAnswer === true,
        }; }),
      };
    });
}

function getSelectedOutputCell() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ranges = sheet.getActiveRangeList();
  const selected = ranges && ranges.getRanges();
  if (sheet.getName() !== EXAM.outputSheetName || !selected || selected.length !== 1 ||
      selected[0].getNumRows() !== 1 || selected[0].getNumColumns() !== 1) {
    throw new Error('出力シートで左上にしたいセルを１つ選択してください。');
  }
  return selected[0].getA1Notation();
}

function unregisterChangedPart(id) {
  return withDraftLock_(function () {
    const draft = readDraft_();
    const index = draft.parts.findIndex(function (p) { return p.id === id; });
    if (index < 0) throw new Error('対象パーツが見つかりません。再読み込みしてください。');
    const part = draft.parts[index], rect = outputRect_(part);
    if (!rect || !part.outputState.fingerprint) throw new Error('対象パーツの状態を確認できません。');
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EXAM.outputSheetName);
    if (!sheet) throw new Error('出力シートが見つかりません。');
    const grid = outputReadRanges_(sheet, [rect]);
    if (outputFingerprint_(grid, rect) === part.outputState.fingerprint) throw new Error('出力と作業データが一致しているため登録解除できません。削除ボタンを使ってください。');
    draft.parts.splice(index, 1);
    writeDraft_(draft);
    return '作業データの登録を解除しました。出力シートは変更していません。';
  });
}

/**
 * パーツ編集ダイアログの基本パーツ変更を作業データと出力へ反映する。
 */
function updateEditablePart(data) {
  return withOperationLog_('edit_basic', function () {
    return updateEditablePartLogged_(data);
  });
}

function updateEditablePartLogged_(data) {
  return updateDraftBasicPart_(data);
}

function updateDraftBasicPart_(data) {
  return withDraftLock_(function () {
    const previous = readDraft_();
    const draft = JSON.parse(JSON.stringify(previous));
    const part = draft.parts.find(function (item) { return item.id === data.id && item.kind === 'basic'; });
    if (!part) throw new Error('編集する基本パーツが見つかりません。');
    if (data.order != null) part.order = requiredInteger_(data.order, '順番', 1, 999);
    part.width = requiredInteger_(data.width, '基本パーツの幅', part.type === '年組氏名欄' ? 8 : 3, 33);
    part.height = requiredInteger_(data.height, '基本パーツの高さ', 2, 20);
    part.gap = requiredInteger_(data.gap, '後の空き', 0, 10);
    part.text = String(data.text || '');
    return applyDraftPartEdit_(data, previous, draft, part, '基本パーツを更新しました。');
  });
}

/** モーダルで編集した大問は作業データと出力だけに反映する。 */
function updateQuestionWithDetails(data) {
  return withOperationLog_('edit_question', function () {
    return updateQuestionWithDetailsLogged_(data);
  });
}

function updateQuestionWithDetailsLogged_(data) {
  return updateDraftQuestion_(data);
}

function updateDraftQuestion_(data) {
  return withDraftLock_(function () {
    const previous = readDraft_();
    const draft = JSON.parse(JSON.stringify(previous));
    const part = draft.parts.find(function (item) { return item.id === data.id && item.kind === 'question'; });
    if (!part || part.number !== String(data.originalNumber || '')) {
      throw new Error('編集する大問が変わりました。再読み込みしてください。');
    }
    const number = String(data.number || '').trim();
    if (!number || /^[=+@-]/.test(number)) throw new Error('大問番号を確認してください。');
    part.number = number;
    if (data.order != null) part.order = requiredInteger_(data.order, '順番', 1, 999);
    part.width = requiredInteger_(data.width, '大問の幅', 6, 33);
    part.gap = requiredInteger_(data.gap, '後の空き', 0, 10);
    part.title = String(data.title || '');
    part.rubric = String(data.rubric || '');
    part.points = String(data.points || '');
    if (!Array.isArray(data.details) || !data.details.length) throw new Error('小問を1件以上入力してください。');
    const previousRows = part.rows;
    part.rows = data.details.map(function (detail, index) {
      const labels = (detail.labels || []).map(function (label) { return String(label).trim(); });
      const weights = (detail.weights || []).map(Number);
      const pattern = answerPattern_(detail.pattern, labels.join(','), index + 1);
      return { sheetRow: index + 1, index: index + 1, rowLabel: String(detail.rowLabel || ''),
        labels: labels, weights: weights, height: requiredInteger_(detail.height, '小問の高さ', 1, 10),
        pattern: pattern, path: String(detail.path || number + '-' + (index + 1)),
        frameCount: requiredInteger_(detail.frameCount, '小問の枠数', 1, 30),
        ...((detail.shortAnswer === true || (detail.shortAnswer == null &&
          previousRows.some(row => row.path === detail.path && row.shortAnswer === true))) ? {shortAnswer: true} : {}),
        itemsPerFrame: requiredInteger_(detail.itemsPerFrame, '記入項目数', 1, 10),
        evidence: String(detail.evidence || '') };
    });
    return applyDraftPartEdit_(data, previous, draft, part, '大問 ' + number + ' を更新しました。');
  });
}

function applyDraftPartEdit_(data, previous, draft, part, message) {
  if (data.placementCell == null) {
    commitDraft_(draft, null, previous);
    return message;
  }
  const original = previous.parts.find(function (item) { return item.id === part.id; });
  const source = outputRect_(original);
  if (!source || data.originalRange !== outputA1_(source)) {
    throw new Error('編集中のパーツの配置が変わりました。再読み込みしてください。');
  }
  const revision = deletePartRevision_(original);
  part.placementCell = String(data.placementCell).trim();
  if (!part.placementCell) throw new Error('配置の左上セルを入力してください。');
  if (data.previewOnly === true) {
    const output = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EXAM.outputSheetName);
    if (!output) throw new Error('「出力」シートがありません。');
    validateDraft_(draft);
    const ranges = outputTargetedPlacementRanges_(previous, draft);
    const grid = outputReadRanges_(output, ranges);
    const plan = withOperationLog_('placement_plan', function () { return outputPlan_(previous, draft, grid); });
    return {placementPreview: true, sourceRange: data.originalRange,
      range: outputA1_(plan.additions[0].rect), signature: outputPlanSignature_(plan), revision: revision};
  }
  if (!data.placementSignature || data.revision !== revision) {
    throw new Error('編集内容または配置が変わりました。もう一度変更内容を確認してください。');
  }
  commitDraft_(draft, data.placementSignature, previous);
  return message;
}

/**
 * 選択パーツを複製
 */
function duplicateEditablePart(id) {
  return withOperationLog_('duplicate_part', function () {
    return duplicateEditablePartLogged_(id);
  });
}

function duplicateEditablePartLogged_(id) {
  return duplicateDraftPart_(id);
}

function duplicateDraftPart_(id) {
  return withDraftLock_(function () {
    const draft = readDraft_();
    const source = draft.parts.find(function (part) { return part.id === id; });
    if (!source) throw new Error('複製するパーツが見つかりません。');
    const copy = JSON.parse(JSON.stringify(source));
    copy.id = Utilities.getUuid();
    copy.order = source.order + 1;
    if (copy.kind === 'question') {
      let number = 1;
      const used = new Set(draft.parts.filter(function (part) { return part.kind === 'question'; })
        .map(function (part) { return String(part.number); }));
      while (used.has(String(number))) number++;
      copy.number = String(number);
      copy.rows.forEach(function (row, index) { row.path = copy.number + '-' + (index + 1); });
    }
    draft.parts.push(copy);
    commitDraft_(draft);
    return 'パーツを複製しました。';
  });
}

/**
 * 選択パーツの順番を上下に変更
 */
function moveEditablePart(id, direction) {
  return withOperationLog_('move_part', function () {
    return moveEditablePartLogged_(id, direction);
  });
}

function moveEditablePartLogged_(id, direction) {
  return moveDraftPart_(id, direction);
}

function moveDraftPart_(id, direction) {
  return withDraftLock_(function () {
    const draft = readDraft_();
    const part = draft.parts.find(function (item) { return item.id === id; });
    if (!part) throw new Error('移動するパーツが見つかりません。');
    const ordered = draft.parts.slice().sort(function (a, b) { return a.order - b.order; });
    const index = ordered.indexOf(part);
    const target = index + (direction === 'up' ? -1 : 1);
    if (target < 0 || target >= ordered.length) return 'これ以上移動できません。';
    ordered.splice(index, 1);
    ordered.splice(target, 0, part);
    ordered.forEach(function (item, i) { item.order = i + 1; });
    commitDraft_(draft);
    return '順番を変更しました。';
  });
}

function requiredInteger_(value, name, minimum, maximum) {
  const number = Number(value);

  if (
    value === "" ||
    value === null ||
    !Number.isInteger(number) ||
    number < minimum ||
    number > maximum
  ) {
    throw new Error(
      `${name}は${minimum}～${maximum}の整数で入力してください。`
    );
  }

  return number;
}

function optionalInteger_(
  value,
  defaultValue,
  name,
  minimum,
  maximum
) {
  if (value === "" || value === null) {
    return defaultValue;
  }

  return requiredInteger_(
    value,
    name,
    minimum,
    maximum
  );
}

function partName_(part) {
  return part.kind === "basic"
    ? `基本パーツ ${part.sheetRow} 行目「${part.type}」`
    : `大問 ${part.sheetRow} 行目「${part.number}」`;
}
