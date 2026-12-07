function prepareDeletePart_() {
  const candidate = withOperationLog_('find_delete_candidate', function () {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    if (sheet.getName() !== EXAM.outputSheetName) throw new Error('「出力」シートで削除するパーツ内のセルを選んでください。');
    const list = sheet.getActiveRangeList();
    const ranges = list && list.getRanges();
    if (!ranges || ranges.length !== 1) throw new Error('削除するパーツ内のセルを１つ選んでください。');
    const range = ranges[0];
    if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) {
      const merges = range.getMergedRanges();
      if (merges.length !== 1 || merges[0].getA1Notation() !== range.getA1Notation()) {
        throw new Error('削除するパーツ内のセルを１つ選んでください。');
      }
    }
    const selected = {row:range.getRow(), column:range.getColumn()};
    const signatures = outputDeleteSignatures_(readDraft_().parts);
    if (!signatures.length) throw new Error('照合できる登録済みパーツがありません。');
    const height = Math.max(...signatures.map(function (item) { return item.rect.height; }));
    const width = Math.max(...signatures.map(function (item) { return item.rect.width; }));
    const row = Math.max(1, selected.row - height + 1), column = Math.max(1, selected.column - width + 1);
    const search = {row:row, column:column,
      height:Math.min(sheet.getMaxRows(), selected.row + height - 1) - row + 1,
      width:Math.min(sheet.getMaxColumns(), selected.column + width - 1) - column + 1};
    const grid = outputReadRanges_(sheet, [search]);
    const found = outputFindDeleteCandidate_(grid, signatures, selected, search);
    const origin = found.signature.rect;
    if (!outputSamePosition_(origin, found.rect)) {
      const originalGrid = outputContains_(search, origin) ? grid : outputReadRanges_(sheet, [origin]);
      outputRejectDuplicatedDelete_(originalGrid, found.signature, found.rect);
    }
    return {part:found.signature.part, rect:found.rect};
  });
  const {part, rect} = candidate;
  const operationId = Utilities.getUuid();
  putDeleteOperation_(operationId, {state:'pending', partId:part.id, rect:rect, revision:deletePartRevision_(part)}, 120);
  return {
    operationId: operationId,
    label: part.kind === 'question' ? '大問 ' + part.number : part.type + (part.text ? '：' + part.text : ''),
    range: outputA1_(rect),
  };
}

function deletePartRevision_(part) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(part)));
}

function putDeleteOperation_(id, operation, ttl) {
  CacheService.getUserCache().put('delete_part_' + id, JSON.stringify(operation), ttl);
}

function readDeleteOperation_(id) {
  if (!/^[0-9a-f-]{36}$/i.test(id)) throw new Error('削除操作が無効です。');
  const saved = CacheService.getUserCache().get('delete_part_' + id);
  return saved ? JSON.parse(saved) : {state:'expired'};
}

function getDeletePartStatus(id) {
  const operation = readDeleteOperation_(id);
  return {state:operation.state, message:operation.message || ''};
}

function transitionPendingDelete_(id, state) {
  const lock = LockService.getUserLock();
  lock.waitLock(3000);
  try {
    const operation = readDeleteOperation_(id);
    if (operation.state !== 'pending') return operation;
    putDeleteOperation_(id, {...operation, state:state}, 600);
    return operation;
  } finally {
    lock.releaseLock();
  }
}

function cancelDeletePart(id) {
  transitionPendingDelete_(id, 'cancelled');
  return getDeletePartStatus(id);
}

function confirmDeletePart(id) {
  const operation = transitionPendingDelete_(id, 'running');
  if (operation.state !== 'pending') throw new Error('削除操作は終了済みか実行中です。');
  let result;
  try {
    result = withOperationLog_('delete_part', function () {
      return deleteDraftPart_(operation.partId, operation.revision, operation.rect);
    });
  } catch (error) {
    putDeleteOperation_(id, {state:'failed', message:error.message}, 600);
    throw error;
  }
  putDeleteOperation_(id, {state:'complete', message:result}, 600);
  return result;
}

/**
 * 選択パーツを削除
 */
function deleteEditablePart(id) {
  return withOperationLog_('delete_part', function () {
    return deleteEditablePartLogged_(id);
  });
}

function deleteEditablePartLogged_(id) {
  return deleteDraftPart_(id);
}

function deleteDraftPart_(id, expectedRevision, rect) {
  return withDraftLock_(function () {
    const draft = readDraft_();
    const index = draft.parts.findIndex(function (part) { return part.id === id; });
    if (index < 0) throw new Error('削除するパーツが見つかりません。');
    if (expectedRevision && deletePartRevision_(draft.parts[index]) !== expectedRevision) {
      throw new Error('確認後に削除対象が変更されました。パーツ一覧を再確認してください。');
    }
    const previous = JSON.parse(JSON.stringify(draft));
    draft.parts.splice(index, 1);
    commitDraft_(draft, null, previous, rect ? {partId:id, rect:rect} : undefined);
    return 'パーツを出力から削除しました。';
  });
}
