/** 候補計算用の一時キャッシュ。確定時は必ず実セルを再確認する。 */
function outputCache_(sheet, grid) {
  try {
    const cache = CacheService.getDocumentCache();
    if (cache) cache.put('placement_occupancy_' + sheet.getSheetId(), JSON.stringify(outputSnapshot_(grid).occupied), 120);
  } catch (_) { /* キャッシュ不可時は通常の読み取りに戻す。 */ }
}

function outputCachedGrid_(sheet) {
  try {
    const cache = CacheService.getDocumentCache();
    const raw = cache && cache.get('placement_occupancy_' + sheet.getSheetId());
    if (!raw) return null;
    const occupied = JSON.parse(raw);
    if (!Array.isArray(occupied) || occupied.length !== EXAM.outputRows || occupied.some(function (row) {
      return typeof row !== 'string' || row.length !== EXAM.outputColumns || /[^01]/.test(row);
    })) return null;
    return {rows: occupied.map(function (row) { return {values: Array.from(row, function (cell) {
      return cell === '1' ? {userEnteredValue: {boolValue: true}} : {};
    })}; }), merges: []};
  } catch (_) { return null; }
}

function warmPlacementCache() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EXAM.outputSheetName);
  if (!sheet || outputCachedGrid_(sheet)) return;
  outputCache_(sheet, outputReadGrid_(sheet));
}

function refreshOutputSnapshot() {
  return withDraftLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(EXAM.outputSheetName);
    if (!sheet) throw new Error('「出力」シートがありません。setupSheets を実行してください。');
    const grid = outputReadGrid_(sheet);
    const draft = readDraft_();
    draft.outputSnapshot = outputSnapshot_(grid);
    writeDraft_(draft);
    return { scannedAt: draft.outputSnapshot.scannedAt };
  });
}

function updateOutputParts_(previous, next, expectedSignature, selectedRemoval) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const output = withOperationLog_('placement_get_sheet', function () {
    return ss.getSheetByName(EXAM.outputSheetName);
  });
  if (!output) throw new Error('「出力」シートがありません。setupSheets を実行してください。');
  const additions = outputConfirmedAdditions_(previous, next, expectedSignature);
  const replacements = additions ? null : outputConfirmedReplacements_(previous, next, expectedSignature);
  const confirmed = additions || replacements;
  const targeted = !confirmed && expectedSignature && outputTargetedPlacementRanges_(previous, next);
  const placementRanges = confirmed ? confirmed.additions.map(function (entry) { return entry.rect; }) : targeted;
  const removalRects = selectedRemoval ? [selectedRemoval.rect] : (placementRanges ? null : outputOnlyRemovals_(previous, next));
  const originalRemoval = selectedRemoval && outputRect_(previous.parts.find(function (part) {
    return part.id === selectedRemoval.partId;
  }) || {});
  const rects = placementRanges || (originalRemoval &&
    !outputSamePosition_(originalRemoval, selectedRemoval.rect) ?
    removalRects.concat([originalRemoval]) : removalRects);
  const before = rects ? outputReadRanges_(output, rects) : outputReadGrid_(output);
  if (removalRects && before.merges.some(function (merge) {
    const merged = outputMergeRect_(merge);
    return removalRects.some(function (r) { return outputOverlap_(r, merged) && !outputContains_(r, merged); });
  })) throw new Error('削除範囲をまたぐ結合セルがあります。');
  const plan = selectedRemoval ? outputSelectedRemovalPlan_(previous, next, selectedRemoval, before) :
    (replacements ? outputPlan_(previous, next, before) : (confirmed || outputPlan_(previous, next, before)));
  if (additions) {
    const blocked = additions.additions.find(function (entry) {
      return !outputVacant_(before, entry.rect, []);
    });
    if (blocked) throw new Error('配置先が変更されました。' + outputPlacementError_(blocked.part, blocked.rect).message);
  }
  // 配置指定は今回の操作だけに使い、パーツの内容として保存しない。
  next.parts.forEach(function (part) { delete part.placementCell; });
  delete next.placementBatch;
  plan.additions.forEach(function (entry) {
    logEvent_('info', 'update_output', 'candidate', { range: outputA1_(entry.rect) });
  });
  if (expectedSignature && outputPlanSignature_(plan) !== expectedSignature) {
    throw new Error('出力の状態が変わりました。配置候補を再確認してください。');
  }
  if (!plan.removals.length && !plan.additions.length) {
    writeDraft_(next);
    return;
  }
  let outputTouched = false, draftTouched = false, drawCompleted = false, drawnMerges;
  try {
    // 範囲指定の更新では直前の読み取り結果を使用する。
    if (!rects && JSON.stringify(outputCanonical_(outputReadGrid_(output))) !==
        JSON.stringify(outputCanonical_(before))) {
      throw new Error('出力シートが更新中に変更されました。もう一度操作してください。');
    }
    outputTouched = true;
    const drawResult = withOperationLog_('placement_draw', function () {
      const request = {requests: outputDrawRequests_(output.getSheetId(), plan)};
      drawnMerges = request.requests.filter(function (item) { return item.mergeCells; })
        .map(function (item) { return item.mergeCells.range; });
      return outputBatchUpdate_(ss, output, request, placementRanges ? rects : null);
    });
    drawCompleted = true;
    const after = removalRects ? null : (placementRanges ? outputGridFromRanges_(output, drawResult && drawResult.updatedSpreadsheet, rects) : outputReadGrid_(output));
    plan.additions.forEach(function (entry) {
      entry.part.outputState = { rect: entry.rect, fingerprint: outputFingerprint_(after, entry.rect) };
    });
    if (placementRanges || removalRects) delete next.outputSnapshot;
    else next.outputSnapshot = outputSnapshot_(after);
    draftTouched = true;
    withOperationLog_('placement_save', function () { writeDraft_(next); });
    SpreadsheetApp.flush();
  } catch (error) {
    logEvent_('warn', 'update_output', 'restore_started');
    try {
      if (outputTouched) {
        const rects = [];
        plan.removals.concat(plan.additions).forEach(function (entry) {
          if (!rects.some(function (r) { return outputA1_(r) === outputA1_(entry.rect); })) rects.push(entry.rect);
        });
        const overlapping = plan.removals.some(function (entry) {
          return plan.additions.some(function (addition) {
            return outputOverlap_(entry.rect, addition.rect) && outputA1_(entry.rect) !== outputA1_(addition.rect);
          });
        });
        if (overlapping && !drawCompleted) {
          // 応答が取れなかった場合は、書き込みの有無と現在の結合を確認する。
          const current = outputReadRanges_(output, rects);
          if (rects.some(function (rect) {
            return outputFingerprint_(before, rect) !== outputFingerprint_(current, rect);
          })) {
            const currentMerges = current.merges.filter(function (merge) {
              const merged = outputMergeRect_(merge);
              if (!rects.some(function (rect) { return outputOverlap_(rect, merged); })) return false;
              if (!rects.some(function (rect) { return outputContains_(rect, merged); })) {
                throw new Error('変更範囲をまたぐ結合セルがあるため復旧できません。');
              }
              return true;
            });
            restoreOutputRanges_(ss, output, before, rects, currentMerges);
          }
        } else {
          restoreOutputRanges_(ss, output, before, rects, overlapping ? drawnMerges : null);
        }
      }
      if (draftTouched) writeDraft_(previous);
      SpreadsheetApp.flush();
      logEvent_('info', 'update_output', 'restore_complete');
    } catch (restoreError) {
      logEvent_('error', 'update_output', 'restore_failed');
      throw new Error('出力更新と復旧に失敗しました。出力シートの変更履歴を確認してください。');
    }
    throw error;
  }
}
