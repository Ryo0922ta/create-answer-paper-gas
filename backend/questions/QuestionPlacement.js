/** 選んだ大問を作業データへ配置する。設定シートは変更しない。 */
function importAnalyzedDocument(payload) {
  return withOperationLog_('place_questions', function () {
    return importAnalyzedDocumentLogged_(payload);
  }, function (result) { return { questionCount: payload && Array.isArray(payload.questions) ? payload.questions.length : 0, conflictCount: result && result.conflict ? result.numbers.length : 0 }; });
}

function importAnalyzedDocumentLogged_(payload) {
  return withDraftLock_(function () {
    const questions = payload && payload.questions;
    if (!Array.isArray(questions) || !questions.length || questions.length > 12) {
      throw new Error('配置する大問を1～12件選んでください。');
    }
    const previous = withOperationLog_('placement_read_draft', function () { return readDraft_(); });
    const draft = JSON.parse(JSON.stringify(previous));
    const seen = new Set();
    const existingByNumber = new Map(previous.parts.filter(function (part) { return part.kind === 'question'; })
      .map(function (part) { return [part.number, part]; }));
    let order = previous.parts.reduce(function (max, part) { return Math.max(max, part.order); }, 0);
    if (payload.positions != null && (typeof payload.positions !== 'object' || Array.isArray(payload.positions))) {
      throw new Error('配置位置を確認してください。');
    }
    const prepared = questions.map(function (question) {
      const number = String(question.number || '').trim();
      if (!/^(?:[1-9]|1[0-2])$/.test(number) || seen.has(number)) {
        throw new Error('大問番号は1～12で重複なく入力してください。');
      }
      seen.add(number);
      const width = requiredInteger_(question.width, '大問' + number + 'の幅', 6, 33);
      if (!Array.isArray(question.groups) || !question.groups.length) {
        throw new Error('大問' + number + 'には小問を1件以上含めてください。');
      }
      const rows = question.groups.map(function (group, index) {
        if (group.status === '要確認' && group.reviewed !== true) {
          throw new Error('大問' + number + ' ' + String(group.path || index + 1) + 'を確認してください。');
        }
        const labels = Array.isArray(group.labels) ? group.labels.map(function (x) { return String(x).trim(); }) : [];
        const weights = Array.isArray(group.weights) ? group.weights.map(Number) : [];
        const pattern = answerPattern_(group.pattern, labels.join(','), index + 1);
        const frameCount = requiredInteger_(group.frameCount, '小問の枠数', 1, 30);
        if (group.expectedFrames !== '' && group.expectedFrames != null &&
            requiredInteger_(group.expectedFrames, '小問の照合枠数', 1, 30) !== frameCount) {
          throw new Error('大問' + number + 'の小問' + (index + 1) + 'の枠数が原文と一致しません。');
        }
        return {
          sheetRow: index + 1, index: index + 1,
          rowLabel: String(group.rowLabel || index + 1),
          labels: labels, weights: weights,
          height: requiredInteger_(group.height, '小問の高さ', 1, 10),
          pattern: pattern, path: String(group.path || number + '-' + (index + 1)),
          frameCount: frameCount,
          itemsPerFrame: requiredInteger_(group.itemsPerFrame, '記入項目数', 1, 10),
          ...(group.shortAnswer === true ? {shortAnswer: true} : {}),
          evidence: String(group.evidence || '').slice(0, 250),
        };
      });
      const total = rows.reduce(function (sum, row) { return sum + row.frameCount; }, 0);
      if (question.expectedFrames !== '' && question.expectedFrames != null &&
          requiredInteger_(question.expectedFrames, '大問の照合枠数', 1, 500) !== total) {
        throw new Error('大問' + number + 'の枠数が原文と一致しません。');
      }
      const old = existingByNumber.get(number);
      const rawCell = payload.positions && Object.prototype.hasOwnProperty.call(payload.positions, number) ?
        payload.positions[number] : question.placementCell;
      const placementCell = String(rawCell || '').trim();
      return {
        id: old ? old.id : Utilities.getUuid(), kind: 'question', sheetRow: draft.parts.length + 1,
        order: question.order == null ? (old ? old.order : ++order) : requiredInteger_(question.order, '順番', 1, 999),
        ...(placementCell ? {placementCell: placementCell} : {}),
        number: number, title: String(question.title || ''),
        rubric: String(question.rubric || ''), points: String(question.points || ''),
        width: width, gap: requiredInteger_(question.gap, '後の空き', 0, 10),
        ...(question.answerLayout === 'packed' ? {answerLayout: 'packed'} : {}),
        rows: rows,
      };
    });
    const existing = draft.parts.filter(function (part) {
      return part.kind === 'question' && seen.has(part.number);
    });
    const fingerprint = JSON.stringify(existing);
    if (existing.length && payload.replaceExisting !== true) {
      logEvent_('warn', 'place_questions', 'conflict', { conflictCount: existing.length });
      return { conflict: true, numbers: existing.map(function (part) { return part.number; }), fingerprint: fingerprint };
    }
    if (payload.replaceExisting === true && payload.existingFingerprint !== fingerprint) {
      logEvent_('warn', 'place_questions', 'conflict_changed', { conflictCount: existing.length });
      throw new Error('確認後に出力が変わりました。もう一度確認してください。');
    }
    if (existing.length) {
      logEvent_('info', 'place_questions', 'replace_confirmed', { conflictCount: existing.length });
    }
    draft.parts = draft.parts.filter(function (part) {
      return part.kind !== 'question' || !seen.has(part.number);
    }).concat(prepared);
    draft.placementBatch = prepared.map(function (part) { return part.id; });
    if (payload.previewOnly === true) {
      const output = withOperationLog_('placement_get_sheet', function () {
        return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EXAM.outputSheetName);
      });
      if (!output) throw new Error('「出力」シートがありません。');
      validateDraft_(draft);
      let plan;
      try {
        const targeted = outputTargetedPlacementRanges_(previous, draft);
        const replacement = targeted ? null : outputConfirmedReplacements_(previous, draft, null, true);
        const ranges = targeted || (replacement && replacement.additions.map(function (entry) { return entry.rect; }));
        const hasRequestedPosition = prepared.some(function (part) { return part.placementCell; });
        let grid = ranges ? outputReadRanges_(output, ranges) : null;
        if (!grid && !existing.length && !hasRequestedPosition) {
          grid = withOperationLog_('placement_get_cache', function () { return outputCachedGrid_(output); });
        }
        if (!grid) {
          grid = outputReadGrid_(output);
          outputCache_(output, grid);
        }
        plan = withOperationLog_('placement_plan', function () { return outputPlan_(previous, draft, grid); });
      } catch (error) {
        if (error.message === '新しいパーツを配置できる空きがありません。出力シートを確認してください。') {
          return { manualRequired: true, numbers: prepared.map(function (part) { return part.number; }) };
        }
        throw error;
      }
      if (!plan.additions.length) return '選んだ大問の内容と配置は出力済みです。';
      plan.additions.forEach(function (entry) {
        logEvent_('info', 'place_questions', 'candidate', { range: outputA1_(entry.rect) });
      });
      return { placementPreview: true, signature: outputPlanSignature_(plan),
        numbers: prepared.map(function (part) { return part.number; }),
        candidates: plan.additions.map(function (entry) {
          return { number: entry.part.number, range: outputA1_(entry.rect) };
        }) };
    }
    if (!payload.placementSignature) throw new Error('配置候補を確認してください。');
    commitDraft_(draft, payload.placementSignature, previous);
    return '大問' + prepared.map(function (part) { return part.number; }).join('、') +
      'を出力に配置しました。';
  });
}
