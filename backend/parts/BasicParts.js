function listBasicTemplates() {
  const rows = readBasicTemplateRows_();
  return ['考査見出し', '年組氏名欄', '得点枠'].map(function (type) {
    const index = rows.findIndex(function (row) { return String(row[2] || '').trim() === type; });
    const values = index >= 0 ? rows[index] : [];
    const cell = String(values[1] == null ? '' : values[1]).trim();
    return { type: type, sourceRow: index >= 0 ? EXAM.basicStartRow + index : '',
      placementCell: /^\d+$/.test(cell) ? '' : cell.toUpperCase(),
      text: String(values[3] || ''), width: Number(values[4]) || 33,
      height: Number(values[5]) || (type === '考査見出し' ? 2 : 4),
      gap: values[6] === '' || values[6] === undefined ? 1 : Number(values[6]) };
  });
}

function basicPartFromTemplate_(template, sheetRow, order, placementCell) {
  const part = { id: Utilities.getUuid(), kind: 'basic', sheetRow: sheetRow,
    sourceRow: template.sourceRow, order: order, type: template.type,
    text: template.text, width: template.width, height: template.height, gap: template.gap };
  const requestedCell = String(placementCell == null ? template.placementCell || '' : placementCell).trim();
  if (requestedCell) part.placementCell = requestedCell;
  return part;
}

function addBasicPart(type, previewOnly, expectedSignature, placementCell) {
  return withOperationLog_('add_basic', function () {
    return addBasicPartLogged_(type, previewOnly, expectedSignature, placementCell);
  });
}

function addBasicPartLogged_(type, previewOnly, expectedSignature, placementCell) {
  return withDraftLock_(function () {
    const template = listBasicTemplates().find(function (item) { return item.type === type; });
    if (!template) throw new Error('基本パーツの種類を選んでください。');
    const previous = readDraft_();
    const draft = JSON.parse(JSON.stringify(previous));
    const nextOrder = draft.parts.reduce(function (max, part) { return Math.max(max, part.order); }, 0) + 1;
    const part = basicPartFromTemplate_(template, draft.parts.length + 1, nextOrder, placementCell);
    draft.parts.push(part);
    if (previewOnly === true) {
      const output = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EXAM.outputSheetName);
      if (!output) throw new Error('「出力」シートがありません。');
      validateDraft_(draft);
      const manualRequired = {manualRequired:true};
      let grid;
      if (part.placementCell || outputUsesBasicBottomRight_(previous, part)) {
        const rect = outputRequestedRect_(part) || outputBasicBottomRightRect_(part);
        const occupied = previous.parts.map(outputRect_).filter(Boolean);
        if (!outputVacant_({rows:[], merges:[]}, rect, occupied)) {
          if (!part.placementCell) return manualRequired;
          throw outputPlacementError_(part, rect);
        }
        grid = outputReadRanges_(output, [rect]);
        if (!part.placementCell && !outputVacant_(grid, rect, occupied)) return manualRequired;
      } else {
        grid = outputCachedGrid_(output);
        if (!grid) {
          grid = outputReadGrid_(output);
          outputCache_(output, grid);
        }
      }
      let plan;
      try {
        plan = withOperationLog_('placement_plan', function () { return outputPlan_(previous, draft, grid); });
      } catch (error) {
        if (!part.placementCell && error.message === '新しいパーツを配置できる空きがありません。出力シートを確認してください。') return manualRequired;
        throw error;
      }
      const range = outputA1_(plan.additions[0].rect);
      logEvent_('info', 'add_basic', 'candidate', { range: range });
      return { placementPreview:true, range:range, signature:outputPlanSignature_(plan) };
    }
    if (!expectedSignature) throw new Error('配置候補を確認してください。');
    commitDraft_(draft, expectedSignature, previous);
    return template.type + 'を出力に配置しました。';
  });
}
