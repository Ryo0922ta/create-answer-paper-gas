function answerPattern_(raw, labelsText, sheetRow) {
  const value = String(raw || '').trim();
  if (!value) return String(labelsText || '').trim() ? '小問複合枠' : '記述欄';
  if (value !== '小問複合枠' && value !== '記述欄') {
    throw new Error(`小問行 ${sheetRow} 行目：解答欄パターンを選んでください。`);
  }
  return value;
}

/**
 * 小問枠の幅を描画前に確認する。
 */
function labelsForQuestionRow_(row) {
  return row.labels.length > 0 && row.labels.some(function (label) { return label !== ""; });
}

function validateAnswerWidths_(question, row) {
  answerRowLayout_(question.width, {
    rowLabel: row.rowLabel, pattern: '小問複合枠',
    labels: row.labels, weights: row.weights, frameCount: row.labels.length,
    sheetRow: row.sheetRow
  });
}

/** 出力シートと登録前プレビューで共用する、列単位の小問枠配置。 */
function answerRowLayout_(width, detail) {
  const usableWidth = width - 2;
  const boxes = [{ width: 2, value: detail.rowLabel || '', kind: 'number' }];
  if (!Number.isInteger(width) || width < 3) throw new Error('大問の幅を確認してください。');

  if (detail.pattern === '記述欄') {
    const count = Number(detail.frameCount || 1);
    if (!Number.isInteger(count) || count < 1 || count > usableWidth) {
      throw new Error('記述欄の枠数が大問の幅に収まりません。');
    }
    for (let i = 0; i < count; i++) {
      const from = Math.round(usableWidth * i / count);
      const to = i === count - 1 ? usableWidth : Math.round(usableWidth * (i + 1) / count);
      boxes.push({ width: to - from, value: '', kind: 'answer' });
    }
    return boxes;
  }

  if (detail.pattern !== '小問複合枠' || !Array.isArray(detail.labels) ||
      !Array.isArray(detail.weights) || !detail.labels.length ||
      detail.labels.length !== detail.weights.length ||
      detail.weights.some(function (weight) { return !Number.isFinite(weight) || weight <= 0; })) {
    throw new Error('小問のラベル、幅比、解答欄パターンを確認してください。');
  }
  const totalWeight = detail.weights.reduce(function (sum, weight) { return sum + weight; }, 0);
  if (!Number.isFinite(totalWeight) || totalWeight <= 0) {
    throw new Error('小問の幅比を確認してください。');
  }
  let cumulativeWeight = 0;
  let previousEnd = 0;
  detail.labels.forEach(function (label, index) {
    cumulativeWeight += detail.weights[index];
    const end = index === detail.labels.length - 1
      ? usableWidth : Math.round(usableWidth * cumulativeWeight / totalWeight);
    const segmentWidth = end - previousEnd;
    if (segmentWidth < (label ? 2 : 1)) {
      const location = detail.sheetRow ? `小問行 ${detail.sheetRow} 行目：` : '';
      throw new Error(location + 'ラベル数に対して解答枠が狭すぎます。大問の幅または幅比を調整してください。');
    }
    if (label) boxes.push({ width: 1, value: label, kind: 'label' });
    boxes.push({ width: segmentWidth - (label ? 1 : 0), value: '', kind: 'answer' });
    previousEnd = end;
  });
  return boxes;
}

/** 解答欄の最小幅8列と番号欄2列を、小問を分割せずに確保する。 */
function questionAnswerLayout_(width, details, layout) {
  const lines = [];
  const shortQuestionWidth = 10;
  const perLine = Math.floor(width / shortQuestionWidth);
  let pending = [];
  function flush() {
    if (!pending.length) return;
    const count = pending.length;
    const boxes = pending.flatMap(function (detail, index) {
      const start = Math.round(width * index / count);
      const end = Math.round(width * (index + 1) / count);
      return answerRowLayout_(end - start, detail);
    });
    lines.push({ boxes: boxes, height: Math.max(...pending.map(detail => detail.height)),
      paths: pending.map(detail => detail.path) });
    pending = [];
  }
  details.forEach(function (detail) {
    if (layout === 'packed' && perLine > 1 && canPackAnswer_(detail)) {
      pending.push(detail);
      if (pending.length === perLine) flush();
    } else {
      flush();
      lines.push({ boxes: answerRowLayout_(width, detail), height: detail.height, paths: [detail.path] });
    }
  });
  flush();
  return { lines: lines, height: 1 + lines.reduce((total, line) => total + line.height, 0) };
}

function canPackAnswer_(detail) {
  return detail.shortAnswer === true && detail.pattern === '記述欄' &&
    detail.frameCount === 1 && detail.itemsPerFrame === 1 && !(detail.labels || []).length;
}

/** 印刷予定の物理枠数を、描画と同じ小問単位で集計する。 */
function answerFrameReport_(parts, expected) {
  const byQuestion={};
  parts.filter(p=>p.kind==='question').forEach(p=>{
    const rows=p.rows.map(r=>({path:r.path,frames:r.pattern==='小問複合枠'?r.labels.length:r.frameCount,
      itemsPerFrame:r.itemsPerFrame}));
    const total=rows.reduce((sum,r)=>sum+r.frames,0);
    const target=expected && expected[p.number];
    byQuestion[p.number]={total,rows,expected:target===''||target==null?null:Number(target),
      matches:target===''||target==null?null:Number(target)===total};
  });
  return byQuestion;
}
