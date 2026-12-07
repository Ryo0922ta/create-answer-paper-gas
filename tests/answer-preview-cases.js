/** T-02: 解析候補のプレビューと出力描画が同じ枠配置を使うことを確認する。 */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const sample = JSON.parse(fs.readFileSync(
  path.join(root, 'サンプル問題/IT分野_問題構造_詳細版.json'), 'utf8'));
const source = Object.entries(sample.questions).map(function ([major, rows]) {
  return [major].concat(rows.map(function (row) {
    return row['問題番号'] + ' ' + row['設問文'];
  })).join('\n');
}).join('\n');

const context = vm.createContext({});
[
  'Logging.js',
  'questions/AnswerLayout.js',
  'questions/DocumentAnalysis.js',
  'parts/PartEditing.js',
  'sheets/OutputSheet.js',
].forEach(function (file) {
  vm.runInContext(fs.readFileSync(path.join(root, 'backend', file), 'utf8'), context, { filename: file });
});

const candidates = context.analyzeDocumentText(source);
const preview = context.previewAnalyzedDocument(candidates);
assert.equal(JSON.stringify(preview.map(q => q.number)), JSON.stringify(['1', '2', '3']));
assert.equal(JSON.stringify(preview.map(q => q.totalFrames)), JSON.stringify([7, 8, 5]));

const drawn = [];
context.drawBox_ = function (_sheet, _row, _column, _height, width, value) {
  drawn.push({ width, value });
};
preview.forEach(function (question, qi) {
  question.groups.forEach(function (group, gi) {
    assert.equal(group.error, undefined);
    assert.equal(group.boxes.reduce((sum, box) => sum + box.width, 0), question.width);
    assert.equal(group.boxes.filter(box => box.kind === 'answer').length, group.frameCount);
    drawn.length = 0;
    context.drawAnswerBoxes_({}, 1, 1, group.height, context.answerRowLayout_(question.width, candidates[qi].groups[gi]));
    assert.equal(JSON.stringify(drawn), JSON.stringify(group.boxes.map(box => ({
      width: box.width, value: box.value,
    }))));
  });
});
assert.doesNotThrow(() => context.validateAnswerWidths_({ width: 33 }, {
  labels: ['①', '②'], weights: [1, 2], sheetRow: 1,
}));

const changed = context.analyzeDocumentText(source);
changed[0].order = 4;
changed[0].width = 25;
changed[0].groups[0].weights = [3, 1, 1, 1, 1];
changed[1].groups[0].labels[0] = 'X';
const edited = context.previewAnalyzedDocument(changed);
assert.equal(JSON.stringify(edited.map(q => q.number)), JSON.stringify(['2', '3', '1']));
assert.equal(edited[0].groups[0].boxes[1].value, 'X');
assert.equal(edited[2].groups[0].boxes.reduce((sum, box) => sum + box.width, 0), 25);
assert.notEqual(JSON.stringify(edited[2].groups[0].boxes), JSON.stringify(preview[0].groups[0].boxes));

changed[1].groups[0].weights = [0, 1, 1, 1];
assert.match(context.previewAnalyzedDocument(changed)[0].groups[0].error, /幅比/);
const essay = context.previewAnalyzedDocument([{ number: '4', order: 1, width: 20,
  groups: [{ path: '4-(1)', rowLabel: '1', pattern: '記述欄', frameCount: 2, height: 2 }] }]);
assert.equal(essay[0].groups[0].boxes.filter(box => box.kind === 'answer').length, 2);
assert.equal(essay[0].groups[0].boxes.reduce((sum, box) => sum + box.width, 0), 20);

const fixture = require('./fixtures/document-analysis-cases.json').find(q => q.number === '5');
const shortSource = ['大問5', ...fixture.groups.map(g =>
  '(' + g.number + ') ' + g.question + '\n【選択肢】\n' + g.choices)].join('\n');
const [shortQuestion] = context.analyzeDocumentText(shortSource);
const [shortPreview] = context.previewAnalyzedDocument([shortQuestion]);
assert.ok(shortQuestion.groups.every(group => group.shortAnswer && group.status === '要確認'));
assert.equal(shortPreview.totalFrames, 3);
assert.equal(shortPreview.layouts.vertical.height, 7);
assert.equal(shortPreview.layouts.packed.height, 3);
assert.deepEqual(Array.from(shortPreview.layouts.vertical.lines, line => line.boxes[1].width), [31, 31, 31]);
assert.deepEqual(Array.from(shortPreview.layouts.packed.lines[0].boxes, box => box.width), [2, 9, 2, 9, 2, 9]);

const titleRange = {
  merge() { return this; }, setNumberFormat() { return this; }, setValue() { return this; },
  setFontFamily() { return this; }, setFontSize() { return this; },
  setFontWeight() { return this; }, setVerticalAlignment() { return this; },
};
context.drawBox_ = (_sheet, row, column, height, width, value) => drawn.push({ row, column, height, width, value });
for (const [answerLayout, layout] of Object.entries(shortPreview.layouts)) {
  drawn.length = 0;
  context.drawQuestion_({ getRange: () => titleRange }, {
    row: 5, column: 3, part: { ...shortQuestion, rows: shortQuestion.groups, answerLayout },
  });
  const expected = [];
  let row = 6;
  for (const line of layout.lines) {
    let column = 3;
    for (const box of line.boxes) {
      expected.push({ row, column, height: line.height, width: box.width, value: box.value });
      column += box.width;
    }
    row += line.height;
  }
  assert.deepEqual(drawn, expected);
}

const [one, two, three] = shortQuestion.groups;
const four = { ...three, path: '5-(4)', rowLabel: '4', height: 3 };
const [wrapped] = context.previewAnalyzedDocument([{ ...shortQuestion, groups: [one, two, three, four] }]);
assert.deepEqual(Array.from(wrapped.layouts.packed.lines, line => line.paths.length), [3, 1]);
assert.equal(wrapped.layouts.packed.height, 6);
const [mixed] = context.previewAnalyzedDocument([{
  ...shortQuestion, groups: [one, { ...two, frameCount: 2 }, three, four, { ...one, shortAnswer: false }],
}]);
assert.deepEqual(Array.from(mixed.layouts.packed.lines, line => line.paths.length), [1, 1, 2, 1]);
assert.equal(mixed.layouts.packed.lines[2].height, 3);
const [narrow] = context.previewAnalyzedDocument([{ ...shortQuestion, width: 19 }]);
assert.equal(JSON.stringify(narrow.layouts.packed), JSON.stringify(narrow.layouts.vertical));

console.log('T-02 の枠数・ラベル・順番・幅と出力描画の一致: OK');
