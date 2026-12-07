/**
 * パーツ編集ダイアログを表示
 */
function showPartEditor() {
  return withOperationLog_('open_editor', function () {
    return showPartEditorLogged_();
  });
}

function showPartEditorLogged_() {
  const html = HtmlService.createTemplateFromFile('frontend/html/PartEditor')
    .evaluate()
    .setWidth(800)
    .setHeight(650);
  SpreadsheetApp.getUi().showModelessDialog(html, "パーツ編集");
}

function showDeletePartDialog() {
  const {operationId, label, range} = prepareDeletePart_();
  const template = HtmlService.createTemplateFromFile('frontend/html/DeletePartDialog');
  template.operationId = operationId;
  template.label = label;
  template.range = range;
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(420).setHeight(240), 'パーツの削除');
  return operationId;
}

/** テンプレートに、プロジェクト内の HTML 断片を挿入する。 */
function include_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
