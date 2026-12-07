/** 不足している基本パーツ・出力シートを作り、旧形式の基本パーツ見出しを更新する。 */
function setupSheets() {
  return withOperationLog_('setup_sheets', function () {
    return setupSheetsLogged_();
  });
}
