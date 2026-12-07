/** 解答用紙の寸法、配置領域、シート名、登録上限。 */
const EXAM = {
  settingsSheetName: "設定",
  basicSheetName: "基本パーツ",
  outputSheetName: "出力",

  // B4横を想定した出力領域。印刷時の物理寸法は印刷設定にも依存します。
  outputColumns: 72,
  outputRows: 51,
  cellSizePx: 19,

  leftColumn: 3,
  rightColumn: 39,
  areaWidth: 33,
  firstRow: 3,

  basicStartRow: 4,
  basicRowCount: 10,

  questionStartRow: 21,
  questionRowCount: 40,

  detailStartRow: 6,
  detailRowCount: 150,
  detailColumnCount: 12, // J:U。Q パターン、R 経路、S 枠数、T 記入項目数、U 根拠
};
