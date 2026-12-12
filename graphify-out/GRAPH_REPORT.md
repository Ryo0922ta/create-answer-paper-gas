# Graph Report - create-answer-paper-gas  (2026-12-12)

## Corpus Check
- Corpus is ~22,677 words - fits in a single context window. You may not need a graph.

## Summary
- 427 nodes · 871 edges · 18 communities (16 shown, 2 thin omitted)
- Extraction: 99% EXTRACTED · 1% INFERRED · 0% AMBIGUOUS · INFERRED: 9 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `419f04f8`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- 出力更新の回帰テスト
- パーツ編集と下書き保存
- 配置候補と確定処理
- 配置データの互換テスト
- 編集画面と配置リクエスト
- 問題文解析と解答プレビュー
- パーツ削除と確認画面
- 解答欄プレビューのテスト
- 解答欄レイアウトと出力範囲
- 配置待機と画面応答のテスト
- シート初期設定とテンプレート
- 問題文解析のテスト
- 配置処理の性能テスト
- 操作ログのテスト
- シート初期設定のテスト
- AppsScriptマニフェスト
- 解答用紙の共通設定
- リポジトリの調査ルール

## God Nodes (most connected - your core abstractions)
1. `updateOutputParts_()` - 29 edges
2. `PartEditor template` - 27 edges
3. `addBasicPartLogged_()` - 23 edges
4. `withOperationLog_()` - 21 edges
5. `readDraft_()` - 20 edges
6. `importAnalyzedDocumentLogged_()` - 19 edges
7. `outputPlan_()` - 18 edges
8. `message()` - 16 edges
9. `outputA1_()` - 15 edges
10. `FakeSheet` - 13 edges

## Surprising Connections (you probably didn't know these)
- `PartEditor client script` --calls--> `warmPlacementCache()`  [EXTRACTED]
  frontend/js/PartEditor.js.html → backend/output/OutputUpdate.js
- `PartEditor template` --references--> `duplicateEditablePart()`  [EXTRACTED]
  frontend/html/PartEditor.html → backend/parts/PartEditing.js
- `pickPlacementCell()` --calls--> `getSelectedOutputCell()`  [EXTRACTED]
  frontend/js/editor/placement/PlacementChoice.js.html → backend/parts/PartEditing.js
- `unregisterPart()` --references--> `unregisterChangedPart()`  [EXTRACTED]
  frontend/js/editor/parts/EditableParts.js.html → backend/parts/PartEditing.js
- `submitPlacement()` --calls--> `updateEditablePart()`  [EXTRACTED]
  frontend/js/editor/placement/PlacementRequest.js.html → backend/parts/PartEditing.js

## Import Cycles
- None detected.

## Communities (18 total, 2 thin omitted)

### Community 0 - "出力更新の回帰テスト"
Cohesion: 0.03
Nodes (56): altered, apiGrid, appended, assert, baseName, baseScore, blank, book (+48 more)

### Community 1 - "パーツ編集と下書き保存"
Cohesion: 0.09
Nodes (43): calculatePlacements_(), effectiveFrameCount_(), ensureDetailPatternColumn_(), readParts_(), draftLogCounts_(), logEvent_(), withOperationLog_(), outputCache_() (+35 more)

### Community 2 - "配置候補と確定処理"
Cohesion: 0.17
Nodes (40): updateOutputParts_(), outputBasicBottomRightRect_(), outputCanonical_(), outputCellBlank_(), outputCellPosition_(), outputConfirmedAdditions_(), outputConfirmedReplacements_(), outputContains_() (+32 more)

### Community 3 - "配置データの互換テスト"
Cohesion: 0.06
Nodes (15): assert, basic, book, columnNumber(), context, FakeBook, FakeRange, FakeSheet (+7 more)

### Community 4 - "編集画面と配置リクエスト"
Cohesion: 0.14
Nodes (40): getSelectedOutputCell(), PartEditor styles, PartEditor template, DocumentAnalysis client script, invalidateDocumentAnalysis(), saveAnalyzedDocument(), addBasic(), BasicParts client script (+32 more)

### Community 5 - "問題文解析と解答プレビュー"
Cohesion: 0.14
Nodes (29): analyzeDocumentText(), analyzeDocumentTextLogged_(), analyzeLeaf_(), analyzeMajorBlock_(), analyzeSubgroup_(), collectAnswerLabels_(), DOCUMENT_ANALYSIS, expandAnswerRanges_() (+21 more)

### Community 6 - "パーツ削除と確認画面"
Cohesion: 0.12
Nodes (26): installActionButtons(), onOpen(), onOpenLogged_(), removeLegacySheetButtons_(), include_(), showDeletePartDialog(), showPartEditor(), showPartEditorLogged_() (+18 more)

### Community 7 - "解答欄プレビューのテスト"
Cohesion: 0.08
Nodes (23): assert, candidates, changed, context, drawn, edited, essay, fixture (+15 more)

### Community 8 - "解答欄レイアウトと出力範囲"
Cohesion: 0.20
Nodes (12): answerRowLayout_(), canPackAnswer_(), labelsForQuestionRow_(), questionAnswerLayout_(), flush(), validateAnswerWidths_(), drawAnswerBoxes_(), drawBasic_() (+4 more)

### Community 9 - "配置待機と画面応答のテスト"
Cohesion: 0.12
Nodes (11): assert, basic, ctx, elements, form, fs, line, path (+3 more)

### Community 10 - "シート初期設定とテンプレート"
Cohesion: 0.19
Nodes (11): setupSheets(), addBasicPart(), basicPartFromTemplate_(), listBasicTemplates(), configureBasicSheet_(), configureOutputSheet_(), setupSheetsLogged_(), ensureSize_() (+3 more)

### Community 11 - "問題文解析のテスト"
Cohesion: 0.14
Nodes (11): additional, allRows, assert, compactGroup(), context, differences, fs, normalizeLabel() (+3 more)

### Community 12 - "配置処理の性能テスト"
Cohesion: 0.15
Nodes (9): assert, ctx, fs, max, path, {performance}, report, samples (+1 more)

### Community 13 - "操作ログのテスト"
Cohesion: 0.18
Nodes (8): assert, candidate, context, fs, logs, path, root, vm

### Community 14 - "シート初期設定のテスト"
Cohesion: 0.18
Nodes (9): alerts, assert, context, draft, fs, path, sheets, templateRows (+1 more)

### Community 15 - "AppsScriptマニフェスト"
Cohesion: 0.33
Nodes (5): dependencies, enabledAdvancedServices, exceptionLogging, runtimeVersion, timeZone

## Knowledge Gaps
- **4 isolated node(s):** `設計文書と graphify の利用`, `DeletePartDialog styles`, `PartEditor styles`, `GAS セットアップと動作確認`
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 187 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **2 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `PartEditor template` connect `編集画面と配置リクエスト` to `パーツ編集と下書き保存`, `問題文解析と解答プレビュー`, `パーツ削除と確認画面`?**
  _High betweenness centrality (0.071) - this node is a cross-community bridge._
- **What connects `設計文書と graphify の利用`, `DeletePartDialog styles`, `PartEditor styles` to the rest of the system?**
  _4 weakly-connected nodes found - possible documentation gaps or missing edges._
- **Should `出力更新の回帰テスト` be split into smaller, more focused modules?**
  _Cohesion score 0.031746031746031744 - nodes in this community are weakly interconnected._
- **Why does `withOperationLog_()` connect `パーツ編集と下書き保存` to `シート初期設定とテンプレート`, `配置候補と確定処理`, `パーツ削除と確認画面`?**
  _High betweenness centrality (0.050) - this node is a cross-community bridge._
- **Should `パーツ編集と下書き保存` be split into smaller, more focused modules?**
  _Cohesion score 0.09276018099547512 - nodes in this community are weakly interconnected._
- **Why does `duplicateEditablePart()` connect `パーツ編集と下書き保存` to `編集画面と配置リクエスト`?**
  _High betweenness centrality (0.033) - this node is a cross-community bridge._
- **Should `配置データの互換テスト` be split into smaller, more focused modules?**
  _Cohesion score 0.05731707317073171 - nodes in this community are weakly interconnected._