# Graph Report - create-answer-paper-gas  (2026-12-08)

## Corpus Check
- Corpus is ~21,596 words - fits in a single context window. You may not need a graph.

## Summary
- 379 nodes · 712 edges · 19 communities (17 shown, 2 thin omitted)
- Extraction: 99% EXTRACTED · 1% INFERRED · 0% AMBIGUOUS · INFERRED: 8 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `76be5abb`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- 出力更新の回帰テスト
- 配置候補と確定処理
- 配置データの互換テスト
- パーツ編集と大問の登録
- 初期設定と編集パネル
- 解答欄プレビューのテスト
- 配置待機と画面応答
- 解答欄レイアウトと旧設定
- 問題文と解答記号の解析
- 問題文解析のテスト
- 出力範囲の読み書き
- 配置処理の性能テスト
- 削除確認と状態管理
- シート初期設定のテスト
- 操作ログのテスト
- Apps Script マニフェスト
- 起動メニューと旧ボタン
- 解答用紙の共通設定
- リポジトリの調査ルール

## God Nodes (most connected - your core abstractions)
1. `updateOutputParts_()` - 29 edges
2. `addBasicPartLogged_()` - 23 edges
3. `withOperationLog_()` - 22 edges
4. `readDraft_()` - 20 edges
5. `importAnalyzedDocumentLogged_()` - 19 edges
6. `outputPlan_()` - 18 edges
7. `outputA1_()` - 15 edges
8. `prepareDeletePart_()` - 13 edges
9. `commitDraft_()` - 13 edges
10. `applyDraftPartEdit_()` - 13 edges

## Surprising Connections (you probably didn't know these)
- `PartEditor client script` --calls--> `getDeletePartStatus()`  [EXTRACTED]
  frontend/js/PartEditor.js.html → backend/parts/PartDeletion.js
- `PartEditor client script` --calls--> `updateEditablePart()`  [EXTRACTED]
  frontend/js/PartEditor.js.html → backend/parts/PartEditing.js
- `PartEditor client script` --calls--> `updateQuestionWithDetails()`  [EXTRACTED]
  frontend/js/PartEditor.js.html → backend/parts/PartEditing.js
- `PartEditor client script` --calls--> `analyzeDocumentText()`  [EXTRACTED]
  frontend/js/PartEditor.js.html → backend/questions/DocumentAnalysis.js
- `PartEditor client script` --calls--> `previewAnalyzedDocument()`  [EXTRACTED]
  frontend/js/PartEditor.js.html → backend/questions/DocumentAnalysis.js

## Import Cycles
- None detected.

## Communities (19 total, 2 thin omitted)

### Community 0 - "出力更新の回帰テスト"
Cohesion: 0.03
Nodes (56): altered, apiGrid, appended, assert, baseName, baseScore, blank, book (+48 more)

### Community 1 - "配置候補と確定処理"
Cohesion: 0.17
Nodes (40): updateOutputParts_(), outputBasicBottomRightRect_(), outputCanonical_(), outputCellBlank_(), outputCellPosition_(), outputConfirmedAdditions_(), outputConfirmedReplacements_(), outputContains_() (+32 more)

### Community 2 - "配置データの互換テスト"
Cohesion: 0.06
Nodes (15): assert, basic, book, columnNumber(), context, FakeBook, FakeRange, FakeSheet (+7 more)

### Community 3 - "パーツ編集と大問の登録"
Cohesion: 0.14
Nodes (31): draftLogCounts_(), logEvent_(), withOperationLog_(), refreshOutputSnapshot(), benchmarkPlacementRead(), applyDraftPartEdit_(), commitDraft_(), duplicateDraftPart_() (+23 more)

### Community 4 - "初期設定と編集パネル"
Cohesion: 0.11
Nodes (22): include_(), showDeletePartDialog(), showPartEditor(), showPartEditorLogged_(), setupSheets(), addBasicPart(), basicPartFromTemplate_(), listBasicTemplates() (+14 more)

### Community 5 - "解答欄プレビューのテスト"
Cohesion: 0.08
Nodes (23): assert, candidates, changed, context, drawn, edited, essay, fixture (+15 more)

### Community 6 - "配置待機と画面応答"
Cohesion: 0.09
Nodes (18): assert, basic, choiceStart, ctx, elements, end, form, fs (+10 more)

### Community 7 - "解答欄レイアウトと旧設定"
Cohesion: 0.16
Nodes (13): calculatePlacements_(), effectiveFrameCount_(), ensureDetailPatternColumn_(), readParts_(), optionalInteger_(), partName_(), answerRowLayout_(), canPackAnswer_() (+5 more)

### Community 8 - "問題文と解答記号の解析"
Cohesion: 0.28
Nodes (14): analyzeDocumentText(), analyzeDocumentTextLogged_(), analyzeLeaf_(), analyzeMajorBlock_(), analyzeSubgroup_(), collectAnswerLabels_(), DOCUMENT_ANALYSIS, expandAnswerRanges_() (+6 more)

### Community 9 - "問題文解析のテスト"
Cohesion: 0.14
Nodes (11): additional, allRows, assert, compactGroup(), context, differences, fs, normalizeLabel() (+3 more)

### Community 10 - "出力範囲の読み書き"
Cohesion: 0.26
Nodes (10): outputCache_(), outputCachedGrid_(), warmPlacementCache(), drawAnswerBoxes_(), drawBasic_(), drawBox_(), drawQuestion_(), outputDrawRequests_() (+2 more)

### Community 11 - "配置処理の性能テスト"
Cohesion: 0.15
Nodes (9): assert, ctx, fs, max, path, {performance}, report, samples (+1 more)

### Community 12 - "削除確認と状態管理"
Cohesion: 0.35
Nodes (11): cancelDeletePart(), confirmDeletePart(), deleteDraftPart_(), deleteEditablePart(), deleteEditablePartLogged_(), deletePartRevision_(), getDeletePartStatus(), putDeleteOperation_() (+3 more)

### Community 13 - "シート初期設定のテスト"
Cohesion: 0.18
Nodes (9): alerts, assert, context, draft, fs, path, sheets, templateRows (+1 more)

### Community 14 - "操作ログのテスト"
Cohesion: 0.18
Nodes (8): assert, candidate, context, fs, logs, path, root, vm

### Community 15 - "Apps Script マニフェスト"
Cohesion: 0.33
Nodes (5): dependencies, enabledAdvancedServices, exceptionLogging, runtimeVersion, timeZone

### Community 16 - "起動メニューと旧ボタン"
Cohesion: 0.70
Nodes (4): installActionButtons(), onOpen(), onOpenLogged_(), removeLegacySheetButtons_()

## Knowledge Gaps
- **4 isolated node(s):** `設計文書と graphify の利用`, `GAS セットアップと動作確認`, `PartEditor styles`, `DeletePartDialog styles`
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 195 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **2 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `withOperationLog_()` connect `パーツ編集と大問の登録` to `配置候補と確定処理`, `初期設定と編集パネル`, `問題文と解答記号の解析`, `出力範囲の読み書き`, `削除確認と状態管理`, `起動メニューと旧ボタン`?**
  _High betweenness centrality (0.059) - this node is a cross-community bridge._
- **What connects `設計文書と graphify の利用`, `GAS セットアップと動作確認`, `PartEditor styles` to the rest of the system?**
  _4 weakly-connected nodes found - possible documentation gaps or missing edges._
- **Should `出力更新の回帰テスト` be split into smaller, more focused modules?**
  _Cohesion score 0.031746031746031744 - nodes in this community are weakly interconnected._
- **Why does `updateOutputParts_()` connect `配置候補と確定処理` to `出力範囲の読み書き`, `パーツ編集と大問の登録`?**
  _High betweenness centrality (0.031) - this node is a cross-community bridge._
- **Should `配置データの互換テスト` be split into smaller, more focused modules?**
  _Cohesion score 0.05731707317073171 - nodes in this community are weakly interconnected._
- **Should `パーツ編集と大問の登録` be split into smaller, more focused modules?**
  _Cohesion score 0.13663663663663664 - nodes in this community are weakly interconnected._
- **Should `初期設定と編集パネル` be split into smaller, more focused modules?**
  _Cohesion score 0.10541310541310542 - nodes in this community are weakly interconnected._

## Extraction diagnostics
- Unresolved endpoints: 1 · self-loops: 1 · same-endpoint edges collapsed in the undirected graph: 20
