# Graph Report - create-answer-paper-gas  (2026-12-04)

## Corpus Check
- 20 files · ~21,454 words
- Verdict: corpus is large enough that graph structure adds value.

## Summary
- 368 nodes · 576 edges · 21 communities (17 shown, 4 thin omitted)
- Extraction: 98% EXTRACTED · 2% INFERRED · 0% AMBIGUOUS · INFERRED: 9 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `f0e38f11`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- output-update-cases.js
- AnswerSheetGenerator.js
- OutputUpdate.js
- FakeSheet
- DraftState.js
- document-analysis-cases.js
- answer-preview-cases.js
- placement-timeout-cases.js
- DocumentAnalysis.js
- placement-performance-cases.js
- setup-sheets-cases.js
- logging-cases.js
- パーツエディタ
- appsscript.json
- ActionButtons.js
- Logging.js
- 配置済みパーツの削除確認ダイアログ
- スプレッドシート操作の明示依頼
- 要確認項目と枠数の検証
- draft-workflow-cases.js

## God Nodes (most connected - your core abstractions)
1. `updateOutputParts_()` - 24 edges
2. `outputPlan_()` - 15 edges
3. `FakeSheet` - 13 edges
4. `readDraft_()` - 12 edges
5. `FakeRange` - 12 edges
6. `outputOverlap_()` - 10 edges
7. `outputFingerprint_()` - 10 edges
8. `addBasicPartLogged_()` - 9 edges
9. `outputRect_()` - 9 edges
10. `outputA1_()` - 9 edges

## Surprising Connections (you probably didn't know these)
- `addBasicPartLogged_()` --indirect_call--> `outputRect_()`  [INFERRED]
  src/DraftState.js → src/OutputUpdate.js
- `削除ダイアログと削除状況の確認` --conceptually_related_to--> `配置済みパーツの削除確認ダイアログ`  [INFERRED]
  src/PartEditor.html → src/DeletePartDialog.html

## Import Cycles
- None detected.

## Communities (21 total, 4 thin omitted)

### Community 0 - "output-update-cases.js"
Cohesion: 0.03
Nodes (55): altered, apiGrid, appended, assert, baseName, baseScore, blank, book (+47 more)

### Community 1 - "AnswerSheetGenerator.js"
Cohesion: 0.06
Nodes (49): answerPattern_(), answerRowLayout_(), calculatePlacements_(), cancelDeletePart(), canPackAnswer_(), collectAnswerLabels_(), configureBasicSheet_(), configureOutputSheet_() (+41 more)

### Community 2 - "OutputUpdate.js"
Cohesion: 0.14
Nodes (44): outputA1_(), outputBasicBottomRightRect_(), outputCache_(), outputCachedGrid_(), outputCanonical_(), outputCellBlank_(), outputCellPosition_(), outputConfirmedAdditions_() (+36 more)

### Community 3 - "FakeSheet"
Cohesion: 0.08
Nodes (4): columnNumber(), FakeBook, FakeRange, FakeSheet

### Community 4 - "DraftState.js"
Cohesion: 0.26
Nodes (19): addBasicPart(), addBasicPartLogged_(), applyDraftPartEdit_(), basicPartFromTemplate_(), commitDraft_(), deleteDraftPart_(), DRAFT, draftSheet_() (+11 more)

### Community 5 - "document-analysis-cases.js"
Cohesion: 0.14
Nodes (11): additional, allRows, assert, compactGroup(), context, differences, fs, normalizeLabel() (+3 more)

### Community 6 - "answer-preview-cases.js"
Cohesion: 0.08
Nodes (23): assert, candidates, changed, context, drawn, edited, essay, fixture (+15 more)

### Community 7 - "placement-timeout-cases.js"
Cohesion: 0.09
Nodes (18): assert, basic, choiceStart, ctx, elements, end, form, fs (+10 more)

### Community 8 - "DocumentAnalysis.js"
Cohesion: 0.23
Nodes (11): analyzeDocumentText(), analyzeDocumentTextLogged_(), analyzeLeaf_(), analyzeMajorBlock_(), analyzeSubgroup_(), DOCUMENT_ANALYSIS, expandAnswerRanges_(), importAnalyzedDocument() (+3 more)

### Community 9 - "placement-performance-cases.js"
Cohesion: 0.15
Nodes (9): assert, ctx, fs, max, path, {performance}, report, samples (+1 more)

### Community 10 - "setup-sheets-cases.js"
Cohesion: 0.18
Nodes (9): alerts, assert, context, draft, fs, path, sheets, templateRows (+1 more)

### Community 11 - "logging-cases.js"
Cohesion: 0.18
Nodes (8): assert, candidate, context, fs, logs, path, root, vm

### Community 12 - "パーツエディタ"
Cohesion: 0.29
Nodes (7): パーツエディタ, 大問・小問・解答欄の判定ルール, 問題文から大問と小問を解析, 基本パーツの出力追加, 変更済みパーツの登録解除, 解答欄プレビュー, 配置済みパーツの編集と複製

### Community 13 - "appsscript.json"
Cohesion: 0.33
Nodes (5): dependencies, enabledAdvancedServices, exceptionLogging, runtimeVersion, timeZone

### Community 14 - "ActionButtons.js"
Cohesion: 0.70
Nodes (4): installActionButtons(), onOpen(), onOpenLogged_(), removeLegacySheetButtons_()

### Community 16 - "配置済みパーツの削除確認ダイアログ"
Cohesion: 0.67
Nodes (3): 削除操作識別子, 配置済みパーツの削除確認ダイアログ, 削除ダイアログと削除状況の確認

### Community 20 - "draft-workflow-cases.js"
Cohesion: 0.15
Nodes (11): assert, basic, book, context, fs, menus, old, path (+3 more)

## Knowledge Gaps
- **10 isolated node(s):** `大問・小問・解答欄の判定ルール`, `基本パーツの出力追加`, `変更済みパーツの登録解除`, `解答欄プレビュー`, `削除操作識別子` (+5 more)
  These have ≤1 connection - possible missing edges. (Counts symbols only; 204 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **4 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `FakeSheet` connect `FakeSheet` to `draft-workflow-cases.js`?**
  _High betweenness centrality (0.031) - this node is a cross-community bridge._
- **What connects `大問・小問・解答欄の判定ルール`, `基本パーツの出力追加`, `変更済みパーツの登録解除` to the rest of the system?**
  _10 weakly-connected nodes found - possible missing edges._
- **Should `output-update-cases.js` be split into smaller, more focused modules?**
  _Cohesion score 0.03225806451612903 - nodes in this community are weakly interconnected._
- **Why does `FakeRange` connect `FakeSheet` to `draft-workflow-cases.js`?**
  _High betweenness centrality (0.030) - this node is a cross-community bridge._
- **Should `AnswerSheetGenerator.js` be split into smaller, more focused modules?**
  _Cohesion score 0.06363636363636363 - nodes in this community are weakly interconnected._
- **Why does `outputRect_()` connect `OutputUpdate.js` to `DraftState.js`?**
  _High betweenness centrality (0.014) - this node is a cross-community bridge._
- **Should `OutputUpdate.js` be split into smaller, more focused modules?**
  _Cohesion score 0.1396854764107308 - nodes in this community are weakly interconnected._