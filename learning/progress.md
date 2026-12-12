# 学習の進捗

- 直近の記録　解答用紙作成アプリの問題文解析（JavaScript／GAS）

## 解答用紙作成アプリの問題文解析（JavaScript／GAS）

- 担当段階・技術フェーズ　いずれも未確認。
- 承認済みの担当　Codex が `backend/questions/DocumentAnalysis.js` の各関数に責務を示すコメントを整備。
- 実装状況　問題文の解析、解析結果の編集欄、解答欄のプレビューが実装済み。今回の変更は関数のコメント追加。
- テスト・動作確認　`node tests/document-analysis-cases.js` と `node tests/answer-preview-cases.js` は通過。今回の実スプレッドシートでの動作は未確認。
- 課題の達成状況　コード上で画面から GAS を呼び、結果を画面に戻す流れを確認した。学習者がこの流れを自分で説明できるかは未確認。

### 次回の作業

「小問を解析」ボタンの `onclick` から読み始める。

1. `frontend/html/PartEditor.html` の「小問を解析」ボタンから、`frontend/js/PartEditor.js.html` の `analyzeWholeDocument()` を開く。
2. `google.script.run` が GAS の `analyzeDocumentText()` に問題文を渡し、`withSuccessHandler` が解析結果を受け取る箇所を追う。`renderDocumentPreview()` が結果を編集欄に表示する。
3. `scheduleAnswerPreview()` が編集欄の値を読み、GAS の `previewAnalyzedDocument()` に渡す箇所を追う。返ってきたレイアウトを `renderAnswerPreview()` が解答欄のプレビューとして画面に描く。

GAS 側の２つの入口は `backend/questions/DocumentAnalysis.js` にある。
