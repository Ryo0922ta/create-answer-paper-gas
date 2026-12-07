# 解答用紙作成 GAS

Google スプレッドシートに紐づく Apps Script です。「パーツ編集」メニューから問題文を解析し、大問や基本パーツを B4 横向きの解答用紙に配置します。

## 初期設定

1. 試験ごとにひな形のスプレッドシートをコピーします。コードを反映する場合は、対象シートの「拡張機能」→「Apps Script」でスクリプト ID を確認し、`.clasp.json` の `scriptId` と照合します。
2. Apps Script の高度な Google Sheets サービス v4 を利用します。標準の Google Cloud プロジェクトを使う場合は、そのプロジェクトで Google Sheets API を有効にします。
3. 「基本パーツ」または「出力」がない場合は、Apps Script エディタで `setupSheets` を実行します。初回に権限の確認が出たら承認します。「出力」を新設すると、ひな形に従って考査見出し・得点枠・年組氏名欄を配置します。
4. スプレッドシートを再読み込みし、「パーツ編集」→「パネルを開く」を選びます。パーツ一覧の読み込み時に、保存先の「配置データ」が必要に応じて用意されます。

## 開発と動作確認

`backend/entrypoints/` にメニューとダイアログの起動口、`backend/sheets/` に Sheets の読み書き、`frontend/` に画面と CSS・JS の断片があります。

ローカルでは Node.js と clasp（確認済みのバージョンは 3.4.1）を使い、リポジトリのルートから実行します。

```sh
for test in tests/*-cases.js; do
  node "$test" || exit 1
done
clasp status
```

`clasp status` の同期対象に `appsscript.json`、`backend/` のサーバーコード、`frontend/` の HTML 6件が含まれることを確認します。対象のスプレッドシートとスクリプト ID を確認してから `clasp push` で反映します。

反映後は検証用のシートを再読み込みします。メニューから編集パネルを開き、問題文の解析と解答欄プレビュー、基本パーツまたは大問の配置、選択セルからの削除確認と一覧更新を確認します。
