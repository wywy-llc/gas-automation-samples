# gas-automation-samples

wywy合同会社のブログ ([wywy.jp/blogs](https://wywy.jp/blogs?category=efficiency)) で解説している、業務の自動化のサンプルコードです。記事に載せたコードと、この repo のコードは同じ内容です。

## サンプル

| dir | できること | 要る設定 | 解説 |
| --- | --- | --- | --- |
| [`spreadsheet-four-classes`](spreadsheet-four-classes) | 指定した期間の行を、別のシートに書き出す | なし | [記事](https://wywy.jp/blogs/gas-spreadsheet-automation-1) |
| [`inquiry-mail-to-sheet`](inquiry-mail-to-sheet) | 問い合わせのメールを、スプレッドシートの一覧に足す | 先頭の `CONFIG`、時間主導型のトリガー | [記事](https://wywy.jp/blogs/gas-spreadsheet-automation-2) |
| [`gmail-forward`](gmail-forward) | 条件に合うメールを、1 回だけ転送する | 先頭の 4 つの定数、時間主導型のトリガー | [記事](https://wywy.jp/blogs/gas-gmail-automation-1) |
| [`calendar-event-url`](calendar-event-url) | 予定の URL を一覧にする | サービスに Google Calendar API を追加 | [記事](https://wywy.jp/blogs/gas-google-calendar-event-url) |
| [`meeting-guests`](meeting-guests) | 会議の参加者を、シートからまとめて変える | サービスに Google Calendar API を追加 | [記事](https://wywy.jp/blogs/gas-meeting-preparation) |
| [`hello-web-app`](hello-web-app) | URL の値を表示する web ページ | web アプリとしてデプロイ | [記事](https://wywy.jp/blogs/gas-web-detailed-explanation) |
| [`estimate-form`](estimate-form) | 見積依頼のフォームを公開し、シートに記録する | `setupSheets` を 1 回実行し、web アプリとしてデプロイ | [記事](https://wywy.jp/blogs/intro-gas-form-input) |
| [`openai-in-sheets`](openai-in-sheets) | シートに並べた質問に、OpenAI の API で回答する | スクリプト プロパティ `OPENAI_API_KEY` | [記事](https://wywy.jp/blogs/chatgpt-tool-appscript) |
| [`mf-invoice-to-sheet`](mf-invoice-to-sheet) | マネーフォワード クラウド請求書の請求書を一覧にする | ライブラリ [mf-invoice-api](https://github.com/wywy-llc/mf-invoice-api)、スクリプト プロパティ `CLIENT_ID`・`CLIENT_SECRET` | [記事](https://wywy.jp/blogs/gas-spreadsheet-mfapi) |
| [`udemy-coding-exercise`](udemy-coding-exercise) | Udemy のコーディング演習 (JavaScript) の解答・評価・スターターの 3 つの file | Udemy の講師アカウント | [記事](https://wywy.jp/blogs/javascript-udemy-coding-exercises) |

## 使い方

1. Google スプレッドシートを新しく作り、「拡張機能 > Apps Script」を開きます。
2. `.gs` の内容を、エディタの `コード.gs` に貼り付けます。`.html` がある時は、同じ名前の HTML の file を足します。
3. 上の表の「要る設定」を済ませ、関数を選んで実行します。初めて実行する時に、Google の承認の画面が出ます。

API キーや ID は、コードに書かずにスクリプト プロパティへ入れてください。

## 動作の確認

2026 年 12 月に、GAS の実際の環境で動かして確かめました。確かめていない部分は次のとおりです。

- `mf-invoice-to-sheet`: 請求書を取得する通信。シートへの書き込みと、承認の画面を出す所までは動かしています。
- `meeting-guests`: 参加者へ通知を送る設定 (`sendUpdates: 'all'`)。通知を送らない設定で、参加者が変わることを確かめています。
- `udemy-coding-exercise`: Udemy の画面での実行。同じ Jasmine を使う Node.js の test で確かめています。

判定や文字の取り出しは、Google に接続しない test でも確かめています。

```bash
npm install
npm test
```

## 注意

- 自社のデータで使う前に、テスト用のスプレッドシートと自分宛てのメールで試してください。
- 送信件数や実行時間には、GAS の[割り当て](https://developers.google.com/apps-script/guides/services/quotas)があります。

## License

[Apache License 2.0](LICENSE)
