# Google Meet Transcript Automation (GAS)

このリポジトリには、Google Meetの文字起こしファイルを自動処理するGoogle Apps Scriptのサンプルが含まれています。スクリプトは次の処理を行います。

1. Google Driveに文字起こしファイルが追加されるとトリガーが起動します。
2. 文字起こしをGemini APIで要約し、指定したスプレッドシートに保存します。
3. スプレッドシート内の候補者リストから最適なおすすめ人物を検索します。
4. おすすめ人物に合わせた他己紹介文を生成し、Slackに通知します。

## セットアップ

1. `src/MeetTranscriptAutomation.gs` をApps Scriptエディタに貼り付けます。
2. スクリプト冒頭の `CONFIG` にある各IDやWebhook URL、Gemini APIキーを環境に合わせて設定します。
3. Google Driveの対象フォルダに対して「ファイル作成時」のインストール型トリガーを作成し、`onMeetTranscriptCreated` を実行するよう設定します。
4. SlackのIncoming Webhookを作成し、URLを `CONFIG.slackWebhookUrl` に設定します。
5. 候補者リストのスプレッドシートには `Name`, `Profile`, `Keywords` のヘッダー行を用意し、キーワードをカンマ区切りで入力してください。

## 必要な権限

- Google Drive API（ファイルの読み取り）
- Google Sheets API（スプレッドシートの読み書き）
- 外部リクエスト（Gemini APIおよびSlack Webhookへのアクセス）

## カスタマイズ

- 要約内容のフィールドは `CONFIG.summaryHeaders` と `summarizeTranscript_` の戻り値で調整できます。
- 候補者のレコメンドロジックは `findRecommendedContact_` 関数でキーワードスコアを利用しています。必要に応じてAIベースのスコアリングに変更できます。
- Slack通知のフォーマットは `postToSlack_` で調整してください。

## テスト

Apps Scriptで動作させる際は、テスト用の文字起こしファイルをアップロードし、ログやSlack通知を確認してください。
