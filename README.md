## LINE × Dify × Hotpepper 検索ボット（GAS）
LINE グループ/1:1 で会話しながら条件を集め、Dify ワークフローでパラメータ抽出 → Hotpepper API でお店を検索して返信する Google Apps Script プロジェクトです。

### できること
- ユーザーの自然文から 日付/人数/ジャンル/場所 などの条件を抽出（Dify Workflow）
- @do で Hotpepper API 検索 → 上位数件を LINE に返信
- セッション管理：グループ（または部屋/1:1）ごとに1つの予約セッション
- @fin でセッションをリセット（新しい予約開始）
- 会話ログ/パラメータ/セッションID を スプレッドシートに保存

### アーキテクチャ概要
- プラットフォーム：Google Apps Script
- メッセージング：LINE Messaging API（Webhook → doPost）
- NLP/抽出：Dify Workflow
- 入力名：conversation_logs（テキスト）
- 期待する出力：data.outputs.structured_output.parameters と ...structured_output.bot_res
- 検索：Hotpepper グルメサーチ API（Recruit）

### コマンド一覧（LINE 側）
- @bot : 初期化メッセージ（内部的にはセッションをローテート）
- @do : 保存済みの条件から Hotpepper API を実行して結果を返信
- @fin : セッションを完了して 新しい sessionId に切替（旧パラメータ削除）