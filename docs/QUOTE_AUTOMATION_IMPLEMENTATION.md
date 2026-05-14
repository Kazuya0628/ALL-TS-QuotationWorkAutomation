# 見積業務自動化システム 実装ガイド

このドキュメントは、詳細設計書「見積業務自動化システム（構成A：Execute Agent and wait）」に基づく実装手順です。

## 1. 追加済み成果物

- Office Scripts
  - `.github/skills/power-automate-flow/scripts/office-scripts/ReadPendingRows.ts`
  - `.github/skills/power-automate-flow/scripts/office-scripts/UpdateProcessingFlag.ts`
  - `.github/skills/power-automate-flow/scripts/office-scripts/WriteResultRow.ts`
- Copilot Studio エージェント設定スクリプト
  - `.github/skills/copilot-studio-agent/scripts/deploy_quote_agent.py`
- Power Automate フローデプロイスクリプト
  - `.github/skills/power-automate-flow/scripts/deploy_flow_quote_excel_agent.py`
  - `.github/skills/power-automate-flow/scripts/verify_flow_quote_excel_agent.py`

## 2. 前提

- SharePoint サイトとフォルダを作成済み
  - 例: `https://{tenant}.sharepoint.com/sites/見積自動化`
  - `Documents/見積自動化`
- Excel ファイル `見積依頼.xlsx` を作成済み
  - `InputSheet` + `tbl_QuoteRequests`
  - `OutputSheet` + `tbl_QuoteResults`
- Power Automate 接続を作成済み
  - SharePoint Online
  - Excel Online (Business)
  - Microsoft Copilot Studio
- Copilot Studio で Bot を作成済み（`BOT_ID` を取得済み）

## 3. .env の設定

`.env.example` の見積自動化セクションを参考に `.env` を設定してください。

最低限必要な主なキー:

- 共通
  - `DATAVERSE_URL`
  - `TENANT_ID`
  - `SOLUTION_NAME`
  - `PUBLISHER_PREFIX`
- 見積システム
  - `BOT_ID`
  - `QUOTE_SP_SITE_URL`
  - `QUOTE_SP_LIBRARY`
  - `QUOTE_SP_FOLDER`
  - `QUOTE_EXCEL_FILE`
  - `QUOTE_AGENT_SCHEMA`
  - `QUOTE_DELETE_ORPHAN_WORKFLOWS`（通常は `false`）

## 4. Office Scripts の登録

Excel Online の `Automate` で以下を作成し、追加済み `.ts` を貼り付けます。

- `ReadPendingRows`
- `UpdateProcessingFlag`
- `WriteResultRow`

スクリプト名は `.env` の `QUOTE_SCRIPT_*` と一致させてください。

## 5. エージェント設定の適用

```powershell
python .github/skills/copilot-studio-agent/scripts/deploy_quote_agent.py
```

このスクリプトで実施する内容:

- 生成オーケストレーション有効化
- 指示（Instructions）設定
- 推奨プロンプト設定
- 会話開始メッセージ / クイック返信設定
- 公開（Teams/Copilot チャネル設定はオプション）

補足:

- `QUOTE_ENABLE_CHANNEL_PUBLISH=false`（既定）: Power Automate 連携用途のみ
- `QUOTE_ENABLE_CHANNEL_PUBLISH=true`: Teams/Copilot チャネル設定まで実施

## 6. フローのデプロイ

```powershell
python .github/skills/power-automate-flow/scripts/deploy_flow_quote_excel_agent.py
```

このスクリプトで実施する内容:

- 接続参照をソリューション内に作成/更新
- `見積自動化_ExcelToAgent` フローをべき等デプロイ
- 既存同名フローがあれば再作成
- 有効化まで実行（失敗時は UI 手動有効化を案内）

## 7. 動作確認

1. `InputSheet` にテスト行を追加（`処理フラグ = 未処理`）
2. Excel を保存
3. フロー実行履歴で成功を確認
4. `OutputSheet` に結果行が追加されることを確認
5. `InputSheet` の `処理フラグ` が `完了` または `エラー` に更新されることを確認

## 8. 補足

- `Execute Agent and wait` は `ExecuteCopilotAsyncV2` を使用しています。
- lastResponse の JSON 抽出は Compose で `{...}` を切り出してから Parse JSON しています。
- Office Scripts 実行アクションには固定リトライ（3回 / 30秒）を設定しています。
- API デプロイに失敗した場合は、同ディレクトリに `flow_quote_excel_agent_debug.json` が出力されます。
- `resourceid` が空の旧 workflow レコードは API 削除に失敗する環境があるため、既定ではスキップします。

## 9. 状態確認コマンド

フローの稼働状態・孤立レコード・直近実行履歴を一括確認できます。

```powershell
python .github/skills/power-automate-flow/scripts/verify_flow_quote_excel_agent.py
```

追加オプション:

- `--top-runs 10` : 実行履歴の表示件数を変更
- `--strict` : フロー状態が `Started` でない場合に非0終了コード
