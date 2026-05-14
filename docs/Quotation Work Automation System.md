詳細設計書：見積業務自動化システム（構成A：Execute Agent and wait）
1. システム概要
1.1 目的
SharePoint 上の Excel ファイルに入力された見積依頼データを自動的に読み取り、Copilot Studio エージェントに送信して見積回答を生成し、その結果を同一 Excel ファイルの出力列に書き戻す。

1.2 システム構成図
Copy┌─────────────────────────────────────────────────────────────────────┐
│                        SharePoint Online                            │
│  ┌───────────────────────────────────────────────────────────────┐  │
│  │  見積依頼.xlsx                                                │  │
│  │  ┌─────────────────────────────┬──────────────────────────┐  │  │
│  │  │  入力シート (InputSheet)     │  結果シート (OutputSheet) │  │  │
│  │  │  - 依頼ID                    │  - 依頼ID                │  │  │
│  │  │  - 顧客名                    │  - 見積回答テキスト      │  │  │
│  │  │  - 製品名                    │  - 見積金額              │  │  │
│  │  │  - 数量                      │  - 処理日時              │  │  │
│  │  │  - 希望納期                  │  - ステータス            │  │  │
│  │  │  - 特記事項                  │                          │  │  │
│  │  │  - 処理フラグ                │                          │  │  │
│  │  └─────────────────────────────┴──────────────────────────┘  │  │
│  └───────────────────────────────────────────────────────────────┘  │
└─────────────────┬───────────────────────────────────────────────────┘
                  │ ① トリガー: ファイル変更検知
                  ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     Power Automate クラウドフロー                     │
│                                                                     │
│  [トリガー] When a file is modified (SharePoint)                    │
│       │                                                             │
│       ▼                                                             │
│  [Office Scripts] ReadPendingRows                                   │
│       │  → 処理フラグ="未処理" の行をJSON配列で返却                  │
│       ▼                                                             │
│  [条件分岐] 未処理行が存在するか？                                   │
│       │                                                             │
│       ▼ Yes                                                         │
│  [Apply to each] 各行に対してループ                                  │
│       │                                                             │
│       ├─► [Compose] プロンプト文字列を組み立て                       │
│       │                                                             │
│       ├─► [Copilot Studio] Execute Agent and wait                   │
│       │       → message: 組み立てたプロンプト                        │
│       │       ← lastResponse: エージェント回答テキスト               │
│       │                                                             │
│       ├─► [Parse JSON] lastResponse を構造化パース                   │
│       │                                                             │
│       └─► [Office Scripts] WriteResultRow                           │
│               → 結果シートに書き込み＋入力シートのフラグを更新        │
│                                                                     │
└─────────────────┬───────────────────────────────────────────────────┘
                  │ ② メッセージ送信 / 応答取得
                  ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     Copilot Studio エージェント                       │
│                                                                     │
│  エージェント名: 見積アシスタント (QuoteAssistantAgent)              │
│  認証: No authentication (内部用途のため)                             │
│  ナレッジソース:                                                     │
│    - SharePoint 上の価格表ドキュメント                                │
│    - SharePoint 上の見積ルール・ポリシードキュメント                  │
│  カスタム指示:                                                       │
│    - 入力データを解析し、価格表に基づいて見積金額を算出              │
│    - 所定のJSONフォーマットで回答を返却                               │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
2. コンポーネント定義
2.1 Excel ファイル仕様
ファイル名: 見積依頼.xlsx 保存場所: SharePoint サイト > ドキュメントライブラリ > 見積自動化 フォルダ

2.1.1 入力シート（InputSheet）テーブル定義
テーブル名: tbl_QuoteRequests

列名	カラムID	データ型	説明	例
依頼ID	RequestID	文字列	一意識別子（手動 or 自動採番）	QR-2026-0001
顧客名	CustomerName	文字列	顧客の正式名称	株式会社サンプル
製品名	ProductName	文字列	見積対象の製品名	ウィジェットA
数量	Quantity	数値	見積数量	500
希望納期	DesiredDeliveryDate	文字列	YYYY-MM-DD形式	2026-06-15
特記事項	Notes	文字列	特別な条件・要望	急ぎ対応希望
処理フラグ	ProcessingFlag	文字列	未処理 / 処理中 / 完了 / エラー	未処理
2.1.2 結果シート（OutputSheet）テーブル定義
テーブル名: tbl_QuoteResults

列名	カラムID	データ型	説明	例
依頼ID	RequestID	文字列	入力シートとの紐付けキー	QR-2026-0001
見積回答	QuoteResponse	文字列	エージェントの回答全文	ウィジェットA 500個の...
単価	UnitPrice	数値	エージェントが算出した単価	1200
見積金額	TotalAmount	数値	エージェントが算出した合計金額	600000
納期回答	DeliveryDateResponse	文字列	エージェントが回答した納期	2026-06-20
備考	Remarks	文字列	エージェントからの補足コメント	大量注文割引適用済み
処理日時	ProcessedAt	文字列	ISO 8601形式のタイムスタンプ	2026-04-24T10:30:00Z
ステータス	Status	文字列	成功 / エラー	成功
2.2 Office Scripts 仕様
2.2.1 ReadPendingRows.ts — 未処理行の読み取り
Copy/**
 * ReadPendingRows.ts
 * 入力シート (InputSheet) の tbl_QuoteRequests テーブルから
 * 処理フラグが "未処理" の行を抽出し、JSON 配列として返却する。
 *
 * @param workbook - Excel ワークブックオブジェクト
 * @returns 未処理行の配列（最大処理件数: 50件）
 */
function main(workbook: ExcelScript.Workbook): QuoteRequest[] {
  const MAX_ROWS = 50; // 1回のフロー実行あたりの最大処理件数

  const sheet = workbook.getWorksheet("InputSheet");
  if (!sheet) {
    return [];
  }

  const table = sheet.getTable("tbl_QuoteRequests");
  if (!table) {
    return [];
  }

  const rows = table.getRangeBetweenHeaderAndTotal().getValues();
  const headerRow = table.getHeaderRowRange().getValues()[0];

  // ヘッダーからカラムインデックスを動的に取得
  const colIndex: Record<string, number> = {};
  headerRow.forEach((header, index) => {
    colIndex[header.toString()] = index;
  });

  const pendingRows: QuoteRequest[] = [];

  for (let i = 0; i < rows.length && pendingRows.length < MAX_ROWS; i++) {
    const flag = rows[i][colIndex["処理フラグ"]]?.toString();
    if (flag === "未処理") {
      pendingRows.push({
        rowIndex: i, // テーブル内の行インデックス（0始まり）
        requestId: rows[i][colIndex["依頼ID"]]?.toString() ?? "",
        customerName: rows[i][colIndex["顧客名"]]?.toString() ?? "",
        productName: rows[i][colIndex["製品名"]]?.toString() ?? "",
        quantity: Number(rows[i][colIndex["数量"]]) || 0,
        desiredDeliveryDate: rows[i][colIndex["希望納期"]]?.toString() ?? "",
        notes: rows[i][colIndex["特記事項"]]?.toString() ?? "",
      });
    }
  }

  return pendingRows;
}

/**
 * 見積依頼データの型定義
 */
interface QuoteRequest {
  rowIndex: number;
  requestId: string;
  customerName: string;
  productName: string;
  quantity: number;
  desiredDeliveryDate: string;
  notes: string;
}
Copy
2.2.2 UpdateProcessingFlag.ts — 処理フラグの更新
Copy/**
 * UpdateProcessingFlag.ts
 * 指定された行の処理フラグを更新する。
 *
 * @param workbook - Excel ワークブックオブジェクト
 * @param rowIndex - テーブル内の行インデックス（0始まり）
 * @param newFlag  - 新しいフラグ値 ("処理中" | "完了" | "エラー")
 */
function main(
  workbook: ExcelScript.Workbook,
  rowIndex: number,
  newFlag: string
): void {
  const sheet = workbook.getWorksheet("InputSheet");
  if (!sheet) {
    throw new Error("InputSheet が見つかりません");
  }

  const table = sheet.getTable("tbl_QuoteRequests");
  if (!table) {
    throw new Error("tbl_QuoteRequests テーブルが見つかりません");
  }

  const headerRow = table.getHeaderRowRange().getValues()[0];
  let flagColIndex = -1;
  for (let i = 0; i < headerRow.length; i++) {
    if (headerRow[i].toString() === "処理フラグ") {
      flagColIndex = i;
      break;
    }
  }

  if (flagColIndex === -1) {
    throw new Error("処理フラグ列が見つかりません");
  }

  const dataRange = table.getRangeBetweenHeaderAndTotal();
  const targetCell = dataRange.getCell(rowIndex, flagColIndex);
  targetCell.setValue(newFlag);
}
Copy
2.2.3 WriteResultRow.ts — 結果シートへの書き込み
Copy/**
 * WriteResultRow.ts
 * 結果シート (OutputSheet) の tbl_QuoteResults テーブルに1行追加する。
 *
 * @param workbook          - Excel ワークブックオブジェクト
 * @param requestId         - 依頼ID
 * @param quoteResponse     - 見積回答テキスト全文
 * @param unitPrice         - 単価
 * @param totalAmount       - 見積金額合計
 * @param deliveryDateResponse - 納期回答
 * @param remarks           - 備考
 * @param processedAt       - 処理日時 (ISO 8601)
 * @param status            - ステータス ("成功" | "エラー")
 */
function main(
  workbook: ExcelScript.Workbook,
  requestId: string,
  quoteResponse: string,
  unitPrice: number,
  totalAmount: number,
  deliveryDateResponse: string,
  remarks: string,
  processedAt: string,
  status: string
): void {
  const sheet = workbook.getWorksheet("OutputSheet");
  if (!sheet) {
    throw new Error("OutputSheet が見つかりません");
  }

  const table = sheet.getTable("tbl_QuoteResults");
  if (!table) {
    throw new Error("tbl_QuoteResults テーブルが見つかりません");
  }

  table.addRow(-1, [
    requestId,
    quoteResponse,
    unitPrice,
    totalAmount,
    deliveryDateResponse,
    remarks,
    processedAt,
    status,
  ]);
}
Copy
2.3 Copilot Studio エージェント仕様
2.3.1 エージェント基本設定
項目	値
エージェント名	見積アシスタント (QuoteAssistantAgent)
言語	日本語 (ja-JP)
認証モード	No authentication
公開チャネル	なし（Power Automate コネクタ経由のみ）
2.3.2 ナレッジソース
ソース種別	説明	パス
SharePoint ファイル	製品価格表（製品名・単価・ボリュームディスカウント表）	/sites/見積自動化/Documents/価格表.xlsx または .pdf
SharePoint ファイル	見積ルール・ポリシー（納期計算ルール、割引条件、特記事項対応表）	/sites/見積自動化/Documents/見積ポリシー.docx
2.3.3 エージェント指示（Instructions / System Prompt）
以下をエージェントの「指示」欄に設定します。

Copyあなたは「見積アシスタント」です。
見積依頼データを受け取り、ナレッジソースに登録されている価格表および見積ポリシーに基づいて、正確な見積回答を生成してください。

## 入力フォーマット
ユーザーからのメッセージは以下のJSON形式で送信されます:
{
  "requestId": "依頼ID",
  "customerName": "顧客名",
  "productName": "製品名",
  "quantity": 数量,
  "desiredDeliveryDate": "希望納期 (YYYY-MM-DD)",
  "notes": "特記事項"
}

## 処理ルール
1. productName をナレッジソースの価格表から検索し、該当する単価を取得してください。
2. quantity に基づいてボリュームディスカウントが適用されるか確認してください。
3. desiredDeliveryDate と見積ポリシーの納期ルールを照合し、対応可能な納期を算出してください。
4. notes に特別な条件がある場合は、見積ポリシーに照らして対応方針を判断してください。
5. 価格表に該当製品が見つからない場合は、unitPrice と totalAmount を 0 とし、remarks に「該当製品が価格表に見つかりません」と記載してください。

## 出力フォーマット
必ず以下のJSON形式のみで回答してください。JSON以外のテキストを含めないでください。

{
  "unitPrice": 数値,
  "totalAmount": 数値,
  "deliveryDateResponse": "YYYY-MM-DD",
  "remarks": "補足コメント文字列",
  "quoteResponse": "見積回答の要約テキスト"
}
2.3.4 トピック設計
このエージェントは Power Automate からの一問一答形式で使用するため、トピック設計は最小限とします。

トピック名	トリガーフレーズ	動作
Conversational boosting (既定)	—	指示 + ナレッジソースに基づく生成回答。すべてのメッセージはこのトピックで処理される。
Fallback	—	「見積の処理ができませんでした。入力データを確認してください。」と応答。
2.4 Power Automate フロー仕様
2.4.1 フロー基本情報
項目	値
フロー名	見積自動化_ExcelToAgent
フロー種別	自動クラウドフロー
トリガー	When a file is modified (SharePoint)
同時実行制御	1（並列実行なし）
タイムアウト	各アクションに個別設定
2.4.2 フロー定義（ステップ詳細）
CopySTEP 1: トリガー — When a file is modified
───────────────────────────────────────────
  コネクタ:     SharePoint
  アクション:   When a file is modified
  パラメータ:
    サイトアドレス:   https://{tenant}.sharepoint.com/sites/見積自動化
    ライブラリ名:     Documents
    フォルダー:       /見積自動化
  トリガー条件 (Settings > Trigger Conditions):
    @contains(triggerOutputs()?['headers/x-]ms-file-name-encoded'], '見積依頼')
  設定:
    同時実行制御:     オン → 並列度 = 1
    トリガー間隔:     1分


STEP 2: 遅延 — Delay (AutoSave対策)
───────────────────────────────────────────
  コネクタ:     組み込み (Built-in)
  アクション:   Delay
  パラメータ:
    Count:      30
    Unit:       Second
  目的:
    Excel Online の AutoSave による連続トリガーを吸収する。
    30秒待機することで、ユーザーの入力が落ち着いた状態で処理を開始する。


STEP 3: Office Scripts 実行 — ReadPendingRows
───────────────────────────────────────────
  コネクタ:     Excel Online (Business)
  アクション:   Run script
  パラメータ:
    場所:       SharePoint サイト
    ドキュメントライブラリ:  Documents
    ファイル:   /見積自動化/見積依頼.xlsx
    スクリプト: ReadPendingRows
  出力:
    result:     QuoteRequest[] (JSON配列)


STEP 4: Parse JSON — 未処理行の配列をパース
───────────────────────────────────────────
  コネクタ:     データ操作
  アクション:   JSON の解析 (Parse JSON)
  パラメータ:
    コンテンツ:  @{outputs('Run_script_ReadPendingRows')?['body/result']}
    スキーマ:
    {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "rowIndex":            { "type": "integer" },
          "requestId":           { "type": "string" },
          "customerName":        { "type": "string" },
          "productName":         { "type": "string" },
          "quantity":            { "type": "integer" },
          "desiredDeliveryDate": { "type": "string" },
          "notes":               { "type": "string" }
        },
        "required": ["rowIndex", "requestId"]
      }
    }


STEP 5: 条件分岐 — 未処理行の存在チェック
───────────────────────────────────────────
  コネクタ:     コントロール
  アクション:   条件 (Condition)
  条件式:
    length(body('Parse_JSON_PendingRows'))  が  0 より大きい
  No の場合:
    → フロー終了 (Terminate: Succeeded)


STEP 6: Apply to each — 各未処理行を処理
───────────────────────────────────────────
  コネクタ:     コントロール
  アクション:   Apply to each
  入力:         body('Parse_JSON_PendingRows')
  同時実行制御: オフ (逐次実行)
    ※ エージェントへの同時リクエスト過多を防止するため

  ┌─────────────────────────────────────────────────────────────┐
  │ STEP 6-1: Office Scripts — フラグを「処理中」に更新          │
  │───────────────────────────────────────────────────────────  │
  │   アクション:   Run script (UpdateProcessingFlag)           │
  │   パラメータ:                                               │
  │     ファイル:   /見積自動化/見積依頼.xlsx                    │
  │     スクリプト: UpdateProcessingFlag                         │
  │     rowIndex:   @{items('Apply_to_each')?['rowIndex']}      │
  │     newFlag:    処理中                                       │
  │                                                             │
  │ STEP 6-2: Compose — プロンプト文字列を組み立て              │
  │───────────────────────────────────────────────────────────  │
  │   アクション:   作成 (Compose)                               │
  │   入力:                                                      │
  │   {                                                          │
  │     "requestId": "@{items('Apply_to_each')?['requestId']}", │
  │     "customerName": "@{items('...')?['customerName']}",     │
  │     "productName": "@{items('...')?['productName']}",       │
  │     "quantity": @{items('...')?['quantity']},                │
  │     "desiredDeliveryDate": "@{items('...')?['desiredDeli…}",│
  │     "notes": "@{items('...')?['notes']}"                    │
  │   }                                                          │
  │                                                             │
  │ STEP 6-3: Copilot Studio — Execute Agent and wait           │
  │───────────────────────────────────────────────────────────  │
  │   コネクタ:     Microsoft Copilot Studio                     │
  │   アクション:   Execute Agent and wait                       │
  │   パラメータ:                                               │
  │     Agent:      見積アシスタント (QuoteAssistantAgent)       │
  │     message:    @{outputs('Compose_Prompt')}                │
  │     locale:     ja-JP                                        │
  │   出力:                                                      │
  │     lastResponse:   エージェントの最終応答テキスト           │
  │     responses:      応答テキスト配列                         │
  │     conversationId: 会話ID                                   │
  │   タイムアウト:  PT5M (5分)                                  │
  │   エラー処理:   Configure run after → Is Failed にも実行    │
  │                                                             │
  │ STEP 6-4: 条件分岐 — エージェント応答の成否判定             │
  │───────────────────────────────────────────────────────────  │
  │   条件:                                                      │
  │     outputs('Execute_Agent_and_wait')?['statusCode']        │
  │     が 成功 (Succeeded) であるか                              │
  │                                                             │
  │   ┌── Yes の場合 ──────────────────────────────────────────┐│
  │   │                                                         ││
  │   │ STEP 6-4a: Parse JSON — エージェント応答をパース       ││
  │   │   コンテンツ: outputs('Execute_Agent_and_wait')         ││
  │   │              ?['body/lastResponse']                      ││
  │   │   スキーマ:                                              ││
  │   │   {                                                      ││
  │   │     "type": "object",                                    ││
  │   │     "properties": {                                      ││
  │   │       "unitPrice":            { "type": "number" },      ││
  │   │       "totalAmount":          { "type": "number" },      ││
  │   │       "deliveryDateResponse": { "type": "string" },      ││
  │   │       "remarks":              { "type": "string" },      ││
  │   │       "quoteResponse":        { "type": "string" }       ││
  │   │     }                                                    ││
  │   │   }                                                      ││
  │   │                                                         ││
  │   │ STEP 6-4b: Office Scripts — 結果シートに書き込み       ││
  │   │   アクション: Run script (WriteResultRow)                ││
  │   │   パラメータ:                                            ││
  │   │     requestId:            @{items('...')?['requestId']} ││
  │   │     quoteResponse:        @{body('Parse_JSON_Agent')    ││
  │   │                            ?['quoteResponse']}           ││
  │   │     unitPrice:            @{body('...')?['unitPrice']}  ││
  │   │     totalAmount:          @{body('...')?['totalAmount']}││
  │   │     deliveryDateResponse: @{body('...')?['delivery…']}  ││
  │   │     remarks:              @{body('...')?['remarks']}    ││
  │   │     processedAt:          @{utcNow()}                   ││
  │   │     status:               成功                           ││
  │   │                                                         ││
  │   │ STEP 6-4c: Office Scripts — フラグを「完了」に更新     ││
  │   │   スクリプト: UpdateProcessingFlag                       ││
  │   │   rowIndex:   @{items('...')?['rowIndex']}              ││
  │   │   newFlag:    完了                                       ││
  │   │                                                         ││
  │   └─────────────────────────────────────────────────────────┘│
  │                                                             │
  │   ┌── No の場合（エラー）───────────────────────────────────┐│
  │   │                                                         ││
  │   │ STEP 6-4d: Office Scripts — エラー結果を書き込み       ││
  │   │   アクション: Run script (WriteResultRow)                ││
  │   │   パラメータ:                                            ││
  │   │     requestId:            @{items('...')?['requestId']} ││
  │   │     quoteResponse:        エージェント処理エラー         ││
  │   │     unitPrice:            0                              ││
  │   │     totalAmount:          0                              ││
  │   │     deliveryDateResponse: (空文字)                       ││
  │   │     remarks:              @{outputs('Execute_Agent…')   ││
  │   │                            ?['body']}                    ││
  │   │     processedAt:          @{utcNow()}                   ││
  │   │     status:               エラー                         ││
  │   │                                                         ││
  │   │ STEP 6-4e: Office Scripts — フラグを「エラー」に更新   ││
  │   │   スクリプト: UpdateProcessingFlag                       ││
  │   │   rowIndex:   @{items('...')?['rowIndex']}              ││
  │   │   newFlag:    エラー                                     ││
  │   │                                                         ││
  │   └─────────────────────────────────────────────────────────┘│
  └─────────────────────────────────────────────────────────────┘
3. エラーハンドリング設計
3.1 エラー分類と対応方針
エラー種別	発生箇所	対応
Excel ファイルロック	ReadPendingRows / WriteResultRow	Office Scripts 内で例外をスローし、フロー側で Retry Policy (3回, 間隔30秒) を設定
エージェント無応答/タイムアウト	Execute Agent and wait	5分タイムアウト設定。タイムアウト時はフラグを「エラー」に更新し、次の行の処理を継続
エージェント応答がJSON形式でない	Parse JSON (6-4a)	Parse JSON 失敗時に Configure run after で分岐。生のテキストを remarks に格納し、ステータスを「エラー」に
スロットリング (300回/60秒)	Execute Agent and wait	Apply to each を逐次実行に設定。50件/回の上限により現実的にはスロットリングに到達しない想定
トリガーの多重発火	When a file is modified	同時実行制御=1、30秒 Delay、処理フラグによる冪等性確保で対処
3.2 冪等性の確保
処理フラグ方式により冪等性を確保します。フローが複数回発火しても、ReadPendingRows は「未処理」の行のみを返すため、同一行が二重処理されることはありません。STEP 6-1 で即座に「処理中」に変更することで、並行実行が仮に発生した場合も同一行の取得を防ぎます。

4. lastResponse のパース安定化策
Copilot Studio エージェントの lastResponse は純粋なテキスト文字列として返却されます。エージェントが指示どおり JSON のみを返す保証はないため、以下のフォールバック処理を Power Automate 内に追加することを推奨します。

4.1 Compose — JSONの抽出クリーニング
STEP 6-4a（Parse JSON）の前にCompose アクションを挟み、応答テキストからJSON部分のみを抽出します。

Copy// Power Automate 式 (Expression)
// lastResponse に含まれるJSON文字列を { から } までトリミング
@{substring(
    outputs('Execute_Agent_and_wait')?['body/lastResponse'],
    indexOf(outputs('Execute_Agent_and_wait')?['body/lastResponse'], '{'),
    sub(
      add(
        lastIndexOf(outputs('Execute_Agent_and_wait')?['body/lastResponse'], '}'),
        1
      ),
      indexOf(outputs('Execute_Agent_and_wait')?['body/lastResponse'], '{')
    )
  )}
この式は、エージェントが 以下が見積結果です: {"unitPrice":...} のように前後に余分なテキストを付与した場合にも、JSON 部分のみを切り出します。

5. 環境構築手順（Codex 向け作業指示）
以下は GitHub Copilot の Codex に開発を委任する際の作業指示です。

5.1 前提条件チェックリスト
Copy## 前提条件
- [ ] Microsoft 365 Business Basic 以上のライセンス（Office Scripts 利用に必要）
- [ ] Power Automate Premium ライセンス（Copilot Studio コネクタはプレミアム）
- [ ] Copilot Studio ライセンス（エージェント構築・実行に必要）
- [ ] SharePoint サイト「見積自動化」が作成済み
- [ ] ドキュメントライブラリに「見積自動化」フォルダを作成済み
5.2 Codex 作業指示 — Excel ファイルの準備
Copy## タスク: 見積依頼.xlsx の作成

1. SharePoint サイト > Documents > 見積自動化 フォルダに「見積依頼.xlsx」を作成
2. シート「InputSheet」を作成し、以下のヘッダーでテーブル「tbl_QuoteRequests」を定義:
   依頼ID | 顧客名 | 製品名 | 数量 | 希望納期 | 特記事項 | 処理フラグ
3. シート「OutputSheet」を作成し、以下のヘッダーでテーブル「tbl_QuoteResults」を定義:
   依頼ID | 見積回答 | 単価 | 見積金額 | 納期回答 | 備考 | 処理日時 | ステータス
4. サンプルデータを InputSheet に3行入力（処理フラグは全て「未処理」）
5.3 Codex 作業指示 — Office Scripts の作成
Copy## タスク: Office Scripts の作成

本設計書「2.2 Office Scripts 仕様」に記載された以下の3つのスクリプトを作成してください:

1. ReadPendingRows.ts
   - 入力: なし
   - 出力: QuoteRequest[] (JSON配列)
   - 処理: tbl_QuoteRequests テーブルから処理フラグ="未処理"の行を最大50件取得

2. UpdateProcessingFlag.ts
   - 入力: rowIndex (number), newFlag (string)
   - 出力: なし
   - 処理: 指定行の処理フラグを newFlag に更新

3. WriteResultRow.ts
   - 入力: requestId, quoteResponse, unitPrice, totalAmount,
           deliveryDateResponse, remarks, processedAt, status
   - 出力: なし
   - 処理: tbl_QuoteResults テーブルに1行追加

各スクリプトはExcel Online > Automate > Office Scripts に保存すること。
スクリプトのコードは本設計書のセクション2.2をそのまま使用すること。
5.4 Codex 作業指示 — Copilot Studio エージェントの構築
Copy## タスク: Copilot Studio エージェント「見積アシスタント」の構築

1. https://copilotstudio.microsoft.com にアクセス
2. 新規エージェントを作成
   - 名前: 見積アシスタント (QuoteAssistantAgent)
   - 言語: 日本語
   - 認証: No authentication
3. ナレッジソースを追加
   - SharePoint ファイル: 価格表（製品名・単価・割引テーブルを含むファイル）
   - SharePoint ファイル: 見積ポリシー（納期ルール・割引条件を含むドキュメント）
4. エージェントの「指示 (Instructions)」に本設計書セクション2.3.3の全文を貼り付け
5. テストパネルで以下のテストメッセージを送信し、JSON形式の応答が返ることを確認:
   {"requestId":"TEST-001","customerName":"テスト株式会社",
    "productName":"ウィジェットA","quantity":100,
    "desiredDeliveryDate":"2026-06-01","notes":""}
6. エージェントを公開 (Publish)
5.5 Codex 作業指示 — Power Automate フローの構築
Copy## タスク: Power Automate フロー「見積自動化_ExcelToAgent」の構築

本設計書セクション2.4のフロー定義に従い、以下のステップでフローを構築してください。

### STEP 1: トリガー
- SharePoint コネクタ > When a file is modified
- サイト: 見積自動化サイト
- ライブラリ: Documents
- フォルダ: /見積自動化
- トリガー条件: ファイル名に「見積依頼」を含む
- Settings > Concurrency Control: On, Degree of Parallelism = 1

### STEP 2: Delay
- 30秒の遅延

### STEP 3: Run script (ReadPendingRows)
- Excel Online (Business) > Run script
- 対象ファイル: /見積自動化/見積依頼.xlsx
- スクリプト: ReadPendingRows

### STEP 4: Parse JSON
- Content: STEP 3 の result 出力
- スキーマ: 本設計書 STEP 4 のスキーマ定義を使用

### STEP 5: 条件分岐
- 配列の長さ > 0 を判定
- No → Terminate (Succeeded)

### STEP 6: Apply to each (逐次実行)
- STEP 6-1: UpdateProcessingFlag (→ "処理中")
- STEP 6-2: Compose でJSON プロンプトを組み立て
- STEP 6-3: Execute Agent and wait
  - コネクタ: Microsoft Copilot Studio
  - Agent: 見積アシスタント
  - message: STEP 6-2 の Compose 出力
  - locale: ja-JP
- STEP 6-4: 成否判定の条件分岐
  - 成功時: JSONパース → WriteResultRow → フラグ「完了」
  - 失敗時: エラー結果書き込み → フラグ「エラー」

### テスト
1. InputSheet にテストデータ（処理フラグ=未処理）を入力して保存
2. フローが自動起動することを確認
3. OutputSheet に結果が書き込まれることを確認
4. InputSheet の処理フラグが「完了」に更新されることを確認
Copy
6. 制約事項と今後の検討
6.1 現時点の既知制約
制約	影響	緩和策
Execute Agent and wait のスロットリング上限: 300回/60秒	大量行の一括処理時にスロットリングの可能性	1回のフロー実行を50件に制限。残行は次のトリガー発火で処理
エージェントの応答がJSON形式である保証がない	Parse JSON ステップが失敗する可能性	セクション4のJSONクリーニング Compose を挟む。それでも失敗した場合はエラーとして処理
Office Scripts の実行時間制限: 120秒	極端に大きなテーブル（数万行）では ReadPendingRows がタイムアウト	MAX_ROWS=50 で制限済み。大規模データの場合は構成Bへの移行を検討
AutoSave によるトリガー多重発火	無駄なフロー実行が増加	30秒 Delay + 同時実行制御 + 処理フラグによる冪等性で対処
6.2 将来の拡張案
構成AでPoC を完了した後、処理件数の増加やレスポンスの安定性に課題が出た場合は、STEP 6-3 の「Execute Agent and wait」を Azure OpenAI の HTTP アクション呼び出しに差し替えることで、構成Bへスムーズに移行できます。フローの外枠（Excel読み書き・ループ・エラー処理）はそのまま再利用できるため、移行コストは最小限です。

この設計書をベースに、まずは Copilot Studio のエージェント構築とテスト（セクション5.4）から着手し、エージェント単体でJSON形式の正確な応答が返ることを確認してから、Power Automate フローの構築に進むことをお勧めします。エージェントの応答品質がこのシステム全体の精度を左右するためです。

ご不明点や、見積業務固有のビジネスロジック（価格表の構造、割引ルールの詳細など）についてのカスタマイズが必要であればお知らせください。