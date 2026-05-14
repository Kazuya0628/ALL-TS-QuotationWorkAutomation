# ローカル Excel + VBA + Power Automate Desktop（PAD）構成 セットアップ

Office Scripts（クラウド）で行っていた「未処理行の取得 / 処理フラグ更新 / 結果書込」を、
**ローカル `.xlsm` の VBA マクロ + Power Automate Desktop（PAD）**に置き換える手順。

クラウドフロー（`flow_quote_excel_agent_debug.json`）の **Excel Online (Business) の "Run script" 3 箇所** を、
**「デスクトップ フローを実行」アクション 1〜3 箇所** に差し替える構成。

---

## 1. 構成図

```
ローカル PC
 └─ Excel (.xlsm)         ─┐
    └─ modQuote (VBA)      │  ← PAD「Excel マクロの実行」で呼び出し
 └─ Power Automate Desktop ─┘
        ▲
        │ デスクトップ フロー実行（接続: マシン or マシングループ）
        │
クラウドフロー（Power Automate）
 └─ Copilot Studio 呼出し / メール / Teams など
```

---

## 2. 必要なもの

| 項目 | 内容 |
|---|---|
| PC | Windows 10/11、Excel デスクトップ版（Microsoft 365） |
| PAD | Power Automate Desktop（最新版） |
| ライセンス | クラウドフローから PAD を「アテンド/アンアテンド」で起動するには **Power Automate Premium**（旧 per-user with attended RPA） |
| アカウント | クラウドフロー実行ユーザーと PAD サインインユーザーは同一テナント |

---

## 3. ローカル Excel 側の準備

1. **`.xlsm` ブックを 1 つ用意**（例: `QuoteAutomation.xlsm`）。OneDrive 同期は **OFF** にしておくと衝突を避けやすい。
2. シートとテーブルを作成（既存と同名）。
   - シート `InputSheet`、テーブル名 `tbl_QuoteRequests`
     - 列: `依頼ID` / `顧客名` / `製品名` / `数量` / `希望納期` / `特記事項` / `処理フラグ`
   - シート `OutputSheet`、テーブル名 `tbl_QuoteResults`
     - 列（8列, 順番固定）: `依頼ID` / `見積回答` / `単価` / `合計金額` / `納期回答` / `備考` / `処理日時` / `ステータス`
3. **VBE（Alt+F11）→ ファイル → ファイルのインポート** で [`modQuote.bas`](modQuote.bas) を取り込み、上書き保存。
4. Excel の **トラスト センター > マクロの設定** で「警告を表示してすべてのマクロを無効にする」もしくは「信頼できる場所」設定を済ませる。

### マクロのシグネチャ（PAD から呼ぶ名前）

| マクロ | 種別 | 引数 | 戻り値 |
|---|---|---|---|
| `modQuote.ReadPendingRowsJson` | Function | なし | JSON 文字列（`QuoteRequest[]`） |
| `modQuote.UpdateProcessingFlag` | Sub | `rowIndex(Long)`, `newFlag(String)` | - |
| `modQuote.WriteResultRow` | Sub | `requestId, quoteResponse, unitPrice(Double), totalAmount(Double), deliveryDateResponse, remarks, processedAt, status` | - |

JSON スキーマ（`ReadPendingRowsJson` の戻り値）は Office Scripts 版と同一です。

```json
[
  {
    "rowIndex": 0,
    "requestId": "Q-0001",
    "customerName": "...",
    "productName": "...",
    "quantity": 10,
    "desiredDeliveryDate": "2026-05-31",
    "notes": "..."
  }
]
```

---

## 4. PAD デスクトップフローの作成

PAD で **3 本** 作るか、**1 本にまとめてサブフロー** にするかは好みで OK。ここでは 3 本構成で説明。

### 4.1 共通：先頭で Excel を開く

各フロー先頭に下記アクションを置く（既に開いていれば「実行中の Excel インスタンスに添付」でも可）。

1. **Excel の起動** → "次のドキュメントを開く" → パスに `.xlsm` のフルパスを指定 → 変数 `%ExcelInstance%`
2. （任意）**マクロのセキュリティが必要な場合のみ**: 「信頼できる場所」に登録済みであることを前提とする

### 4.2 フロー A: `QuoteAutomation_ReadPending`

入力: なし
出力: `OutputJson`（テキスト, JSON 配列）

| # | アクション | 設定 |
|---|---|---|
| 1 | Excel の起動 / 添付 | 4.1 と同じ |
| 2 | **Excel マクロの実行** | マクロ名: `modQuote.ReadPendingRowsJson`、戻り値変数: `%MacroResult%` |
| 3 | 変数の設定 | `OutputJson = %MacroResult%` |
| 4 | （任意）Excel を閉じる | "保存する=False"（マクロ内で保存済み） |

> `ReadPendingRowsJson` は **Function** のため、PAD の「Excel マクロの実行」の戻り値変数に JSON 文字列がそのまま入ります。

### 4.3 フロー B: `QuoteAutomation_UpdateFlag`

入力: `RowIndex`（数値）, `NewFlag`（テキスト）
出力: なし

| # | アクション | 設定 |
|---|---|---|
| 1 | Excel の起動 / 添付 | 4.1 |
| 2 | **Excel マクロの実行** | マクロ名: `modQuote.UpdateProcessingFlag` <br> 引数: `%RowIndex%, "%NewFlag%"` |
| 3 | （任意）Excel を閉じる | 保存=False |

> マクロ内で `ThisWorkbook.Save` を行っているため、PAD 側の保存指定は不要。

### 4.4 フロー C: `QuoteAutomation_WriteResult`

入力: `RequestId, QuoteResponse, UnitPrice, TotalAmount, DeliveryDateResponse, Remarks, ProcessedAt, Status`（8 個）
出力: なし

| # | アクション | 設定 |
|---|---|---|
| 1 | Excel の起動 / 添付 | 4.1 |
| 2 | **Excel マクロの実行** | マクロ名: `modQuote.WriteResultRow` <br> 引数: `"%RequestId%", "%QuoteResponse%", %UnitPrice%, %TotalAmount%, "%DeliveryDateResponse%", "%Remarks%", "%ProcessedAt%", "%Status%"` |
| 3 | （任意）Excel を閉じる | 保存=False |

---

## 5. クラウドフロー側の差し替え

`flow_quote_excel_agent_debug.json` 内で `shared_excelonlinebusiness` / `operationId: RunScriptProd` を使用している 3 箇所を、それぞれ下記に置き換えます。

| 既存（Office Scripts） | 置き換え（PAD） |
|---|---|
| `scriptId: 01MQWWMCOEQARKLZJYJ5HZ3SCUZMYIDCQY`（未処理行取得） | `QuoteAutomation_ReadPending` を実行 → 戻り値 JSON を `json()` でパースし `apply to each` |
| `scriptId: 01MQWWMCLSNNN67SJMOZAKPIZ7FCPEGSPD`（フラグ更新） | `QuoteAutomation_UpdateFlag`（`rowIndex`, `newFlag` を渡す） |
| `scriptId: 01MQWWMCMMOZHNGARLSNBIGYOYXFJIFXMA`（結果書込） | `QuoteAutomation_WriteResult`（8 引数） |

差し替えは **クラウドフロー編集画面で**:

1. 当該「スクリプトの実行」アクションを削除
2. 「**デスクトップ フローの実行**」アクションを追加
3. 「実行モード」: アテンド / アンアテンド / マシン or マシングループを選択
4. PAD フロー（A/B/C）を選択し、入力パラメーターを Office Scripts に渡していた値と同じ式でバインド
5. 戻り値（A の場合）を `parseJson()` でパースし、後段の `Apply to each` のソースに設定

> 既存 JSON を手で書き換えるより、**UI で差し替えてから再エクスポート** したほうが安全です。エクスポート後の JSON を `flow_quote_excel_agent_debug.json` に上書き保存してください。

---

## 6. 運用上の注意

- **PC 常時オン必須**: クラウドフロー実行時に PAD ホストが起動し、Excel を開く必要があります（アンアテンド推奨）。
- **Excel が手動で開いた状態**だと PAD の「ドキュメントを開く」が競合するため、運用時間中は人が直接ブックを触らない運用に。
- **ファイルパスは固定**にして PAD フロー変数で持つ。OneDrive 同期だとロックが入りやすいのでローカルパス推奨。
- **エラー時**: VBA 側の `ReadPendingRowsJson` はエラー時に `{"error":"..."}` を返します。クラウドフローで `if(contains(body, '"error"'), ...)` で分岐するとリトライ/通知が組めます。
- **同時実行禁止**: 同じブックに対する PAD 実行は直列化（「マシン」1 台 + 並列実行=1）にしてください。

---

## 7. 既存資産との対応表

| 旧（Office Scripts） | 新（VBA / PAD） |
|---|---|
| `docs/office-scripts/ReadPendingRows.ts` | `modQuote.ReadPendingRowsJson` + PAD: `QuoteAutomation_ReadPending` |
| `docs/office-scripts/UpdateProcessingFlag.ts` | `modQuote.UpdateProcessingFlag` + PAD: `QuoteAutomation_UpdateFlag` |
| `docs/office-scripts/WriteResultRow.ts` | `modQuote.WriteResultRow` + PAD: `QuoteAutomation_WriteResult` |

入出力スキーマは互換のため、クラウドフロー側の後段ロジック（Copilot Studio 呼び出しや項目バインド）は **そのまま流用可能**です。
