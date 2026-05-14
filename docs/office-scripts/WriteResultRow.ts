/**
 * WriteResultRow.ts
 * 結果シート (OutputSheet) の tbl_QuoteResults テーブルに1行追加する。
 *
 * @param workbook             - Excel ワークブックオブジェクト
 * @param requestId            - 依頼ID
 * @param quoteResponse        - 見積回答テキスト全文
 * @param unitPrice            - 単価
 * @param totalAmount          - 見積金額合計
 * @param deliveryDateResponse - 納期回答
 * @param remarks              - 備考
 * @param processedAt          - 処理日時 (ISO 8601)
 * @param status               - ステータス ("成功" | "エラー")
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
