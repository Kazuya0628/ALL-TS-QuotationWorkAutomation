/**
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
