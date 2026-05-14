/**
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
