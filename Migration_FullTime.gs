// ==========================================
// 【Migration_FullTime】常勤 次年度移行ロジック（0行エラー防止・動的列検索版）
// ==========================================

function createFullTimeMigrationSheet(targetYear) {
  const nextYearNum = parseInt(String(targetYear).replace("年度", ""), 10);
  const currentYearNum = nextYearNum - 1;

  const srcSheetName = `常勤${currentYearNum}年度`;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const srcSheet = ss.getSheetByName(srcSheetName);

  if (!srcSheet) throw new Error(`移行元シート「${srcSheetName}」が見つかりません。`);

  const lastRow = srcSheet.getLastRow();
  const lastCol = srcSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) {
    throw new Error(`シート「${srcSheetName}」にデータが存在しません。`);
  }

  const data = srcSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0].map(h => String(h).trim());

  const idxName = headers.indexOf("医師名");
  const idxRetire = headers.indexOf("退職日");
  const idxNextChange = headers.findIndex(h => h.includes("次年度用") || h.includes("前年度からの変更"));
  const idxRemarks = headers.indexOf("勤務備考");
  const idxBreakRemarks = headers.findIndex(h => h.includes("勤務備考") && h.includes("休憩あり"));
  const idxInitShift = headers.indexOf("当初シフト(期間)");

  if (idxRetire === -1 || idxNextChange === -1 || idxRemarks === -1) {
    throw new Error(`シート「${srcSheetName}」に必須列（退職日 / 次年度用変更 / 勤務備考）がありません。`);
  }

  const outputRows = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (idxName > -1 && !String(row[idxName]).trim()) continue;

    const retireDate = row[idxRetire];
    const nextChange = String(row[idxNextChange] || "").trim();

    if (retireDate instanceof Date) continue;
    if (retireDate && String(retireDate).trim() !== "") continue;
    if (nextChange.includes("退職")) continue;

    const newRow = [...row];
    newRow[0] = outputRows.length + 1;

    const isChange = (nextChange === "あり");

    if (isChange) {
      newRow[idxRemarks] = "";
      if (idxBreakRemarks > -1) newRow[idxBreakRemarks] = "";
      if (idxInitShift > -1) newRow[idxInitShift] = "";
    } else {
      const newTerm = `${nextYearNum}/04/01～${nextYearNum + 1}/03/31`;
      const lastBlock = extractLastShiftBlock(row[idxRemarks]);
      if (lastBlock) {
        const updatedRemarks = `${newTerm}\n${lastBlock.content}`;
        newRow[idxRemarks] = updatedRemarks;
        if (idxBreakRemarks > -1 && typeof generateTextWithBreak === 'function') {
          newRow[idxBreakRemarks] = generateTextWithBreak(updatedRemarks);
        }
      }
    }

    outputRows.push(newRow);
  }

  const destSS = SpreadsheetApp.openById(MIGRATION_DEST_ID);
  const destMasterName = `(調整)常勤${nextYearNum}年度`;

  // 同名シートがある場合は一時リネームしてから新シート作成後に削除（全シート非表示エラー回避）
  const existingSheet = destSS.getSheetByName(destMasterName);
  if (existingSheet) existingSheet.setName(`${destMasterName}_旧_${Date.now()}`);

  const newSheet = srcSheet.copyTo(destSS);
  newSheet.setName(destMasterName);
  newSheet.showSheet();

  if (existingSheet) destSS.deleteSheet(existingSheet);

  // 固定行解除によるdeleteRowsクラッシュ防止のため、2行目以降を安全にクリア
  let maxRows = newSheet.getMaxRows();
  const maxCols = newSheet.getMaxColumns();
  if (maxRows > 1 && maxCols > 0) {
    const clearRange = newSheet.getRange(2, 1, maxRows - 1, maxCols);
    clearRange.clearContent();
    clearRange.setBackground(null);
  }

  if (outputRows.length > 0) {
    const requiredRows = outputRows.length + 1;
    if (maxRows < requiredRows) {
      newSheet.insertRowsAfter(maxRows, requiredRows - maxRows);
    }
    newSheet.getRange(2, 1, outputRows.length, outputRows[0].length).setValues(outputRows);

    maxRows = newSheet.getMaxRows();
    if (maxRows > requiredRows) {
      newSheet.deleteRows(requiredRows + 1, maxRows - requiredRows);
    }
  } else if (maxRows > 2) {
    newSheet.deleteRows(3, maxRows - 2);
  }

  return outputRows.length;
}

function extractLastShiftBlock(text) {
  if (!text) return null;
  const blocks = String(text).split(/\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}.*?[\n\r]/g);
  const validBlocks = blocks.filter(b => b.trim().length > 0);
  if (validBlocks.length === 0) return { content: String(text).trim() };
  return { content: validBlocks[validBlocks.length - 1].trim() };
}