// ==========================================
// 【Migration_PartTime】定期非常勤 次年度移行ロジック（常勤と完全同型・現行マスタコピー版）
// ==========================================

function createPartTimeMigrationSheet(targetYear) {
  const nextYearNum = parseInt(String(targetYear).replace("年度", ""), 10);
  const currentYearNum = nextYearNum - 1;

  const srcSheetName = `定期非常勤${currentYearNum}年度`;
  // ★シート命名規則も常勤と同じ「(調整)定期非常勤XXXX年度」に統一（旧「(調整中)...」があれば自動置換）
  const destSheetName = `(調整)定期非常勤${nextYearNum}年度`;
  const legacyDestSheetName = `(調整中)定期非常勤${nextYearNum}年度`;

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
  const idxRemarks = headers.indexOf("勤務備考");
  const idxBreakRemarks = headers.findIndex(h => h.includes("勤務備考") && h.includes("休憩あり"));
  const idxWage = headers.indexOf("契約時給");
  const idxWeeklyHours = headers.indexOf("週労働");
  const idxNextChange = headers.findIndex(h => h.includes("次年度用") || h.includes("前年度からの変更"));
  const idxInitShift = headers.indexOf("当初シフト(期間)");
  const idxChangeShift1 = headers.indexOf("変更シフト1(期間)");

  if (idxName === -1 || idxRemarks === -1) {
    throw new Error(`シート「${srcSheetName}」に必須列（医師名 / 勤務備考）がありません。`);
  }

  // 「※2026のみ※備考欄」のような前年度限定列は値をクリア対象にする
  const prevYearOnlyCols = [];
  headers.forEach((h, idx) => {
    if (h.includes(`${currentYearNum}のみ`)) prevYearOnlyCols.push(idx);
  });

  const outputRows = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const docName = String(row[idxName] || "").trim();
    if (!docName || docName === "★雛形") continue;

    // 退職者の除外
    const retireDate = idxRetire > -1 ? row[idxRetire] : "";
    const nextChange = idxNextChange > -1 ? String(row[idxNextChange] || "").trim() : "";
    if (retireDate instanceof Date) continue;
    if (retireDate && String(retireDate).trim() !== "") continue;
    if (nextChange.includes("退職") || nextChange.includes("満了")) continue;

    const newRow = [...row];
    // 先頭列（空見出し または "番号" / "No"）の連番振り直し
    if (headers[0] === "" || headers[0] === "番号" || /^no\.?$/i.test(headers[0])) {
      newRow[0] = outputRows.length + 1;
    }

    // 前年度限定列の値をクリア
    prevYearOnlyCols.forEach(cIdx => { newRow[cIdx] = ""; });

    // シフト展開列（当初シフト以降）は一旦クリア
    if (idxInitShift > -1) {
      for (let c = idxInitShift; c < newRow.length; c++) {
        newRow[c] = "";
      }
    }

    const isChange = (nextChange === "あり");
    if (isChange) {
      newRow[idxRemarks] = "";
      if (idxBreakRemarks > -1) newRow[idxBreakRemarks] = "";
      if (idxWeeklyHours > -1) newRow[idxWeeklyHours] = "";
    } else {
      // 定期非常勤は次年度上期（4/1～9/30）の期間で最新シフトブロックを引き継ぐ
      const newTerm = `${nextYearNum}/04/01～${nextYearNum}/09/30`;
      const updatedRemarks = buildNextYearShiftText_(row[idxRemarks], newTerm);
      newRow[idxRemarks] = updatedRemarks;

      if (idxBreakRemarks > -1) {
        newRow[idxBreakRemarks] = (typeof generateTextWithBreak === 'function')
          ? generateTextWithBreak(updatedRemarks)
          : buildNextYearShiftText_(row[idxBreakRemarks] || updatedRemarks, newTerm);
      }
    }

    // 契約時給が空欄の場合のみデフォルト「時給表どおり」を補完（特別時給などが入っている場合はそのまま維持）
    if (idxWage > -1 && !String(newRow[idxWage] || "").trim()) {
      newRow[idxWage] = "時給表どおり";
    }

    outputRows.push(newRow);
  }

  // 移行先スプレッドシートへ現行マスタを丸ごとコピー（ヘッダー構成・書式を完全維持）
  const destSS = SpreadsheetApp.openById(MIGRATION_DEST_ID);
  const existingSheet = destSS.getSheetByName(destSheetName);
  const legacySheet = destSS.getSheetByName(legacyDestSheetName);
  if (existingSheet) existingSheet.setName(`${destSheetName}_旧_${Date.now()}`);
  if (legacySheet) legacySheet.setName(`${legacyDestSheetName}_旧_${Date.now()}`);

  const newSheet = srcSheet.copyTo(destSS);
  newSheet.setName(destSheetName);
  newSheet.showSheet();

  if (existingSheet) destSS.deleteSheet(existingSheet);
  if (legacySheet) destSS.deleteSheet(legacySheet);

  // 前年度の「変更シフト1(期間)」以降の余分な履歴列を削除し、「当初シフト(期間)〜合計」までの基本構造に揃える
  if (idxChangeShift1 > -1) {
    const currentCols = newSheet.getMaxColumns();
    const deleteStartCol = idxChangeShift1 + 1;
    if (currentCols >= deleteStartCol) {
      newSheet.deleteColumns(deleteStartCol, currentCols - deleteStartCol + 1);
    }
  }

  const finalColCount = newSheet.getMaxColumns();
  const trimmedRows = outputRows.map(r => r.slice(0, finalColCount));

  // 既存データ行のクリア
  let maxRows = newSheet.getMaxRows();
  if (maxRows > 1 && finalColCount > 0) {
    const clearRange = newSheet.getRange(2, 1, maxRows - 1, finalColCount);
    clearRange.clearContent();
    clearRange.setBackground(null);
  }

  // 新データの書き込みと行数最適化（0行エラー完全防止）
  if (trimmedRows.length > 0) {
    const requiredRows = trimmedRows.length + 1;
    if (maxRows < requiredRows) {
      newSheet.insertRowsAfter(maxRows, requiredRows - maxRows);
    }
    newSheet.getRange(2, 1, trimmedRows.length, finalColCount).setValues(trimmedRows);

    maxRows = newSheet.getMaxRows();
    if (maxRows > requiredRows) {
      newSheet.deleteRows(requiredRows + 1, maxRows - requiredRows);
    }
  } else if (maxRows > 2) {
    newSheet.deleteRows(3, maxRows - 2);
  }

  return trimmedRows.length;
}