// ==========================================
// 【Migration_FullTime】常勤 次年度移行ロジック（現行マスタ完全準拠・0行エラー防止版）
// ==========================================

function createFullTimeMigrationSheet(targetYear) {
  const nextYearNum = parseInt(String(targetYear).replace("年度", ""), 10);
  const currentYearNum = nextYearNum - 1;

  const srcSheetName = `常勤${currentYearNum}年度`;
  const destSheetName = `(調整)常勤${nextYearNum}年度`;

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
  const idxWeeklyHours = headers.indexOf("週労働");
  const idxNextChange = headers.findIndex(h => h.includes("次年度用") || h.includes("前年度からの変更"));
  const idxInitShift = headers.indexOf("当初シフト(期間)");
  const idxChangeShift1 = headers.indexOf("変更シフト1(期間)");

  if (idxName === -1 || idxRemarks === -1) {
    throw new Error(`シート「${srcSheetName}」に必須列（医師名 / 勤務備考）がありません。`);
  }

  // 「※2026のみ※備考欄」のような前年度限定列を特定して中身をクリア対象にする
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
    // 先頭列が番号列（空見出し または "番号" / "No"）なら連番を振り直す
    if (headers[0] === "" || headers[0] === "番号" || /^no\.?$/i.test(headers[0])) {
      newRow[0] = outputRows.length + 1;
    }

    // 前年度限定列の値をクリア
    prevYearOnlyCols.forEach(cIdx => { newRow[cIdx] = ""; });

    // シフト展開列（当初シフト以降）は次年度の再計算前なので一旦クリア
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
      const newTerm = `${nextYearNum}/04/01～${nextYearNum + 1}/03/31`;
      const updatedRemarks = buildNextYearShiftText_(row[idxRemarks], newTerm);
      newRow[idxRemarks] = updatedRemarks;

      if (idxBreakRemarks > -1) {
        newRow[idxBreakRemarks] = (typeof generateTextWithBreak === 'function')
          ? generateTextWithBreak(updatedRemarks)
          : buildNextYearShiftText_(row[idxBreakRemarks] || updatedRemarks, newTerm);
      }
    }

    outputRows.push(newRow);
  }

  // 移行先スプレッドシートへ現行マスタを丸ごとコピー（書式・列構成を100%維持）
  const destSS = SpreadsheetApp.openById(MIGRATION_DEST_ID);
  const existingSheet = destSS.getSheetByName(destSheetName);
  if (existingSheet) existingSheet.setName(`${destSheetName}_旧_${Date.now()}`);

  const newSheet = srcSheet.copyTo(destSS);
  newSheet.setName(destSheetName);
  newSheet.showSheet();

  if (existingSheet) destSS.deleteSheet(existingSheet);

  // 前年度の「変更シフト1(期間)」以降の余分な履歴列があれば削除し、「当初シフト(期間)〜合計(9列)」までの綺麗な型に整える
  if (idxChangeShift1 > -1) {
    const currentCols = newSheet.getMaxColumns();
    const deleteStartCol = idxChangeShift1 + 1; // 1始まり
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

/**
 * 勤務備考から最新の期間ブロックを取り出し、新しい期間ヘッダーに差し替える共通ヘルパー
 */
function buildNextYearShiftText_(text, newTermStr) {
  if (!text) return "";
  const clean = String(text).replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
  if (!clean) return "";

  // 期間行（YYYY/MM/DD～YYYY/MM/DD）ごとに分割し、最新のブロックを取得
  const blockRegex = /(?=\d{4}[\/\-年]\d{1,2}[\/\-月]\d{1,2}日?\s*[～~〜\-−ー])/;
  const parts = clean.split(blockRegex).map(b => b.trim()).filter(Boolean);
  const latestBlock = parts.length > 0 ? parts[parts.length - 1] : clean;

  // 先頭の期間行を新期間に置換
  const headerLineRegex = /^\d{4}[\/\-年]\d{1,2}[\/\-月]\d{1,2}日?\s*[～~〜\-−ー]\s*\d{4}[\/\-年]\d{1,2}[\/\-月]\d{1,2}日?[ \t]*\n?/;
  if (headerLineRegex.test(latestBlock)) {
    const body = latestBlock.replace(headerLineRegex, "").trim();
    return body ? `${newTermStr}\n${body}` : newTermStr;
  }
  return `${newTermStr}\n${latestBlock}`;
}