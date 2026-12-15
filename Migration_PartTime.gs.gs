// ==========================================
// 【Migration_PartTime】定期非常勤 次年度移行ロジック（0行エラー完全防止版）
// ==========================================

function createPartTimeMigrationSheet(targetYear) {
  const nextYearNum = parseInt(String(targetYear).replace("年度", ""), 10);
  const currentYearNum = nextYearNum - 1;

  const srcSheetName = `定期非常勤${currentYearNum}年度`;
  const destSheetName = `(調整中)定期非常勤${nextYearNum}年度`;
  const templateSheetName = "テンプレート";

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const srcSheet = ss.getSheetByName(srcSheetName);
  if (!srcSheet) throw new Error(`移行元シート「${srcSheetName}」が見つかりません。`);

  const srcLastRow = srcSheet.getLastRow();
  const srcLastCol = srcSheet.getLastColumn();
  if (srcLastRow < 2 || srcLastCol < 1) {
    throw new Error(`シート「${srcSheetName}」にデータが存在しません。`);
  }

  const destSS = SpreadsheetApp.openById(MIGRATION_DEST_ID);
  const templateSheet = destSS.getSheetByName(templateSheetName);
  if (!templateSheet) {
    throw new Error(`移行先スプレッドシートに「${templateSheetName}」シートが見つかりません。`);
  }

  const tmplMaxCols = templateSheet.getLastColumn();
  if (tmplMaxCols < 1) throw new Error(`「${templateSheetName}」シートに見出し列がありません。`);

  const tmplHeaders = templateSheet.getRange(1, 1, 1, tmplMaxCols).getValues()[0];

  let templateRuleText = "";
  const ruleIdx = tmplHeaders.findIndex(h => String(h).includes("ルール"));
  if (ruleIdx > -1 && templateSheet.getLastRow() >= 2) {
    templateRuleText = templateSheet.getRange(2, ruleIdx + 1).getValue();
  }

  const data = srcSheet.getRange(1, 1, srcLastRow, srcLastCol).getValues();
  const headers = data[0];
  const hMap = {};
  headers.forEach((h, i) => { hMap[String(h).trim()] = i; });

  const idxName = hMap["医師名"];
  const idxRetire = hMap["退職日"];
  const idxNextChange = headers.findIndex(h => String(h).includes("次年度用") || String(h).includes("前年度からの変更"));
  const idxRemarks = hMap["勤務備考"];

  const outputRows = [];
  let rowCount = 1;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (idxName !== undefined && !String(row[idxName]).trim()) continue;

    const retireDate = idxRetire !== undefined ? row[idxRetire] : "";
    const nextChange = idxNextChange > -1 ? String(row[idxNextChange] || "").trim() : "";

    if (retireDate instanceof Date) continue;
    if (retireDate && String(retireDate).trim() !== "") continue;
    if (nextChange.includes("退職") || nextChange.includes("満了")) continue;

    const currentShiftText = idxRemarks !== undefined ? row[idxRemarks] : "";
    const isChange = (nextChange === "あり");

    const newRow = new Array(tmplMaxCols).fill("");

    for (let c = 0; c < tmplMaxCols; c++) {
      const th = String(tmplHeaders[c]).trim();

      if (th === "番号") {
        newRow[c] = rowCount;
      } else if (th === "退職日") {
        newRow[c] = "";
      } else if (th.includes("保留")) {
        newRow[c] = isChange ? true : false;
      } else if (th.includes("対応不要")) {
        newRow[c] = false;
      } else if (th.includes("記入例")) {
        newRow[c] = currentShiftText;
      } else if (th.includes("ルール")) {
        newRow[c] = templateRuleText;
      } else if (th.includes("提案シフト")) {
        newRow[c] = isChange ? "" : generateKamikiShiftText(currentShiftText, nextYearNum);
      } else if (th === "契約時給") {
        newRow[c] = "時給表どおり";
      } else if (hMap[th] !== undefined) {
        newRow[c] = row[hMap[th]];
      }
    }

    outputRows.push(newRow);
    rowCount++;
  }

  // 同名シートがある場合は一時リネームしてから新シート作成後に削除（シート0枚エラー回避）
  const existingSheet = destSS.getSheetByName(destSheetName);
  if (existingSheet) existingSheet.setName(`${destSheetName}_旧_${Date.now()}`);

  const newSheet = templateSheet.copyTo(destSS);
  newSheet.setName(destSheetName);
  newSheet.showSheet();

  if (existingSheet) destSS.deleteSheet(existingSheet);

  // ヘッダーの動的書き換え
  const headerValues = [...tmplHeaders];
  for (let c = 0; c < headerValues.length; c++) {
    if (String(headerValues[c]).includes("記入例")) {
      headerValues[c] = `${currentYearNum}年度シフト（通期）記入例`;
    } else if (String(headerValues[c]).includes("提案シフト")) {
      headerValues[c] = `${nextYearNum}年度提案シフト`;
    }
  }
  newSheet.getRange(1, 1, 1, tmplMaxCols).setValues([headerValues]);

  // 既存データのクリア（2行目以降が存在する場合のみ）
  let currentMaxRows = newSheet.getMaxRows();
  if (currentMaxRows > 1) {
    newSheet.getRange(2, 1, currentMaxRows - 1, tmplMaxCols).clearContent();
  }

  // データ書き込みと行数の安全な調整（行数0エラー防止）
  if (outputRows.length > 0) {
    const requiredRows = outputRows.length + 1;
    if (currentMaxRows < requiredRows) {
      newSheet.insertRowsAfter(currentMaxRows, requiredRows - currentMaxRows);
    }
    newSheet.getRange(2, 1, outputRows.length, tmplMaxCols).setValues(outputRows);

    currentMaxRows = newSheet.getMaxRows();
    if (currentMaxRows > requiredRows) {
      newSheet.deleteRows(requiredRows + 1, currentMaxRows - requiredRows);
    }
  } else if (currentMaxRows > 2) {
    newSheet.deleteRows(3, currentMaxRows - 2);
  }

  return outputRows.length;
}

/**
 * 上期固定の日付変換（最新ブロックを抽出し 4/1～9/30 に変換）
 */
function generateKamikiShiftText(text, nextYear) {
  if (!text) return "";
  const blocks = String(text).trim().split(/\n\s*\n/);
  const latestBlock = blocks[blocks.length - 1];
  const targetTerm = `${nextYear}/04/01～${nextYear}/09/30`;

  if (/\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}.*?[\n\r]/.test(latestBlock)) {
    return latestBlock.replace(/\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}.*?[\n\r]/, targetTerm + "\n");
  }
  return targetTerm + "\n" + latestBlock;
}