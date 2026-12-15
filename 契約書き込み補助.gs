/**
 * 【本番用】契約情報シートからの自動転記スクリプト（動的年度対応版）
 * 契約情報シートの最新回答を読み取り、対象年度の常勤・定期非常勤シートへ自動で振り分けて転記します。
 */
function transferContractToMaster() {
  const targetSs = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 外部マスタ（契約情報）の取得
  const extUrl = 'https://docs.google.com/spreadsheets/d/1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA/edit';
  let extSs;
  try {
    extSs = SpreadsheetApp.openByUrl(extUrl);
  } catch (e) {
    console.error("❌ 外部マスタが開けません。アクセス権限を確認してください。");
    return;
  }

  const sourceSheet = extSs.getSheetByName('契約情報');
  if (!sourceSheet) {
    console.error("❌ 契約情報シートが見つかりません。");
    return;
  }

  const sourceLastRow = sourceSheet.getLastRow();
  const sourceLastCol = sourceSheet.getLastColumn();
  if (sourceLastRow < 2) {
    console.error("⚠️ 転記するデータ（回答）がありません。");
    return;
  }

  const sourceHeaders = sourceSheet.getRange(1, 1, 1, sourceLastCol).getValues()[0].map(h => String(h).trim());
  const rawForm = sourceSheet.getRange(sourceLastRow, 1, 1, sourceLastCol).getValues()[0];

  const getVal = (colName) => {
    const idx = sourceHeaders.findIndex(h => h.includes(colName));
    return idx !== -1 ? rawForm[idx] : "";
  };

  // 2. 基本情報と対象年度の動的判定
  const doctorName = String(getVal('医師名') || getVal('氏名') || rawForm[3] || "").replace(/先生$/, "").trim();
  if (!doctorName) {
    console.error("❌ 医師名が取得できませんでした。処理を終了します。");
    return;
  }

  const entryDateRaw = getVal('入職日') || rawForm[5];
  const fyRaw = String(getVal('採用年度') || "").trim();

  // 年度を「採用年度」→「入職日」→「現在日付の会計年度」の優先順で動的決定
  const now = new Date();
  let targetFyNum = (now.getMonth() + 1 >= 4) ? now.getFullYear() : now.getFullYear() - 1;

  if (fyRaw) {
    const parsedFy = parseInt(fyRaw.replace("年度", ""), 10);
    if (!isNaN(parsedFy)) targetFyNum = parsedFy;
  } else if (entryDateRaw) {
    const d = (entryDateRaw instanceof Date) ? entryDateRaw : new Date(entryDateRaw);
    if (!isNaN(d.getTime())) {
      targetFyNum = (d.getMonth() + 1 < 4) ? d.getFullYear() - 1 : d.getFullYear();
    }
  }
  const fyEndYear = targetFyNum + 1;

  const employmentType = String(getVal('主務') || getVal('雇用形態') || getVal('採用区分') || rawForm[7] || "").trim();
  const isJoukin = employmentType.includes("常勤") && !employmentType.includes("非常勤");
  const targetSheetName = isJoukin ? `常勤${targetFyNum}年度` : `定期非常勤${targetFyNum}年度`;
  const targetSheet = targetSs.getSheetByName(targetSheetName);

  if (!targetSheet) {
    console.error(`❌ 転記先シート「${targetSheetName}」が見つかりません。`);
    return;
  }

  const medId = String(getVal('医籍番号') || rawForm[2] || "").trim();
  const jinjerId = String(getVal('jinjer番号') || rawForm[8] || "").trim();
  const kanaRaw = String(getVal('シメイ') || getVal('フリガナ') || getVal('カナ') || rawForm[4] || "").trim();
  const specialty = String(getVal('専門') || rawForm[6] || "").trim();
  const holChoice = String(getVal('祝日') || "").trim();
  const nyChoice = String(getVal('年末年始') || "").trim();
  const kanriChoice = String(getVal('管理医師') || "").trim();

  // 3. データの整形・正規化
  const cleanKana = kanaRaw.replace(/[\s \/／]/g, "").trim();
  const kanriStatus = (isJoukin && (kanriChoice.includes("管理") || kanriChoice.includes("有") || kanriChoice.includes("はい"))) ? "管理" : "";

  const bikouHolText = holChoice.includes("無") ? "勤務なし" : "勤務あり";
  const bikouNyText = nyChoice.includes("無") ? "勤務なし" : "勤務あり";

  let formattedStart = "";
  if (entryDateRaw instanceof Date) {
    formattedStart = Utilities.formatDate(entryDateRaw, Session.getScriptTimeZone(), "yyyy/MM/dd");
  } else if (entryDateRaw) {
    const parsed = new Date(entryDateRaw);
    formattedStart = !isNaN(parsed.getTime())
      ? Utilities.formatDate(parsed, Session.getScriptTimeZone(), "yyyy/MM/dd")
      : String(entryDateRaw).trim();
  }

  let initialShiftPeriod = "";
  let periodNoZero = "";
  if (formattedStart) {
    initialShiftPeriod = `${formattedStart}～${fyEndYear}/03/31`;
    const pParts = formattedStart.split("/");
    if (pParts.length === 3) {
      periodNoZero = `${pParts[0]}/${parseInt(pParts[1], 10)}/${parseInt(pParts[2], 10)}～${fyEndYear}/3/31`;
    } else {
      periodNoZero = `${formattedStart}～${fyEndYear}/3/31`;
    }
  }

  const normalizeFreqLocal = (rawFreq) => {
    if (!rawFreq) return "";
    if (rawFreq.includes("毎週")) return "毎週";
    const nums = rawFreq.match(/[1-5１-５]/g);
    if (nums) {
      const normalizedNums = [...new Set(nums.map(v => parseInt(v.replace(/[１-５]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0)), 10)))].sort((a, b) => a - b);
      return `第${normalizedNums.join('・')}`;
    }
    return rawFreq;
  };

  // 4. 各曜日のシフト時間計算・勤務備考の構築
  const dows = ["月", "火", "水", "木", "金", "土", "日"];
  const bikouLines = periodNoZero ? [periodNoZero] : [];
  const breakBikouLines = periodNoZero ? [periodNoZero] : [];
  const uniqueLocs = new Set();

  const dailyHoursStr = { "月": "休", "火": "休", "水": "休", "木": "休", "金": "休", "土": "休", "日": "休" };
  let totalHoursNum = 0;

  dows.forEach((d, i) => {
    let freqIdx = sourceHeaders.findIndex(h => h.includes(d) && (h.includes('頻度') || h.includes('ペース') || h.includes('週')));
    let timeIdx = sourceHeaders.findIndex(h => h.includes(d) && (h.includes('時間') || h.includes('何時から')));
    let locIdx  = sourceHeaders.findIndex(h => h.includes(d) && (h.includes('拠点') || h.includes('勤務地')));

    if (freqIdx === -1) freqIdx = 9 + i;
    if (timeIdx === -1) timeIdx = 16 + i;
    if (locIdx === -1)  locIdx = 23 + i;

    const rawFreq = String(rawForm[freqIdx] || "").trim();
    const time = String(rawForm[timeIdx] || "").trim();
    const rawLoc = String(rawForm[locIdx] || "").trim();

    if (time && time !== "休" && time !== "休日" && time.includes("-")) {
      const cleanLoc = rawLoc.replace(/【.*?】/, "").trim();
      if (cleanLoc) uniqueLocs.add(cleanLoc);

      const timeTrimmed = time.replace(/^0/, "").replace(/-0/, "-").replace("-", "～");
      const cleanFreq = normalizeFreqLocal(rawFreq);

      const baseLine = `【${cleanLoc}】${cleanFreq}${d}曜日：${timeTrimmed}`;
      bikouLines.push(baseLine);

      const [sStr, eStr] = time.split("-");
      const sHour = parseInt(sStr.split(":")[0], 10);
      const eHour = parseInt(eStr.split(":")[0], 10);
      const sMin = parseInt(sStr.split(":")[1], 10) / 60;
      const eMin = parseInt(eStr.split(":")[1], 10) / 60;

      const sDecimal = sHour + (isNaN(sMin) ? 0 : sMin);
      const eDecimal = eHour + (isNaN(eMin) ? 0 : eMin);
      let hours = eDecimal - sDecimal;

      let hasBreak = false;
      if (sDecimal <= 13 && eDecimal >= 15) {
        hasBreak = true;
        hours -= 2;
      }

      dailyHoursStr[d] = `${hours}h`;
      totalHoursNum += hours;

      if (hasBreak) {
        breakBikouLines.push(`${baseLine} (休憩13:00～15:00)`);
      } else {
        breakBikouLines.push(baseLine);
      }
    }
  });

  const footer = `（祝日：${bikouHolText}／年末年始：${bikouNyText}）`;
  bikouLines.push(footer);
  breakBikouLines.push(footer);

  const shumu = uniqueLocs.size === 1 ? Array.from(uniqueLocs)[0] : "";

  // 5. 転記先シートへの動的マッピングと一括書き込み
  const targetLastCol = targetSheet.getLastColumn();
  const actualTargetLastCol = targetLastCol > 0 ? targetLastCol : 36;
  const targetHeaders = targetLastCol > 0 ? targetSheet.getRange(1, 1, 1, targetLastCol).getValues()[0].map(h => String(h).trim()) : [];

  const getTargetCol = (name) => targetHeaders.indexOf(name);
  const newRowData = new Array(actualTargetLastCol).fill("");

  const mapData = (colName, val) => {
    const idx = getTargetCol(colName);
    if (idx !== -1) newRowData[idx] = val;
  };

  if (getTargetCol('番号') !== -1 && typeof getNextNumber === 'function') {
    mapData('番号', getNextNumber(targetSheet));
  }
  mapData('医籍番号', medId);
  mapData('jinjer番号', jinjerId);
  mapData('医師名', doctorName);
  mapData('シメイ', cleanKana);
  mapData('フリガナ', cleanKana);
  mapData('入職日', formattedStart);
  mapData('専門', specialty);
  mapData('主務', shumu);
  mapData('祝日', holChoice);
  mapData('年末年始', nyChoice);
  mapData('管理医師', kanriStatus);
  mapData('週労働', totalHoursNum);
  mapData('勤務備考', bikouLines.join('\n'));
  mapData('勤務備考（休憩あり）', breakBikouLines.join('\n'));
  mapData('当初シフト(期間)', initialShiftPeriod);

  dows.forEach(d => mapData(d, dailyHoursStr[d]));
  mapData('合計', totalHoursNum + "h");

  const appendRowIdx = targetSheet.getLastRow() + 1;
  targetSheet.getRange(appendRowIdx, 1, 1, actualTargetLastCol).setValues([newRowData]);

  console.log(`✅ 【転記成功】${doctorName} 先生のデータを「${targetSheetName}」の ${appendRowIdx} 行目に書き込みました。`);
}