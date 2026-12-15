// ==========================================
// 【Utils】共通ヘルパー関数群（一本化・動的年度対応版）
// ==========================================

/**
 * 現在の会計年度（西暦4桁）を返す
 */
function getCurrentFiscalYearNum_() {
  const now = new Date();
  return (now.getMonth() + 1 >= 4) ? now.getFullYear() : now.getFullYear() - 1;
}

/**
 * 備考欄解析（最強パーサー統合版）
 */
function parseRemarksRobust(text, targetYearNum) {
  if (!text) return [];
  const fy = targetYearNum ? parseInt(String(targetYearNum).replace("年度", ""), 10) : getCurrentFiscalYearNum_();
  const defaultStart = new Date(`${fy}/04/01`);

  text = String(text).replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const lines = text.split("\n");
  const blocks = [];

  let currentBlock = { startDate: defaultStart, hours: [0, 0, 0, 0, 0, 0, 0], hasHours: false, weekRules: {} };
  let isDateFound = false;

  lines.forEach(line => {
    line = line.trim();
    if (!line) return;

    // 1. 日付ブロックの検出
    let dateMatch = line.match(/(\d{4})[\/\.\-](\d{1,2})[\/\.\-](\d{1,2})/);
    if (!dateMatch) {
      const jpDateMatch = line.match(/(\d{4})\s*年\s*(\d{1,2})\s*月(?:\s*(\d{1,2})\s*日)?/);
      if (jpDateMatch) {
        const day = jpDateMatch[3] ? jpDateMatch[3] : "1";
        dateMatch = [jpDateMatch[0], jpDateMatch[1], jpDateMatch[2], day];
      }
    }

    if (dateMatch) {
      if (isDateFound || currentBlock.hasHours) {
        blocks.push(currentBlock);
      }
      const newDate = new Date(`${dateMatch[1]}/${dateMatch[2]}/${dateMatch[3]}`);
      currentBlock = { startDate: newDate, hours: [0, 0, 0, 0, 0, 0, 0], hasHours: false, weekRules: {} };
      isDateFound = true;
      return;
    }

    // 2. 労働時間の計算
    let startH, startM, endH, endM;
    let validTime = false;
    const timeRegexColon = /(\d{1,2})[:：](\d{2})\s*[～~〜\-\u2010\u2011\u2013\u2014\u2212\uFF0D]\s*(\d{1,2})[:：](\d{2})/;
    const matchColon = line.match(timeRegexColon);

    if (matchColon) {
      startH = parseInt(matchColon[1], 10); startM = parseInt(matchColon[2], 10);
      endH = parseInt(matchColon[3], 10); endM = parseInt(matchColon[4], 10);
      validTime = true;
    } else {
      const timeRegexHour = /(\d{1,2})\s*[～~〜\-\u2010\u2011\u2013\u2014\u2212\uFF0D]\s*(\d{1,2})\s*時/;
      const matchHour = line.match(timeRegexHour);
      if (matchHour) {
        startH = parseInt(matchHour[1], 10); startM = 0;
        endH = parseInt(matchHour[2], 10); endM = 0;
        validTime = true;
      }
    }

    if (!validTime) return;

    let workMinutes = (endH * 60 + endM) - (startH * 60 + startM);
    const sDecimal = startH + (startM / 60);
    const eDecimal = endH + (endM / 60);
    if (sDecimal <= 13 && eDecimal >= 15) {
      workMinutes -= 120;
    }
    const workHours = parseFloat((workMinutes / 60).toFixed(2));
    if (workHours <= 0) return;

    // 3. 曜日と週指定の抽出
    const tWithoutLoc = line.replace(/【.*?】/, "");
    const dowMatch = tWithoutLoc.match(/(月|火|水|木|金|土|日)曜?日?/);

    if (dowMatch) {
      const dayOfWeek = dowMatch[1];
      const dowMap = { "月": 0, "火": 1, "水": 2, "木": 3, "金": 4, "土": 5, "日": 6 };
      const dayIndex = dowMap[dayOfWeek];

      const beforeDow = tWithoutLoc.split(dowMatch[0])[0];
      let targetWeeks = [1, 2, 3, 4, 5];

      if (!beforeDow.includes("毎週")) {
        const normalized = beforeDow.replace(/[０-９]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0));
        const digits = normalized.match(/\d/g);
        if (digits) {
          targetWeeks = digits.map(Number).filter(n => n >= 1 && n <= 5);
        }
      }

      if (targetWeeks.length > 0) {
        if (!currentBlock.weekRules[dayIndex]) currentBlock.weekRules[dayIndex] = new Set();
        targetWeeks.forEach(w => currentBlock.weekRules[dayIndex].add(w));
        currentBlock.hours[dayIndex] = Math.max(currentBlock.hours[dayIndex], workHours);
        currentBlock.hasHours = true;
      }
    }
  });

  if (currentBlock.hasHours) blocks.push(currentBlock);
  return blocks;
}

/**
 * フォーム回答ヘッダーからの列検索（常勤・非常勤・第2期判定統合版）
 */
function findTargetIndex(headers, keywords, isFull, is2nd, isPartTime) {
  const candidates = [];
  for (let i = 0; i < headers.length; i++) {
    const h = String(headers[i]);
    if (!keywords.every(k => h.includes(k))) continue;

    const has2ndTag = h.includes("第2期");
    if ((is2nd && !has2ndTag) || (!is2nd && has2ndTag)) continue;

    if (isFull && h.includes("定期非常勤")) continue;
    if (isPartTime && h.includes("常勤") && !h.includes("定期非常勤")) continue;

    const hasPartTimeTag = h.includes("定期非常勤");
    const isShiftRelated = keywords.some(k => k.includes("勤務") || k.includes("拠点") || k.includes("曜日"));
    if (isShiftRelated) {
      if ((isPartTime && !hasPartTimeTag) || (!isPartTime && hasPartTimeTag)) continue;
    }
    candidates.push(i);
  }
  if (candidates.length === 0) return -1;
  return isFull ? candidates[candidates.length - 1] : candidates[0];
}

function calculateNetWorkMinutesStrict(startH, startM, endH, endM) {
  const start = startH * 60 + startM;
  let end = endH * 60 + endM;
  if (end < start) end += 24 * 60;
  let duration = end - start;
  if (start <= 13 * 60 && end >= 15 * 60) duration -= 120;
  return duration;
}

/**
 * 見出し名での値取得（完全一致を最優先し、なければ部分一致）
 */
function getValueByHeader(headers, rowData, keyword) {
  let index = headers.findIndex(h => String(h).trim() === keyword);
  if (index === -1) {
    index = headers.findIndex(h => String(h).includes(keyword));
  }
  return (index > -1) ? rowData[index] : "";
}

function removePrefix(s) {
  if (!s) return "";
  const str = String(s);
  const cleaned = str.replace(/^【[^】]+】/, '');
  return (cleaned === "") ? str.replace(/【|】/g, '') : cleaned;
}

function unifyWording(rawVal) {
  if (!rawVal) return "勤務なし";
  const s = String(rawVal).trim();
  if (s.includes("なし") || s.includes("休") || s.includes("無")) return "勤務なし";
  if (s.includes("あり") || s.includes("勤") || s.includes("有")) return "勤務あり";
  return s;
}

function getDayBefore(dVal) {
  if (!dVal) return "";
  const d = new Date(dVal);
  if (isNaN(d.getTime())) return "";
  d.setDate(d.getDate() - 1);
  return formatDateJp(d);
}

function formatDateJp(d) {
  if (!d) return "";
  const dt = new Date(d);
  if (isNaN(dt.getTime())) return String(d);
  return `${dt.getFullYear()}/${dt.getMonth() + 1}/${dt.getDate()}`;
}

function formatDate(date) {
  if (!date) return "";
  return Utilities.formatDate(date, "JST", "yyyy/MM/dd");
}

function checkDayContext() {
  return false;
}

/**
 * 番号列の最大値+1を安全に採番
 */
function getNextNumber(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  const max = values.reduce((a, b) => Math.max(Number(a) || 0, Number(b) || 0), 0);
  return max + 1;
}

function filterBlocksByYearAndEntry(blocks, entryDate, fyEnd) {
  const result = [];
  blocks.sort((a, b) => a.startDate - b.startDate);
  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    if (block.startDate > fyEnd) continue;
    const nextBlockStart = (i + 1 < blocks.length) ? blocks[i + 1].startDate : new Date("2100/01/01");
    if (nextBlockStart <= entryDate) continue;
    if (block.startDate < entryDate) {
      const adjustedBlock = JSON.parse(JSON.stringify(block));
      adjustedBlock.startDate = new Date(entryDate);
      result.push(adjustedBlock);
    } else {
      result.push(block);
    }
  }
  return result;
}

function standardizeRemarksFormat(text) {
  if (!text) return "";
  let s = String(text);
  s = s.replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
  s = s.replace(/ /g, " ");
  s = s.replace(/(\d{1,2}[:：]\d{2})\s*[~〜\-ｰ\u2010\u2011\u2013\u2014\u2212]\s*(\d{1,2}[:：]\d{2})/g, "$1～$2");
  s = s.replace(/(\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})\s*[~〜\-ｰ\u2010\u2011\u2013\u2014\u2212]\s*(\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})/g, "$1～$2");
  s = s.replace(/(曜日)\s+(\d)/g, "$1：$2");
  s = s.replace(/(曜日)(\d{1,2}[:：])/g, "$1：$2");
  return s;
}

function parseRemarksToTextBlocks(text, targetYearNum) {
  if (!text) return [];
  const fy = targetYearNum ? parseInt(String(targetYearNum).replace("年度", ""), 10) : getCurrentFiscalYearNum_();
  const FY_START = new Date(`${fy}/04/01`);
  const FY_END = new Date(`${fy + 1}/03/31`);

  const lines = text.split("\n");
  const blocks = [];
  let currentBlock = { startDate: null, endDate: null, lines: [] };
  let hasDate = false;

  lines.forEach(line => {
    line = line.trim();
    if (!line) return;
    const dateMatch = line.match(/(\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})/);
    if (dateMatch) {
      if (currentBlock.lines.length > 0 || hasDate) {
        blocks.push(currentBlock);
      }
      const parts = line.split("～");
      const sDate = new Date(parts[0]);
      const eDate = parts[1] ? new Date(parts[1]) : FY_END;
      currentBlock = { startDate: sDate, endDate: eDate, lines: [] };
      hasDate = true;
    } else if (!line.startsWith("（祝日")) {
      currentBlock.lines.push(line);
    }
  });

  if (currentBlock.lines.length > 0 || hasDate) {
    if (!currentBlock.startDate) {
      currentBlock.startDate = FY_START;
      currentBlock.endDate = FY_END;
    }
    blocks.push(currentBlock);
  }
  return blocks;
}

function getShiftForDay(date, shiftLines, isHoliday, hRule, isNewYear, nRule) {
  if (isHoliday && String(hRule).match(/(無|なし|×|不可|勤務なし)/)) return "";
  if (isNewYear && String(nRule).match(/(無|なし|×|不可|勤務なし)/)) return "";

  const dayOfWeek = date.getDay();
  const weekNum = Math.floor((date.getDate() - 1) / 7) + 1;
  const jpDays = ["日", "月", "火", "水", "木", "金", "土"];
  const targetDayStr = jpDays[dayOfWeek];

  const matchedShifts = [];

  for (const line of shiftLines) {
    if (line.indexOf(targetDayStr + "曜日") === -1 && line.indexOf(targetDayStr + "曜") === -1) continue;
    let isMatch = false;

    if (line.includes("毎週")) {
      isMatch = true;
    } else {
      const beforeDow = line.split(targetDayStr + "曜")[0];
      const normalized = beforeDow.replace(/[０-９]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0));
      const digits = normalized.match(/\d/g);

      if (digits) {
        const weeks = digits.map(Number);
        if (weeks.includes(weekNum)) isMatch = true;
      }
    }

    if (isMatch) {
      const formatted = formatShiftLine(line);
      if (formatted) matchedShifts.push(formatted);
    }
  }

  return matchedShifts.join('\n');
}

function formatShiftLine(line) {
  const locMatch = line.match(/(【.*?】)/);
  const location = locMatch ? locMatch[1] : "";
  const timeMatch = line.match(/(\d{1,2})[:：](\d{2})\s*～\s*(\d{1,2})[:：](\d{2})/);
  if (timeMatch) {
    const startH = timeMatch[1];
    const startM = timeMatch[2];
    const endH = timeMatch[3];
    const endM = timeMatch[4];
    const startStr = (startM === "00") ? startH : `${startH}:${startM}`;
    const endStr = (endM === "00") ? endH : `${endH}:${endM}`;
    return `${location}${startStr}-${endStr}`;
  }
  return "";
}

function calculateWorkHours_AbsoluteBreak(shiftText) {
  if (!shiftText) return 0;

  const shiftLines = shiftText.split('\n');
  let totalHours = 0;

  for (const shift of shiftLines) {
    const match = shift.match(/(\d{1,2})(:(\d{2}))?-(\d{1,2})(:(\d{2}))?/);
    if (!match) continue;

    const startH = parseInt(match[1], 10);
    const startM = match[3] ? parseInt(match[3], 10) : 0;
    const startMin = startH * 60 + startM;

    const endH = parseInt(match[4], 10);
    const endM = match[6] ? parseInt(match[6], 10) : 0;
    let endMin = endH * 60 + endM;

    if (endMin < startMin) endMin += 24 * 60;

    const duration = endMin - startMin;
    const overlapStart = Math.max(startMin, 13 * 60);
    const overlapEnd = Math.min(endMin, 15 * 60);

    const breakDuration = (overlapEnd > overlapStart) ? (overlapEnd - overlapStart) : 0;
    const netWorkMinutes = duration - breakDuration;
    totalHours += Math.max(0, netWorkMinutes / 60);
  }

  return totalHours;
}