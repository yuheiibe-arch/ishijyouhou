// ==========================================
// 【Migration_Core】移行機能のコアロジック（次年度自動判定・完了シート自動非表示版）
// ==========================================

const CALENDAR_SOURCE_ID = '1WlmirSDOPnIcV2cwY5ClXkMWBFMM-4zrAw4XFDNUPGw'; // カレンダーソース
const MIGRATION_DEST_ID = '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k'; // 移行先スプシ

/**
 * メニューから呼ばれる関数：ダイアログ表示
 */
function openMigrationDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Migration_UI')
    .setWidth(400)
    .setHeight(380);
  SpreadsheetApp.getUi().showModalDialog(html, '次年度移行処理');
}

/**
 * 現在のマスタシートと日付から「次年度」を動的に判定して返す
 */
function getMigrationYearInfo() {
  try {
    const activeSS = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const currentMonth = now.getMonth() + 1;
    // 会計年度ベース：4〜12月なら今年が今年度（次年度は+1）、1〜3月なら昨年が今年度（次年度は今年）
    const defaultNextFy = (currentMonth >= 4) ? now.getFullYear() + 1 : now.getFullYear();

    // 現在のスプシに存在する「常勤XXXX年度」「定期非常勤XXXX年度」から年度を取得
    const masterYears = new Set();
    activeSS.getSheets().forEach(s => {
      const m = s.getName().match(/^(?:常勤|定期非常勤)(\d{4})年度$/);
      if (m) masterYears.add(parseInt(m[1], 10));
    });

    // 元シートが存在する「次年度（＝元シート年度 + 1）」だけを候補にする
    const validNextYears = Array.from(masterYears)
      .map(y => y + 1)
      .filter(nextY => nextY >= defaultNextFy)
      .sort((a, b) => a - b);

    if (validNextYears.length === 0) {
      if (masterYears.size > 0) {
        validNextYears.push(Math.max(...masterYears) + 1);
      } else {
        validNextYears.push(defaultNextFy);
      }
    }

    const recommended = validNextYears.includes(defaultNextFy)
      ? `${defaultNextFy}年度`
      : `${validNextYears[0]}年度`;

    return {
      years: validNextYears.map(y => `${y}年度`),
      recommended: recommended
    };
  } catch (e) {
    console.error(e);
    return { years: [], recommended: "" };
  }
}

/**
 * 実行メイン関数
 */
function executeMigration(targetYear, targetType) {
  let msg = "";

  try {
    const nextYearNum = parseInt(String(targetYear).replace("年度", ""), 10);
    if (isNaN(nextYearNum)) throw new Error("対象年度が正しく指定されていません。");

    // 1. 常勤の処理
    if (targetType === 'all' || targetType === 'full') {
      const count = createFullTimeMigrationSheet(targetYear);
      msg += `【常勤】${count}件 作成完了\n`;
    }

    // 2. 定期非常勤の処理
    if (targetType === 'all' || targetType === 'part') {
      const count = createPartTimeMigrationSheet(targetYear);
      msg += `【定期非常勤】${count}件 作成完了\n`;
    }

    // 3. 移行先スプシ内の「(完了)」シートを自動で非表示にする
    const destSS = SpreadsheetApp.openById(MIGRATION_DEST_ID);
    const hiddenSheets = hideCompletedSheetsInDest_(destSS);
    if (hiddenSheets.length > 0) {
      msg += `\n📦 非表示にした完了シート:\n・${hiddenSheets.join('\n・')}\n`;
    }

    // 完了後のダイアログ表示
    const url = destSS.getUrl();
    const htmlOutput = HtmlService.createHtmlOutput(
      `<div style="font-family:sans-serif; padding:10px;">
        <h3 style="color:#0f9d58;">作成完了</h3>
        <p style="white-space:pre-wrap; font-size:13px;">${msg}</p>
        <p style="font-size:13px;">以下のリンクから移行シートを確認してください。</p>
        <p style="margin-top:15px; text-align:center;">
          <a href="${url}" target="_blank" style="display:inline-block; padding:10px 20px; background:#4285f4; color:#fff; text-decoration:none; border-radius:4px; font-weight:bold;">👉 移行シートを開く</a>
        </p>
       </div>`
    ).setWidth(420).setHeight(340);

    SpreadsheetApp.getUi().showModalDialog(htmlOutput, '処理完了');

  } catch (e) {
    console.error(e.stack);
    throw new Error(e.message);
  }
}

/**
 * 移行先スプレッドシートにある「(完了)常勤XXXX年度」「(完了)定期非常勤XXXX年度」等を自動非表示にする
 */
function hideCompletedSheetsInDest_(destSS) {
  const hiddenNames = [];
  const allSheets = destSS.getSheets();
  let visibleCount = allSheets.filter(s => !s.isSheetHidden()).length;

  allSheets.forEach(sheet => {
    if (sheet.isSheetHidden()) return;
    const name = sheet.getName().trim();

    // 「(完了)」または「（完了）」を含むシートを非表示化（最低1枚は表示シートを残す）
    const isCompletedSheet = /^[(\（]完了[)\）]/.test(name);
    if (isCompletedSheet && visibleCount > 1) {
      sheet.hideSheet();
      visibleCount--;
      hiddenNames.push(name);
    }
  });

  return hiddenNames;
}