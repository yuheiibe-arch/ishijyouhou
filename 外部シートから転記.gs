// ==========================================
// 【Import Module】外部シートからの転記モジュール（常勤・定期非常勤 完全同型対応版）
// ==========================================

function openExternalImportDialog() {
  ExternalDataImporter.showDialog();
}

function checkExistingSheets(selectedSheets, targetYear) {
  return ExternalDataImporter.checkExisting(selectedSheets, targetYear);
}

function runExternalImportBatch(selectedSheets, targetYear) {
  return ExternalDataImporter.processImport(selectedSheets, targetYear);
}

const ExternalDataImporter = {

  EXTERNAL_SS_ID: '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k',

  /**
   * 1. 外部シートを読み込み、ダイアログを表示する
   */
  showDialog: function() {
    const ui = SpreadsheetApp.getUi();
    try {
      const extSs = SpreadsheetApp.openById(this.EXTERNAL_SS_ID);
      const extSheets = extSs.getSheets();

      // 非表示ではない「調整」を含むシートを対象にする
      const targetSheets = extSheets
        .filter(s => !s.isSheetHidden() && s.getName().includes("調整"))
        .map(s => s.getName());

      if (targetSheets.length === 0) {
        ui.alert("お知らせ", "外部ファイルに表示中の「調整」シートが見つかりませんでした。", ui.ButtonSet.OK);
        return;
      }

      const now = new Date();
      const currentMonth = now.getMonth() + 1;
      const currentYear = now.getFullYear();
      const nextYear = (currentMonth <= 3) ? currentYear : currentYear + 1;

      const htmlTemplate = HtmlService.createTemplate(`
        <!DOCTYPE html>
        <html>
          <head>
            <base target="_top">
            <style>
              body { font-family: sans-serif; padding: 10px; color: #333; }
              .container { display: flex; flex-direction: column; gap: 15px; }
              .form-group { display: flex; flex-direction: column; gap: 5px; }
              label { font-weight: bold; font-size: 14px; }
              input[type="number"] { padding: 8px; font-size: 14px; border-radius: 4px; border: 1px solid #ccc; width: 100px; }
              .sheet-list { border: 1px solid #ccc; padding: 10px; border-radius: 4px; max-height: 130px; overflow-y: auto; background: #f9f9f9; }
              .sheet-item { display: flex; align-items: center; gap: 8px; margin-bottom: 5px; font-size: 13px; }
              .buttons { margin-top: 10px; display: flex; justify-content: flex-end; gap: 10px; }
              button { padding: 8px 16px; border: none; border-radius: 4px; cursor: pointer; font-size: 14px; }
              .btn-cancel { background-color: #f3f3f3; color: #333; }
              .btn-submit { background-color: #4285f4; color: white; font-weight: bold; }
              .btn-submit:hover { background-color: #357ae8; }
              .btn-submit:disabled { background-color: #a0c1f9; cursor: not-allowed; }
            </style>
          </head>
          <body>
            <div class="container">
              <div class="form-group">
                <label for="year">① 作成する年度</label>
                <div><input type="number" id="year" value="<?= nextYear ?>"> 年度</div>
              </div>

              <div class="form-group">
                <label>② 転記するシートを選択</label>
                <div class="sheet-list">
                  <? for (let i = 0; i < sheets.length; i++) { ?>
                    <label class="sheet-item">
                      <input type="checkbox" name="sheetCheck" value="<?= sheets[i] ?>" checked>
                      <?= sheets[i] ?>
                    </label>
                  <? } ?>
                </div>
              </div>

              <div class="buttons">
                <button class="btn-cancel" onclick="google.script.host.close()">キャンセル</button>
                <button class="btn-submit" onclick="runScript()">転 記</button>
              </div>
            </div>

            <script>
              function runScript() {
                const year = document.getElementById('year').value;
                const checkboxes = document.querySelectorAll('input[name="sheetCheck"]:checked');
                const selectedSheets = Array.from(checkboxes).map(cb => cb.value);

                if (selectedSheets.length === 0) {
                  alert("シートを1つ以上選択してください。");
                  return;
                }
                if (!year) {
                  alert("年度を入力してください。");
                  return;
                }

                const btn = document.querySelector('.btn-submit');
                btn.disabled = true;
                btn.innerText = '確認中...';

                google.script.run
                  .withSuccessHandler(function(existingSheets) {
                    if (existingSheets.length > 0) {
                      const msg = "以下のシートは既に存在します。上書き（既存のシートを削除して再作成）しますか？\\n\\n" + existingSheets.join("\\n");
                      if (!confirm(msg)) {
                        btn.disabled = false;
                        btn.innerText = '転 記';
                        return;
                      }
                    }

                    btn.innerText = '処理中...';
                    google.script.run
                      .withSuccessHandler(function() {
                        google.script.host.close();
                      })
                      .withFailureHandler(function(err) {
                        alert('エラーが発生しました: ' + err);
                        btn.disabled = false;
                        btn.innerText = '転 記';
                      })
                      .runExternalImportBatch(selectedSheets, year);
                  })
                  .withFailureHandler(function(err) {
                    alert('エラーが発生しました: ' + err);
                    btn.disabled = false;
                    btn.innerText = '転 記';
                  })
                  .checkExistingSheets(selectedSheets, year);
              }
            </script>
          </body>
        </html>
      `);

      htmlTemplate.nextYear = nextYear;
      htmlTemplate.sheets = targetSheets;

      const html = htmlTemplate.evaluate().setWidth(400).setHeight(350);
      ui.showModalDialog(html, '外部シートからの転記');

    } catch (e) {
      ui.alert("エラー", "外部ファイルへのアクセスに失敗しました。\n" + e.message, ui.ButtonSet.OK);
    }
  },

  /**
   * 作成予定のシートが既に存在するかをチェックしてリストを返す
   */
  checkExisting: function(selectedSheets, targetYear) {
    const activeSs = SpreadsheetApp.getActiveSpreadsheet();
    const existingNames = [];

    for (const sheetName of selectedSheets) {
      const isPartTime = sheetName.includes("非常勤");
      const isFullTime = !isPartTime && sheetName.includes("常勤");
      const targetName = (isFullTime ? "常勤" : isPartTime ? "定期非常勤" : "不明") + targetYear + "年度";

      if (activeSs.getSheetByName(targetName)) {
        existingNames.push(targetName);
      }
    }
    return [...new Set(existingNames)];
  },

  /**
   * 2. 実際の転記処理を行う（常勤・定期非常勤共通フォーマット ＆ シフト表展開）
   */
  processImport: function(selectedSheets, targetYear) {
    const extSs = SpreadsheetApp.openById(this.EXTERNAL_SS_ID);
    const activeSs = SpreadsheetApp.getActiveSpreadsheet();
    let successCount = 0;

    for (const sheetName of selectedSheets) {
      const sourceSheet = extSs.getSheetByName(sheetName);
      if (!sourceSheet) continue;

      const isPartTime = sheetName.includes("非常勤");
      const isFullTime = !isPartTime && sheetName.includes("常勤");
      const typeLabel = isFullTime ? "常勤" : isPartTime ? "定期非常勤" : "不明";
      const targetName = `${typeLabel}${targetYear}年度`;

      const oldSheet = activeSs.getSheetByName(targetName);
      if (oldSheet) oldSheet.setName(`${targetName}_旧_${Date.now()}`);

      const newSheet = sourceSheet.copyTo(activeSs);
      newSheet.setName(targetName);
      newSheet.showSheet();

      if (oldSheet) activeSs.deleteSheet(oldSheet);

      // 常勤・定期非常勤 共通のクリーンアップ処理
      this.cleanupImportedSheet_(newSheet, targetYear);

      // 勤務備考から「週労働」および「当初シフト(期間)〜合計」を自動計算して展開
      if ((isFullTime || isPartTime) && typeof generateMaster_Core === 'function') {
        generateMaster_Core(targetYear, typeLabel);
      }

      successCount++;
    }

    activeSs.toast(`${successCount}件のシートを転記し、シフト展開を完了しました！`, "完了", 5);
    return true;
  },

  /**
   * 3. 共通データ整形（退職者・対応不要行の除外、休憩あり列の同期、仮作業列がある場合の整理）
   */
  cleanupImportedSheet_: function(sheet, targetYear) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;

    const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    let headers = data[0].map(h => String(h).trim());

    const retireIdx = headers.indexOf("退職日");
    const notNeededIdx = headers.findIndex(h => h.includes("対応不要"));

    // 調整中に退職日が入った行や「対応不要」チェックが付いた行を下から除外
    for (let i = data.length - 1; i > 0; i--) {
      const retirementDate = retireIdx > -1 ? String(data[i][retireIdx] || "").trim() : "";
      const isNotNeeded = notNeededIdx > -1 ? data[i][notNeededIdx] : false;
      const isSkip = (isNotNeeded === true || String(isNotNeeded).toUpperCase() === "TRUE");

      if (retirementDate !== "" || isSkip) {
        sheet.deleteRow(i + 1);
      }
    }

    // 万が一、調整用の仮列（保留・対応不要・記入例・ルール・対応状況・内容修正）を足していた場合のみ削除し、提案シフトがあれば勤務備考に戻す
    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const hasRemarksCol = headers.includes("勤務備考");
    for (let c = headers.length - 1; c >= 0; c--) {
      const h = headers[c];
      if (h.includes("保留") || h.includes("対応不要") || h.includes("記入例") || h.includes("ルール") || h.includes("内容修正") || h.includes("対応状況")) {
        sheet.deleteColumn(c + 1);
      } else if (!hasRemarksCol && h.includes("提案シフト")) {
        sheet.getRange(1, c + 1).setValue("勤務備考");
      }
    }

    // 前年度限定列（例：「※2026のみ※備考欄」が2027年度シートに残っている場合）の列見出しは残すか不要なら空にする（列構造保護のため中身のみクリア）
    const currentLastRow = sheet.getLastRow();
    const currentLastCol = sheet.getLastColumn();
    if (currentLastRow < 2) return;

    const updatedHeaders = sheet.getRange(1, 1, 1, currentLastCol).getValues()[0].map(h => String(h).trim());
    const remarksIdx = updatedHeaders.indexOf("勤務備考");
    const breakIdx = updatedHeaders.findIndex(h => h.includes("勤務備考") && h.includes("休憩あり"));

    // 番号の再採番 ＆ 勤務備考（休憩あり）の最終同期
    const numRows = currentLastRow - 1;
    if (updatedHeaders[0] === "" || updatedHeaders[0] === "番号" || /^no\.?$/i.test(updatedHeaders[0])) {
      const nums = Array.from({ length: numRows }, (_, idx) => [idx + 1]);
      sheet.getRange(2, 1, numRows, 1).setValues(nums);
    }

    if (remarksIdx > -1 && breakIdx > -1 && typeof generateTextWithBreak === 'function') {
      const remarksVals = sheet.getRange(2, remarksIdx + 1, numRows, 1).getValues();
      const breakVals = remarksVals.map(r => [generateTextWithBreak(String(r[0] || ""))]);
      sheet.getRange(2, breakIdx + 1, numRows, 1).setValues(breakVals);
    }

    sheet.getRange(2, 1, numRows, sheet.getMaxColumns()).setBackground(null);
  }
};