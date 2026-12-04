// 定期実行は前月、ボタン等から true を渡す場合は帳簿管理の選択月を追記する。
function outputCsv(imButtonPressed) {
  const isButtonPressed = imButtonPressed === true;
  const flag = { hasWarnOrError: false };
  outputLog("INFO", "outputCsv処理を開始します", isButtonPressed, flag);

  try {
    const spreadsheet = getSpreadsheet();
    const rows = extractTargetLine(getFileId(isButtonPressed), isButtonPressed);
    if (!rows.length) {
      outputLog("INFO", "明細一覧に出力する対象明細がありません。", isButtonPressed, flag);
      return;
    }

    const timezone = spreadsheet.getSpreadsheetTimeZone();
    const targetMonth = normalizeMonthKey_(rows[0][0].slice(0, 7), timezone);
    const sheet = spreadsheet.getSheetByName("明細一覧");
    if (!sheet) throw new Error("「明細一覧」シートが見つかりません。");

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    let alreadyImported;
    try {
      const lastRow = sheet.getLastRow();
      const dates = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
      alreadyImported = dates.some(([date]) => {
        const month = typeof date === "string"
          ? date.trim().match(/^\d{4}[/-]\d{1,2}(?=[/-]\d{1,2}(?:[ T]|$))/)?.[0]
          : date;
        return normalizeMonthKey_(month, timezone, true) === targetMonth;
      });

      if (!alreadyImported) {
        const startRow = lastRow + 1;
        const endRow = startRow + rows.length - 1;
        const maxRows = sheet.getMaxRows();
        if (endRow > maxRows) sheet.insertRowsAfter(maxRows, endRow - maxRows);
        const range = sheet.getRange(startRow, 1, rows.length, rows[0].length);
        range.setHorizontalAlignment("left");
        // CSVの文字列を数式として評価させない。
        range.setValues(rows.map(row => row.map(value => value.startsWith("=") ? "'" + value : value)));
        SpreadsheetApp.flush();
      }
    } finally {
      lock.releaseLock();
    }

    if (alreadyImported) {
      const message = `対象月（${targetMonth}）の明細はすでに明細一覧に記載されています。`;
      outputLog("WARN", message, isButtonPressed, flag);
      if (isButtonPressed) SpreadsheetApp.getUi().alert(message);
      return;
    }

    outputLog("INFO", `明細一覧への出力が完了しました（${targetMonth}、${rows.length}件）。`, isButtonPressed, flag);
  } catch (error) {
    outputLog("ERROR", "明細一覧への出力処理でエラーが発生しました: " + error.stack, isButtonPressed, flag);
    throw error;
  }
}
