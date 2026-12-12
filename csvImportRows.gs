function getExpenseIncludeFlag_(spreadsheet) {
  const flag = String(loadSheetSetting(spreadsheet).settingContents.EXPENSE_INCLUDE_FLAG ?? "").trim();
  if (flag !== "0" && flag !== "1") {
    throw new Error("設定シートの EXPENSE_INCLUDE_FLAG に 0 または 1 を指定してください。");
  }
  return flag;
}

function getSelectedMonth_(spreadsheet) {
  const ledger = spreadsheet.getSheetByName(SHEET_THOUBOKANRI);
  if (!ledger) throw new Error("帳簿管理シートが見つかりません。");
  const year = ledger.getRange(DASHBOARD.selectedYear).getValue();
  const month = ledger.getRange(DASHBOARD.selectedMonth).getValue();
  return normalizeMonthKey_(year + "-" + month, spreadsheet.getSpreadsheetTimeZone());
}

function readOneBankMonth_(file, monthKey, includeFlag) {
  const csv = file.getBlob().getDataAsString().replace(/^\uFEFF/, "");
  const rows = [];
  let hasMonth = false;
  for (const values of Utilities.parseCsv(csv)) {
    const row = values.map(value => value.trim());
    if (detailTimestamp_(row[0], "").slice(0, 7) !== monthKey) continue;
    if (row.length !== 8 || !["0", "1"].includes(row[COL_VALID])) {
      throw new Error(monthKey + " のCSVに列数または支出対象フラグが不正な行があります。");
    }
    hasMonth = true;
    if (row[COL_VALID] === includeFlag) rows.push(row);
  }
  return { hasMonth, rows };
}

function detailTimestamp_(value, timezone) {
  if (value instanceof Date) return Utilities.formatDate(value, timezone, "yyyy-MM-dd HH:mm:ss");
  const match = String(value ?? "").trim().match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (!match) return "";
  const [, year, month, day, hour = "0", minute = "00", second = "00"] = match;
  const pad = n => n.padStart(2, "0");
  return year + "-" + pad(month) + "-" + pad(day) + " " + pad(hour) + ":" + minute + ":" + second;
}

function csvImportCompletionKey_(spreadsheet, monthKey) {
  return "CSV_IMPORT_COMPLETE:" + spreadsheet.getId() + ":" + monthKey;
}

// 月次転記と同じロック内で、取り込み完了時の件数と現在の明細を照合する。
function assertCsvImportComplete_(spreadsheet, timezone, monthKey) {
  const properties = PropertiesService.getScriptProperties();
  const stored = properties.getProperty(csvImportCompletionKey_(spreadsheet, monthKey));
  const retry = monthKey + " のCSVを家計簿メニューから取り込んでください。";
  if (!stored) throw new Error(monthKey + " のCSV取り込み完了記録がありません。" + retry);
  const { includeFlag, rowCount } = JSON.parse(stored) || {};
  if (includeFlag !== getExpenseIncludeFlag_(spreadsheet)) {
    throw new Error("CSV取り込み時と現在の支出対象フラグが一致しません。" + retry);
  }
  const sheet = spreadsheet.getSheetByName("明細一覧");
  if (!sheet) throw new Error("「明細一覧」シートが見つかりません。");
  const lastRow = sheet.getLastRow();
  const dates = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
  const actualCount = dates.filter(([date]) =>
    detailTimestamp_(date, timezone).slice(0, 7) === monthKey).length;
  if (rowCount !== actualCount) {
    throw new Error(monthKey + " の明細件数がCSV取り込み完了時と一致しません。" + retry);
  }
}
