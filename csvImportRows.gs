function getExpenseIncludeFlag_(spreadsheet) {
  const flag = String(loadSheetSetting(spreadsheet).settingContents.EXPENSE_INCLUDE_FLAG ?? "").trim();
  if (flag !== "0" && flag !== "1") {
    throw new Error("設定シートの EXPENSE_INCLUDE_FLAG に 0 または 1 を指定してください。");
  }
  return flag;
}

function getSelectedMonth_(spreadsheet) {
  const ledger = spreadsheet.getSheetByName(SHEET_THOUBOKANRI);
  const { yearCell, monthCell } = CELL_POSITIONS[SHEET_THOUBOKANRI];
  const year = ledger.getRange(yearCell).getValue();
  const month = ledger.getRange(monthCell).getValue();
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
