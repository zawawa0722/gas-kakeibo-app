function migrateMonthlyActuals() {
  let monthKey;
  let result;
  try {
    const spreadsheet = getSpreadsheet();
    const timezone = spreadsheet.getSpreadsheetTimeZone();
    const { year, month } = getPreviousMonth_(timezone);
    monthKey = year + "-" + String(month).padStart(2, "0");
    result = transferMonthlyActuals_(spreadsheet, timezone, monthKey);
  } catch (error) {
    try {
      sendMonthlyMigrationFailure_(monthKey, error);
    } catch (notificationError) {
      console.error("月次転記の失敗通知を送信できませんでした。", notificationError);
    }
    throw error;
  }

  try {
    sendMonthlyMigrationSuccess_(result);
  } catch (error) {
    throw new Error(monthKey + " の月次転記は完了しましたが、結果メールを送信できませんでした。 " + error.message);
  }
  return result;
}

// 帳簿管理のA16・B16で指定した月の月次実績を作り直す。
function rebuildMonthlyActuals() {
  const spreadsheet = getSpreadsheet();
  const monthKey = getSelectedMonth_(spreadsheet);
  const result = transferMonthlyActuals_(spreadsheet, spreadsheet.getSpreadsheetTimeZone(), monthKey, true);
  console.log(monthKey + " の月次実績を更新しました（" + result.monthlyActualRows + "行）。");
  return result;
}

function isTemporaryExpense_(category, settings) {
  const label = String(category).trim();
  const suffix = String(settings.TEMPORARY_EXPENSE_MEMO || "一時負担");
  return label.endsWith("一時負担") ||
    [settings.USER_A_NAME, settings.USER_B_NAME].some(name => name && label === name + suffix);
}

function transferMonthlyActuals_(spreadsheet, timezone, monthKey, rebuildActuals = false) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    assertCsvImportComplete_(spreadsheet, timezone, monthKey);
    const sources = readMonthlyMigrationSources_(spreadsheet, timezone);
    if (!sources.every(source => source.months.has(monthKey))) {
      throw new Error(monthKey + " の年月見出しが転記元の4シートに揃っていません。");
    }
    const [ledger, income, expenses, online] = sources;
    const settings = loadSheetSetting(spreadsheet).settingContents;
    const users = [
      ["USER_A", settings.USER_A_NAME],
      ["USER_B", settings.USER_B_NAME]
    ];
    if (users.some(([, name]) => typeof name !== "string" || !name.trim()) ||
        users[0][1] === users[1][1]) {
      throw new Error("設定シートのユーザー名を確認してください。");
    }

    const inputRows = [];
    const actualRows = [];
    const date = Utilities.parseDate(monthKey + "-01", timezone, "yyyy-MM-dd");
    for (const [userId, name] of rebuildActuals ? [] : users) {
      const provisional = ledger.amount(name + "仮入金額", monthKey);
      const actual = ledger.amount(name + "実入金額", monthKey);
      if (provisional !== "" || actual !== "") {
        inputRows.push([date, userId, provisional, actual]);
      }
    }

    let incomeSum = 0;
    let expenseSum = 0;
    let onlineSum = 0;
    for (const category of income.labels.filter(label => label !== "収入総額")) {
      const amount = income.amount(category, monthKey);
      if (amount === "") continue;
      actualRows.push([date, "収入", category, "", amount]);
      incomeSum += amount;
    }
    for (const category of expenses.labels.filter(label => !["オンライン", "支出総額"].includes(label))) {
      const amount = expenses.amount(category, monthKey);
      if (amount === "") continue;
      const temporary = isTemporaryExpense_(category, settings);
      actualRows.push([date, temporary ? "内訳" : "支出", category, "", amount]);
      if (!temporary) expenseSum += amount;
    }
    for (const store of online.labels) {
      const amount = online.amount(store, monthKey);
      if (amount === "") continue;
      actualRows.push([date, "支出", "オンライン", store, amount]);
      onlineSum += amount;
    }
    if (incomeSum !== (income.amount("収入総額", monthKey) || 0) ||
        onlineSum !== (expenses.amount("オンライン", monthKey) || 0) ||
        expenseSum + onlineSum !== (expenses.amount("支出総額", monthKey) || 0)) {
      throw new Error(monthKey + " の内訳と合計が一致しません。");
    }

    const actualHeaders = ["対象月", "区分", "カテゴリ", "内訳", "金額"];
    if (rebuildActuals) {
      const archive = readMigrationDestination_(spreadsheet, "月次実績", actualHeaders);
      const existing = archive.values.slice(1).flatMap((row, index) =>
        normalizeMonthKey_(row[0], timezone, true) === monthKey ? [{ index: index + 2, row }] : []);
      replaceMonthRows_(archive.sheet, existing, actualRows, actualHeaders.length, archive.lastRow, "yyyy/mm");
      return { targetMonth: monthKey, monthlyInputRows: 0, monthlyActualRows: actualRows.length };
    }

    const input = planMigrationAppend_(spreadsheet, "月次入力",
      ["対象月", "ユーザーID", "仮入金額", "実入金額"], 2, inputRows, timezone, monthKey);
    const actuals = planMigrationAppend_(spreadsheet, "月次実績",
      actualHeaders, 4, actualRows, timezone, monthKey);
    appendMigrationRows_(input);
    appendMigrationRows_(actuals);
    SpreadsheetApp.flush();
    return {
      targetMonth: monthKey,
      monthlyInputRows: input.rows.length,
      monthlyActualRows: actuals.rows.length
    };
  } finally {
    lock.releaseLock();
  }
}

function readMonthlyMigrationSources_(spreadsheet, timezone) {
  return [
    readMigrationSource_(spreadsheet, SHEET_THOUBOKANRI, 7, timezone),
    readMigrationSource_(spreadsheet, SHEET_SYUNYUKANRI, 10, timezone),
    readMigrationSource_(spreadsheet, SHEET_SISYUTUKANRI, 28, timezone),
    readMigrationSource_(spreadsheet, SHEET_ONLINE, 9, timezone)
  ];
}

function readMigrationSource_(spreadsheet, name, lastRow, timezone) {
  const sheet = spreadsheet.getSheetByName(name);
  if (!sheet) throw new Error(name + "シートが見つかりません。");
  const range = sheet.getRange(3, 1, lastRow - 2, sheet.getLastColumn());
  const values = range.getValues();
  const months = new Map();
  const duplicates = new Set();
  values[0].slice(1).forEach((value, index) => {
    const key = normalizeMonthKey_(value, timezone, true);
    if (!key) return;
    if (months.has(key)) duplicates.add(key);
    months.set(key, index + 1);
  });
  duplicates.forEach(key => months.delete(key));

  const rows = new Map();
  values.slice(1).forEach(row => {
    const label = String(row[0]).trim();
    if (!label || rows.has(label)) throw new Error(name + "の項目名を確認してください。");
    rows.set(label, row);
  });
  return {
    labels: Array.from(rows.keys()),
    months,
    amount(label, month) {
      if (!months.has(month) || !rows.has(label)) {
        throw new Error(name + "の年月または項目が見つかりません。 " + month + " " + label);
      }
      const value = rows.get(label)[months.get(month)];
      if (value !== "" && !Number.isFinite(value)) {
        throw new Error(name + "の金額を確認してください。 " + month + " " + label);
      }
      return value;
    }
  };
}

function readMigrationDestination_(spreadsheet, name, headers) {
  const sheet = spreadsheet.getSheetByName(name);
  if (!sheet) throw new Error(name + "シートが見つかりません。");
  const lastRow = sheet.getLastRow();
  const values = sheet.getRange(1, 1, Math.max(lastRow, 1), headers.length).getValues();
  if (headers.some((header, index) => values[0][index] !== header)) {
    throw new Error(name + "の見出しを確認してください。");
  }
  return { sheet, lastRow, values };
}

function planMigrationAppend_(spreadsheet, name, headers, keyColumns, candidates, timezone, targetMonth) {
  const { sheet, lastRow, values } = readMigrationDestination_(spreadsheet, name, headers);
  const keyFor = row => JSON.stringify([
    normalizeMonthKey_(row[0], timezone), ...row.slice(1, keyColumns)
  ]);
  const existing = new Map();
  values.slice(1).forEach(row => {
    if (row.every(value => value === "")) return;
    const month = normalizeMonthKey_(row[0], timezone);
    if (month !== targetMonth) return;
    const key = keyFor(row);
    if (existing.has(key)) throw new Error(name + "に " + targetMonth + " の重複行があります。 " + key);
    existing.set(key, row);
  });

  const rows = candidates.filter(row => {
    const key = keyFor(row);
    const prior = existing.get(key);
    if (!prior) return true;
    if (row.slice(keyColumns).some((value, index) => value !== prior[keyColumns + index])) {
      throw new Error(name + "の既存行と転記元の金額が異なります。 " + key);
    }
    return false;
  });
  return { sheet: sheet, startRow: lastRow + 1, rows: rows, width: headers.length };
}

function appendMigrationRows_(plan) {
  if (!plan.rows.length) return;
  const needed = plan.startRow + plan.rows.length - 1 - plan.sheet.getMaxRows();
  if (needed > 0) plan.sheet.insertRowsAfter(plan.sheet.getMaxRows(), needed);
  plan.sheet.getRange(plan.startRow, 1, plan.rows.length, 1).setNumberFormat("yyyy/mm");
  plan.sheet.getRange(plan.startRow, 1, plan.rows.length, plan.width).setValues(plan.rows);
}
