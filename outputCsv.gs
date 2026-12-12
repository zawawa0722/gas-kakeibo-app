// トリガーは前月を追記し、ボタンは確認後に選択月を更新する。
function outputCsv(imButtonPressed, replaceExisting, confirmedMonth) {
  const manual = imButtonPressed === true;
  const replace = manual && replaceExisting === true;
  const lock = LockService.getScriptLock();
  try {
    const spreadsheet = getSpreadsheet();
    const timezone = spreadsheet.getSpreadsheetTimeZone();
    const prior = getPreviousMonth_(timezone);
    const monthKey = manual ? getSelectedMonth_(spreadsheet)
      : normalizeMonthKey_(prior.year + "-" + prior.month, timezone);
    if (manual && confirmedMonth && confirmedMonth !== monthKey) {
      throw new Error("確認中に対象年月が変更されました。再度選択してください。");
    }
    const file = findOneBankCsv_(Number(monthKey.slice(0, 4)));
    if (!file) throw new Error("指定されたCSVファイルが見つかりません。");
    const includeFlag = getExpenseIncludeFlag_(spreadsheet);
    const { hasMonth, rows } = readOneBankMonth_(file, monthKey, includeFlag);
    const sheet = spreadsheet.getSheetByName("明細一覧");
    if (!sheet) throw new Error("「明細一覧」シートが見つかりません。");

    let message;
    lock.waitLock(30000);
    try {
      const width = 8;
      const lastRow = sheet.getLastRow();
      const existing = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, width).getValues() : [];
      const target = existing.flatMap((row, index) =>
        detailTimestamp_(row[0], timezone).slice(0, 7) === monthKey ? [{ row, index: index + 2 }] : []);
      if (!hasMonth) {
        message = monthKey + " のCSV明細が見つかりません。既存明細を確認してください。";
      } else if (target.length && !replace) {
        message = monthKey + " の明細は登録済みです。";
      } else {
        const updated = replace ? preserveDetailMemos_(target.map(entry => entry.row), rows, timezone) : rows;
        const safe = updated.map(row => row.map(value =>
          typeof value === "string" && value.startsWith("=") ? "'" + value : value));
        const properties = PropertiesService.getScriptProperties();
        const completionKey = csvImportCompletionKey_(spreadsheet, monthKey);
        properties.deleteProperty(completionKey);
        replaceMonthRows_(sheet, target, safe, width, lastRow);
        properties.setProperty(completionKey, JSON.stringify({ includeFlag, rowCount: safe.length }));
        message = monthKey + " の明細一覧を反映しました（" + safe.length + "件）。";
      }
    } finally {
      lock.releaseLock();
    }
    outputLog("INFO", message, manual);
    if (manual) SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    outputLog("ERROR", "明細一覧への出力処理でエラーが発生しました: " + error.stack, manual);
    throw error;
  }
}

function preserveDetailMemos_(previous, incoming, timezone) {
  const keyFor = row => JSON.stringify([
    detailTimestamp_(row[0], timezone), row[1], row[2], String(row[4]), row[7]
  ]);
  const oldByKey = new Map();
  for (const row of previous) {
    const key = keyFor(row);
    if (!oldByKey.has(key)) oldByKey.set(key, []);
    oldByKey.get(key).push(row);
  }
  const counts = new Map();
  for (const row of incoming) {
    const key = keyFor(row);
    counts.set(key, (counts.get(key) || 0) + 1);
  }
  return incoming.map(row => {
    if (row[3]) return row;
    const key = keyFor(row);
    const old = oldByKey.get(key) || [];
    if (!old.some(entry => entry[3])) return row;
    if (old.length !== 1 || counts.get(key) !== 1) {
      throw new Error("同じ日時・内容・操作者・金額・支払い手段の明細があり、メモを引き継げません。");
    }
    const result = row.slice();
    result[3] = old[0][3];
    return result;
  });
}

// 対象行の位置を再利用し、余った行だけを追記する。行の削除は行わない。
function replaceMonthRows_(sheet, existing, rows, width, lastRow, dateFormat) {
  const writes = [];
  for (let i = 0; i < existing.length; i++) {
    const { index, row } = existing[i];
    const last = writes[writes.length - 1];
    const batch = last && last.start + last.before.length === index
      ? last : { start: index, before: [], after: [] };
    if (batch !== last) writes.push(batch);
    batch.before.push(row);
    batch.after.push(rows[i] || Array(width).fill(""));
  }
  if (rows.length > existing.length) {
    const after = rows.slice(existing.length);
    writes.push({ start: lastRow + 1, after, before: after.map(() => Array(width).fill("")) });
  }
  const needed = lastRow + Math.max(0, rows.length - existing.length) - sheet.getMaxRows();
  if (needed > 0) sheet.insertRowsAfter(sheet.getMaxRows(), needed);
  const started = [];
  try {
    for (const batch of writes) {
      const { start, after } = batch;
      if (dateFormat && start > lastRow) sheet.getRange(start, 1, after.length, 1).setNumberFormat(dateFormat);
      started.push(batch);
      sheet.getRange(start, 1, after.length, width).setValues(after);
    }
    SpreadsheetApp.flush();
  } catch (error) {
    try {
      for (const { start, before } of started.reverse()) {
        const safe = before.map(row => row.map(value =>
          typeof value === "string" && value.startsWith("=") ? "'" + value : value));
        sheet.getRange(start, 1, before.length, width).setValues(safe);
      }
      SpreadsheetApp.flush();
    } catch (rollbackError) {
      throw new Error("更新と復元に失敗しました: " + error.message + " / " + rollbackError.message);
    }
    throw error;
  }
}
