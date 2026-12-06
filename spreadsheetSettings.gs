// スプレッドシート取得
function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// 設定シートのA・B列から設定値を取得
function loadSheetSetting(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(SHEET_SETTING);
  const settingContents = {};
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (const [key, value] of values) {
      if (key) settingContents[key] = value;
    }
  }
  return { settingContents };
}
