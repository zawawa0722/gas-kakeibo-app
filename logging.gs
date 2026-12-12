/**
 * ログ出力用（成功・失敗どちらもここを使う）
 * ボタンクリック時の INFO ログはスキップ
 */
function outputLog(level, message, imButtonPressed) {
  try {
    // ボタンクリック時の INFO は記録しない
    if (imButtonPressed && level === "INFO") {
      return;
    }

    let ss = getSpreadsheet();
    let logSheet = ss.getSheetByName(SHEET_LOG);
    if (!logSheet) {
      logSheet = ss.insertSheet();
      logSheet.setName(SHEET_LOG);
      logSheet.appendRow(["日時", "エラーレベル", "メッセージ"]);
    }

    let now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy/MM/dd HH:mm:ss");
    // let runType = imButtonPressed ? "ボタンクリック" : "トリガー";

    logSheet.appendRow([now, level, message]);

  } catch (e) {
    Logger.log("outputLog failed: " + e);
  }
}
