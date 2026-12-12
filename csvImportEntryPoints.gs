// シート上の旧ボタンからも同じ処理を呼べるようにする。
function onOpen() {
  SpreadsheetApp.getUi().createMenu("家計簿")
    .addItem("選択月のCSVを取り込む", "onButtonClick")
    .addToUi();
}

function onButtonClick() {
  const month = getSelectedMonth_(getSpreadsheet());
  const result = Browser.msgBox("確認", month + " の明細をCSVの内容で更新しますか？", Browser.Buttons.YES_NO);
  if (result === "yes") outputCsv(true, true, month);
}
