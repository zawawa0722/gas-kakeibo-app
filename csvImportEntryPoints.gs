// 帳簿管理で選択した月のCSV明細を取り込む
function onButtonClick() {
  // 実行前に確認メッセージを表示
  let result = Browser.msgBox("確認", "選択した月の明細一覧をCSVの内容で更新しますか？", Browser.Buttons.YES_NO);

  // YESボタンが押された場合のみスクリプトを実行
  if (result == "yes") {
    outputCsv(true, true);
  } else {
    // NOボタンが押された場合は実行しない
    Logger.log("家計簿出力処理は実行されませんでした");
  }
}
