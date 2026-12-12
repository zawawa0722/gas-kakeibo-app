// CSVファイル配置依頼
function sendEmailRequestCsvStorage() {
  // メールを送信
  GmailApp.sendEmail(EMAIL_PRIMARY, SUBJECT_REQUEST_CSV_STORAGE, BODY_REQUEST_CSV_STORAGE);
}

// バックアップリクエスト
function sendEmailRequestBuckup() {
  // メールを送信
  GmailApp.sendEmail(EMAIL_PRIMARY, SUBJECT_REQUEST_BUCKUP, BODY_REQUEST_BUCKUP);
}

// 振込依頼通知
function sendFamilyTransferRequest() {

  let message;
  try {
    message = createMessage(getSpreadsheet());
  } catch (error) {
    outputLog("ERROR", "月次LINE通知の本文を作成できませんでした。: " + error.message, false);
    throw error;
  }

  let options = {
    "method": "post",
    "headers": {
      "Authorization": "Bearer " + ACCESS_TOKEN,
      "Content-Type": "application/json"
    },
    "payload": JSON.stringify({
      "messages": [{
        "type": "text",
        "text": message
      }]
    })
  };

  UrlFetchApp.fetch("https://api.line.me/v2/bot/message/broadcast", options);
}

// 送信先とAIには、月次転記と同じ集計を用いる。店舗の内訳はオンラインにまとめる。
function createMessage(spreadsheet = getSpreadsheet()) {
  const timezone = spreadsheet.getSpreadsheetTimeZone();
  const { year, month } = getPreviousMonth_(timezone);
  const targetMonth = normalizeMonthKey_(year + "-" + month, timezone);
  const data = readDashboardMonth_(spreadsheet, targetMonth, timezone, new Map(), false);
  if (!data) throw new Error(targetMonth + " の支出管理が未取込です。");
  const { incomeTotal, expenseTotal, inputs, rows } = data;
  const [[, , amountA], [, , amountB]] = inputs;
  const [USER_A_NAME, USER_B_NAME] = data.users;
  const yen = value => Math.trunc(value).toLocaleString() + "円";
  const balance = [
    "収入総額: " + yen(incomeTotal),
    "支出総額: " + yen(expenseTotal),
    "収支結果: " + yen(incomeTotal - expenseTotal)
  ].join("\n");
  const breakdown = kind => rows
    .filter(([type, , , amount]) => type === kind && (type !== "内訳" || amount !== 0))
    .map(([, label, , amount]) => label + "：" + yen(amount)).join("\n");
  const spending = breakdown("支出");
  const temporary = breakdown("内訳");
  let feedback = "AI分析コメントは取得できませんでした。";
  try {
    feedback = analyzeHouseholdBudget(balance, spending) || feedback;
  } catch (error) {
    outputLog("ERROR", targetMonth + " のAI分析コメントを取得できませんでした。: " + error.message, false);
  }

  return [
    `以下が${month}月の結果です。\nお疲れ様でした!`,
    balance,
    spending && ("【支出内訳】\n" + spending),
    temporary && ("【うち一時負担】\n" + temporary),
    feedback,
    `★今月の振込金額\n${USER_A_NAME}：${amountA.toLocaleString()}円\n${USER_B_NAME}：${amountB.toLocaleString()}円`
  ].filter(Boolean).join("\n\n");
}

function sendMonthlyMigrationFailure_(monthKey, error) {
  GmailApp.sendEmail(EMAIL_PRIMARY, "【家計簿】月次転記に失敗",
    "対象月: " + (monthKey || "取得できませんでした") + "\n原因: " + error.message);
}

function sendMonthlyMigrationSuccess_(result) {
  GmailApp.sendEmail(EMAIL_PRIMARY, "【家計簿】月次転記が完了",
    ["対象月: " + result.targetMonth,
      "月次入力: " + result.monthlyInputRows + "行追加",
      "月次実績: " + result.monthlyActualRows + "行追加"].join("\n"));
}
