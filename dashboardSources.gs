// 同じ実行内で年次表を再利用する。画面の表示月・ランキング・ページには依存しない。
function dashboardYear_(book, cache) {
  if (!cache.has("year")) {
    const year = Number(book.getSheetByName(SHEET_THOUBOKANRI).getRange(DASHBOARD.inputYear).getValue());
    if (!Number.isInteger(year) || year < 1000 || year > 9999) throw new Error("帳簿管理の入力年度を確認してください。");
    cache.set("year", year);
  }
  return cache.get("year");
}

function dashboardTable_(book, cache, name, first, last) {
  if (!cache.has(name)) {
    const sheet = book.getSheetByName(name);
    if (!sheet) throw new Error(name + "シートが見つかりません。");
    const values = sheet.getRange(first, 1, last - first + 1, 13).getValues();
    cache.set(name, row => values[row - first]);
  }
  return cache.get(name);
}

function dashboardAmount_(value, context) {
  if (!Number.isFinite(value)) throw new Error(context + "の金額を確認してください。");
  return value;
}

// 店舗別表示は6件ずつなので、分類済みの全明細を一度だけ読む。
function onlineBreakdown_(book, key, timezone, cache) {
  if (!cache.has(SHEET_ONLINE)) {
    const sheet = book.getSheetByName(SHEET_ONLINE);
    const { month, amount, store, names } = DASHBOARD.online;
    const count = Math.max(1, sheet.getLastRow());
    const stores = sheet.getRange(2, names, Math.max(1, count - 1), 1).getValues()
      .flat().filter(Boolean).map(name => String(name).trim());
    if (!stores.length || stores.some(name => !name || name.startsWith("#")) ||
        new Set(stores).size !== stores.length) throw new Error("オンライン明細の購入先一覧を確認してください。");
    const months = new Map();
    const entries = sheet.getRange(1, month, count, store - month + 1).getValues();
    for (const row of entries) {
      if (row[0] === "") continue;
      const date = normalizeMonthKey_(row[0], timezone);
      if (!months.has(date)) months.set(date, []);
      months.get(date).push([String(row[store - month]).trim(), row[amount - month]]);
    }
    cache.set(SHEET_ONLINE, { stores, months });
  }
  const { stores, months } = cache.get(SHEET_ONLINE);
  const totals = new Map(stores.map(store => [store, 0]));
  for (const [store, amount] of months.get(key) || []) {
    if (!totals.has(store)) throw new Error(key + " のオンライン明細に未分類の購入先があります。");
    totals.set(store, totals.get(store) + dashboardAmount_(amount, key + " " + store));
  }
  return totals;
}

// 月次実績がまだ無い月でも読めるよう、確定済み月だけを表示する帳簿管理の値は使わない。
function readDashboardMonth_(book, key, timezone, cache = new Map(), withStores = true) {
  const year = dashboardYear_(book, cache);
  const col = Number(key.slice(5));
  if (key !== normalizeMonthKey_(year + "-" + col, timezone)) {
    throw new Error(key + " は帳簿管理の入力年度と一致しません。");
  }
  const { income, expense } = DASHBOARD;
  const costs = dashboardTable_(book, cache, SHEET_SISYUTUKANRI, expense.total, expense.month);
  if (normalizeMonthKey_(costs(expense.month)[col], timezone) !== key) {
    throw new Error(key + " の支出管理の対象月が一致しません。");
  }
  if (costs(expense.total)[col] === "") return null;
  if (!cache.has("incomeYear")) {
    cache.set("incomeYear", Number(book.getSheetByName(SHEET_SYUNYUKANRI).getRange(income.year).getValue()));
  }
  const pay = dashboardTable_(book, cache, SHEET_SYUNYUKANRI, income.provisional[0], income.total);
  if (cache.get("incomeYear") !== year) {
    throw new Error("収入管理と帳簿管理の年度が一致しません。");
  }
  if (!cache.has("設定")) cache.set("設定", loadSheetSetting(book).settingContents);
  const settings = cache.get("設定");
  const users = [settings.USER_A_NAME, settings.USER_B_NAME];
  if (users.some(name => typeof name !== "string" || !name.trim()) || users[0] === users[1]) {
    throw new Error("設定シートのユーザー名を確認してください。");
  }
  const inputs = income.actual.map((row, index) => {
    const name = users[index];
    if (pay(row)[0] !== name + "実入金額" || pay(income.provisional[index])[0] !== name + "仮入金額") {
      throw new Error("収入管理の入金欄と利用者名を確認してください。");
    }
    const provisional = pay(income.provisional[index])[col];
    return [index === 0 ? "USER_A" : "USER_B",
      provisional === "" ? "" : dashboardAmount_(provisional, key + " 仮入金"),
      dashboardAmount_(pay(row)[col], key + " 実入金")];
  });
  const salary = inputs.reduce((sum, entry) => sum + entry[2], 0);
  const incomeTotal = dashboardAmount_(pay(income.total)[col], key + " 収入総額");
  const expenseTotal = dashboardAmount_(costs(expense.total)[col], key + " 支出総額");
  const earnings = new Map([["給与", salary]]);
  const spending = new Map();
  const temporary = new Map();
  function add(target, row) {
    const label = String(row[0]).trim();
    if (!label || label.startsWith("#") || target.has(label)) throw new Error(key + " の項目名を確認してください。");
    target.set(label, dashboardAmount_(row[col], key + " " + label));
  }
  for (const row of income.other) if (pay(row)[col] !== "") add(earnings, pay(row));
  for (const row of expense.fixed) add(spending, costs(row));
  for (let row = expense.variableStart; row <= expense.variableEnd; row++) add(spending, costs(row));
  for (const row of expense.temporary) add(temporary, costs(row));
  const total = map => Array.from(map.values()).reduce((sum, value) => sum + value, 0);
  if (total(earnings) !== incomeTotal || total(spending) !== expenseTotal ||
      costs(expense.online)[0] !== "オンライン") throw new Error(key + " の内訳と合計が一致しません。");

  const rows = [];
  for (const [label, value] of earnings) rows.push(["収入", label, "", value]);
  for (const [label, value] of spending) {
    if (label !== "オンライン" || !withStores) rows.push(["支出", label, "", value]);
  }
  for (const [label, value] of temporary) rows.push(["内訳", label, "", value]);
  if (withStores) {
    const stores = onlineBreakdown_(book, key, timezone, cache);
    if (total(stores) !== spending.get("オンライン")) throw new Error(key + " の購入先別合計が一致しません。");
    for (const [store, value] of stores) rows.push(["支出", "オンライン", store, value]);
  }
  return { inputs, rows, incomeTotal, expenseTotal, users };
}
