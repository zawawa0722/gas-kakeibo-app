// node tests/dashboard.cjs — Apps Scriptサービスへのアクセスなし
const fs = require("node:fs");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const timezone = "Asia/Tokyo";
const key = "2026-11";
const monthDate = new Date("2026-11-01T00:00:00Z");
const grid = (height, width = 13) => Array.from({length: height}, () => Array(width).fill(""));

function sample() {
  const ledger = grid(109), pay = grid(65), costs = grid(92), online = grid(9,31);
  ledger[108][0] = pay[0][5] = 2026;
  ledger[0][7] = 2026;
  ledger[0][9] = 11;
  ledger[8][11] = 320;
  ledger[9][11] = 70;
  costs[90][11] = "2026/11";
  costs[21][11] = 70;
  for (let i=23; i<48; i++) {
    costs[i][0] = "費目" + i;
    costs[i][11] = 0;
  }
  costs[22][11] = 20;
  costs[23][11] = 20;
  costs[27][11] = 50;
  costs[36][0] = "オンライン";
  costs[36][11] = 50;
  costs[46][0] = "A一時負担";
  costs[46][11] = 10;
  costs[47][0] = "B一時負担";
  for (const [i, name] of ["A","B"].entries()) {
    pay[29+i][0] = name + "仮入金額";
    pay[29+i][11] = i ? 100 : 210;
    pay[33+i][0] = name + "実入金額";
    pay[33+i][11] = i ? 100 : 200;
  }
  pay[38][0] = "給付金";
  pay[38][11] = 20;
  pay[64][11] = 320;
  for (let i=1; i<=7; i++) online[i][30] = "購入先" + i;
  online[0][15] = "2026/11";
  online[0][20] = 50;
  online[0][22] = "購入先7";
  return {帳簿管理:ledger,収入管理:pay,支出管理:costs,オンライン明細:online,
    設定:[["KEY","VALUE"],["USER_A_NAME","A"],["USER_B_NAME","B"],["EXPENSE_INCLUDE_FLAG",1]]};
}

const live = process.argv[2];
const db = live ? JSON.parse(fs.readFileSync(live)) : sample();
db.明細一覧 = [["日時"],[monthDate]];
db.月次入力 = [["対象月","ユーザーID","仮入金額","実入金額"]];
db.月次実績 = [["対象月","区分","カテゴリ","内訳","金額"]];
if (live) {
  for (const row of db.分割払い管理.slice(24)) row[11] = new Date((row[11]-25569)*86400000);
}
const book = {
  getId: () => "test",
  getSpreadsheetTimeZone: () => timezone,
  getSheetByName(name) {
    const rows = db[name];
    if (!rows) return null;
    return {
      getLastRow: () => rows.length, getMaxRows: () => 10000, getDataRange() {return this.getRange(1,1,rows.length,5);},
      getRange(r,c,height=1,width=1) {
        if (typeof r==="string") {
          c=r.charCodeAt(0)-64;
          r=Number(r.slice(1));
        }
        const read = (i,j) => rows[r+i-1]?.[c+j-1] ?? "";
        return {
          getValue: () => read(0,0),
          getValues: () => Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>read(i,j))),
          setNumberFormat() {},
          setValues(values) {assert.ok(["月次入力","月次実績"].includes(name));values.forEach((row,i)=>rows[r+i-1]=row);}
        };
      }
    };
  }
};
let completion = true;
const api = vm.createContext({
  Date,console,
  SpreadsheetApp:{flush(){}},
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>k.startsWith("CSV_IMPORT_COMPLETE:")&&completion ?
    JSON.stringify({rowCount:1,includeFlag:"1"}):null})},
  Utilities:{formatDate:(date,tz,format)=>date.toISOString().replace("T"," ").slice(0,format.length),
    parseDate:date=>new Date(date)},
  LockService:{getScriptLock:()=>({waitLock(){}, releaseLock(){}})}
});
vm.runInContext(fs.readdirSync(".").filter(x=>x.endsWith(".gs")).map(x=>fs.readFileSync(x,"utf8")).join("\n"),api);
assert.equal(api.getPreviousMonth_(timezone,new Date("2026-01-12")).year,2025);
api.getPreviousMonth_=()=>({year:2026,month:11});
api.analyzeHouseholdBudget=(_,details)=>{assert.ok(!details.includes("一時負担"));return "OK";};
api.getSpreadsheet=()=>book;
assert.equal(api.getSelectedMonth_(book),key);

const cache = new Map();
for (let i=live?1:11;i<=11;i++) {
  const target = "2026-"+String(i).padStart(2,"0");
  const result = api.readDashboardMonth_(book,target,timezone,cache);
  assert.equal(result.incomeTotal,db.帳簿管理[8][i]);
  assert.equal(result.expenseTotal,db.帳簿管理[9][i]);
  const mobile = api.readMobileDashboardMonth_(book,target,cache);
  assert.equal(mobile.rows.reduce((s,r)=>s+r.amount,0),result.incomeTotal-result.expenseTotal);
  if (live) assert.equal(api.readMobileInstallments_(book,target,timezone).payment,db.支出管理[25][i]);
}
db.帳簿管理[0][7]=2025; // 閲覧中の年を変えても自動実行の転記元は変えない
db.収入管理[20][11]="";
assert.match(api.createMessage(book),/OK/);
completion=false;
assert.throws(()=>api.transferMonthlyActuals_(book,timezone,key),/完了記録/);
completion=true;
assert.equal(db.月次入力.length,1);
const saved = api.transferMonthlyActuals_(book,timezone,key);
assert.equal(saved.monthlyInputRows,2);
assert.equal(api.transferMonthlyActuals_(book,timezone,key).monthlyActualRows,0);
assert.equal(db.月次実績.filter(x=>x[2]==="給与").length,1);
assert.equal(db.月次実績.filter(x=>x[1]==="内訳").length,2);
if (!live) {
  assert.ok(db.月次実績.some(x=>x[3]==="購入先7"&&x[4]===50));
  assert.equal(db.月次入力[1][3],200);
}
const snapshot=JSON.stringify(db.月次入力);
api.transferMonthlyActuals_(book,timezone,key,true);
assert.equal(JSON.stringify(db.月次入力),snapshot);
assert.equal(db.月次実績.length,saved.monthlyActualRows+1);
if (!live) {
  db.オンライン明細[0][20] = 51;
  assert.throws(()=>api.transferMonthlyActuals_(book,timezone,key),/購入先別合計/);
  db.オンライン明細[0][20] = 50;
  db.月次実績.push([new Date("2025-11-01"),"支出","家賃","",10]);
  assert.equal(api.readMobileDashboardMonth_(book,"2025-11").rows[0].amount,-10);
  const plan = Array.from({length:25},()=>Array(13).fill(""));
  [2,5,8,11].forEach((c,i)=>{
    plan[23][c]=["商品名","支払総額","分割回数","初回引落日"][i];
    plan[24][c]=["家電",100,3,new Date("2026-09-27")][i];
  });
  db.分割払い管理 = plan;
  assert.equal(api.readMobileInstallments_(book,key,timezone).payment,34);
  assert.equal(api.readMobileInstallments_(book,key,timezone).remaining,0);
}
assert.throws(()=>api.readDashboardMonth_(book,"2025-11",timezone),/年度/);
db.支出管理[21][11]="";
assert.equal(api.readMobileDashboardMonth_(book,key).available,false);
assert.throws(()=>api.transferMonthlyActuals_(book,timezone,key),/未取込/);
db.支出管理[21][11]=db.帳簿管理[9][11]+1;
assert.throws(()=>api.transferMonthlyActuals_(book,timezone,key),/一致/);
console.log("OK",live?"monthly comparison":"synthetic",saved);
