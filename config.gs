// スクリプトプロパティ定義変数
const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
const ACCESS_TOKEN = PropertiesService.getScriptProperties().getProperty('LINE_ACCESS_TOKEN');
const API_OPENAI = PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
const EMAIL_PRIMARY = PropertiesService.getScriptProperties().getProperty("EMAIL_PRIMARY");

// メール関連定義
const SUBJECT_REQUEST_CSV_STORAGE = "CSVファイル配置のお願い";
const SUBJECT_REQUEST_BUCKUP = "前年度実績のバックアップ依頼";
const BODY_REQUEST_CSV_STORAGE = "ワンバンクの内容を確認して、GoogleDriveにCSVファイルを配置してください。";
const BODY_REQUEST_BUCKUP = "各シートのバックアップを取得し、内容をクリアしてください。";

// シート名
const SHEET_THOUBOKANRI = "帳簿管理"
const SHEET_SYUNYUKANRI = "収入管理"
const SHEET_SISYUTUKANRI = "支出管理"
const SHEET_ONLINE = "オンライン明細"
const SHEET_LOG = "ログ"
const SHEET_SETTING = "設定"

// CSV関連
const COL_DESC = 1;     // 明細内容
const COL_AMOUNT = 4;   // 金額
const COL_CATEGORY = 5; // カテゴリ
const COL_VALID = 6;    // 有効フラグ

// 表示月と入力年度は独立。月別の金額はB〜M列。
const DASHBOARD = {
  selectedYear: "H1", selectedMonth: "J1", inputYear: "A109",
  income: {
    year: "F1", provisional: [30, 31], actual: [34, 35],
    other: [36, 37, 38, 39, 40], total: 65
  },
  expense: {
    month: 91, total: 22, fixed: [24, 25, 26, 27],
    variableStart: 29, variableEnd: 46, online: 37, temporary: [47, 48]
  },
  online: { month: 16, amount: 21, store: 23, names: 31 },
  installments: { sheet: "分割払い管理", header: 24, width: 13 }
};
