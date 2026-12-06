// 文字列定義
const TORIGGER = "トリガ実行"
const MANUAL = "手動実行"

// スクリプトプロパティ定義変数
const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
const ACCESS_TOKEN = PropertiesService.getScriptProperties().getProperty('LINE_ACCESS_TOKEN');
const API_OPENAI = PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
const EMAIL_PRIMARY = PropertiesService.getScriptProperties().getProperty("EMAIL_PRIMARY");
const EMAIL_SECONDARY = PropertiesService.getScriptProperties().getProperty("EMAIL_SECONDARY");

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

// 各シートのグラフ出力時の定数
const CELL_POSITIONS = {
  [SHEET_THOUBOKANRI]: {
    yearCell: "A16",
    monthCell: "B16",
    labelRange: "A4:A9",
    dateRange: "B3:M3",
    totalResultRange: "A8:A10",
    chartPosition: "A30"
  },
  [SHEET_SISYUTUKANRI]: {
    yearCell: "A32",
    monthCell: "B32",
    labelRange: "A4:A26",
    labelRangeCustom: "A4:A25",
    dateRange: "B3:M3",
    chartPosition: "A34"
  },
  [SHEET_SYUNYUKANRI]: {
    yearCell: "A14",
    monthCell: "B14",
    labelRange: "A4:A9",
    dateRange: "B3:M3",
    chartPosition: "A16"
  },
  [SHEET_ONLINE]: {
    yearCell: "A14",
    monthCell: "B14",
    labelRange: "A4:A9",
    dateRange: "B3:M3",
    chartPosition: "A16"
  }
};
