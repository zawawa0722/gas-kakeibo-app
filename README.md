# ワンバンク連携 家計簿（gas-kakeibo-app）

ワンバンクのCSVをGoogleスプレッドシートで月別・カテゴリ別に集計する、Google Apps Script（GAS）の家計簿です。Google Driveに置いたレシート画像から購入品を記録する機能と、月別の集計結果を年単位で保存する機能もあります。

## 目次

- [データの流れ](#データの流れ)
- [セットアップ](#セットアップ)
- [ワンバンクCSVを取り込む](#ワンバンクcsvを取り込む)
- [分割払いを管理する](#分割払いを管理する)
- [レシートから購入品を記録する](#レシートから購入品を記録する)
- [月別データを月次入力・月次実績に転記する](#月別データを月次入力月次実績に転記する)
- [通知とグラフ](#通知とグラフ)
- [よくあるエラー](#よくあるエラー)
- [関数一覧](#関数一覧)
- [主なソース](#主なソース)

## データの流れ

```mermaid
flowchart LR
    csv["ワンバンクCSV"] --> csvImport["対象月を抽出・集計"]
    csvImport --> ledger["支出管理・オンライン明細"]
    ledger --> migration["前月を転記"]
    income["帳簿管理・収入管理"] --> migration
    migration --> monthly["月次入力・月次実績"]

    inbox["Drive 読取対象"] --> ocr["OpenAIで読取・金額を検算"]
    ocr --> receipts["レシート・レシート商品明細"]
    receipts -->|保存確認後| done["Drive 読取完了"]
    ocr -->|読取・検算失敗| pending["読取対象に残す"]
```

CSVは毎月の支出集計に使います。レシートは購入品の内訳を記録し、支出総額への加算は行いません。「帳簿管理」の収支結果一覧では、現行シートの今年分を上部の月別データから、前年分を「月次実績」から集計します。この一覧の数式はスプレッドシート側で管理しています。

### シートの役割

| シート | 用途 |
|---|---|
| 帳簿管理 | 月別収支の確認、入金額の入力、CSV取込月の指定 |
| 収入管理 | 月別・項目別の収入管理 |
| 支出管理 | 月別・カテゴリ別の支出管理 |
| オンライン明細 | オンライン支出の店舗別内訳 |
| 分割払い管理 | 支払総額、分割回数、引落予定の管理 |
| 月次入力・月次実績 | 転記済みの入金・収支の保存 |
| レシート・レシート商品明細 | 会計単位の情報と商品別の明細 |
| 設定・ログ | 利用者名やショップ分類の設定、CSV処理の記録 |

## セットアップ

1. 家計簿のスプレッドシートから **拡張機能 → Apps Script** を開きます。スプレッドシートに紐づいたプロジェクトを使うと、編集時のグラフ更新も利用できます。
2. このリポジトリの `.gs` ファイルを反映します。既存の家計簿へ更新する場合は、先にクラウド側にだけあるファイルや変更を確認してください。
3. Apps Scriptの **プロジェクトの設定 → スクリプト プロパティ** で、使う機能に応じて以下を設定します。スクリプトとスプレッドシートは日本時間（`Asia/Tokyo`）で運用します。
4. 使う機能を手動で一度試し、必要な権限を承認します。定期実行が必要な機能は、Apps Scriptの **トリガー** 画面で時間主導型トリガーを追加し、実行間隔を選びます。

### スクリプト プロパティ

| 名前 | 設定する値・用途 |
|---|---|
| `SPREADSHEET_ID` | 家計簿URLの `/d/` に続くID。CSV取込、レシート取込、通知などに使用 |
| `EMAIL_PRIMARY` | CSV取込結果、CSV配置依頼、バックアップ依頼の通知先 |
| `EMAIL_SECONDARY` | ソースで読み込む予備のメールアドレス。現行のメール送信では未使用 |
| `OPENAI_API_KEY` | レシート画像の読み取りと家計分析コメントに使用 |
| `OPENAI_MODEL` | LINEの家計分析コメントに使うモデル |
| `OPENAI_FALLBACK_MODEL` | 任意。通常モデルが利用できないことを示す HTTP 404 のときに1度だけ試す予備モデル |
| `LINE_ACCESS_TOKEN` | LINEの振込依頼を使う場合のチャネルアクセストークン |
| `RECEIPT_INBOX_FOLDER_ID` | Driveの「読取対象」フォルダのID |
| `RECEIPT_DONE_FOLDER_ID` | Driveの「読取完了」フォルダのID。読取対象とは別のフォルダを指定 |
| `RECEIPT_OPENAI_MODEL` | レシート読取用モデル。省略時は `gpt-6-luna` |

フォルダIDはDriveのURLの `/folders/` に続く部分です。APIキー、アクセストークン、接続先のプロジェクト設定はGitHubにコミットしないでください。

### WindowsのVS Codeから反映する場合

初回は `git clone https://github.com/zawawa0722/gas-kakeibo-app.git` で取得し、作成された `gas-kakeibo-app` を開きます。以後、作業中の変更を確認してからリポジトリ内で実行します。

```powershell
git status -sb
git pull --ff-only origin main
```

`clasp.cmd` を使う場合は、`.clasp.json` の `scriptId` に **Apps ScriptのスクリプトID**を設定します。スプレッドシートIDとは別です。`.clasp.json` が親フォルダにある構成では、`rootDir` に `gas-kakeibo-app` を指定します。

このリポジトリのマニフェストは `appsScript.json` という名前です。claspに送るローカルコピーでは **`appsscript.json`** にします。Windowsで大文字・小文字だけを変える場合は、いったん `appsscript-temp.json` などの別名を経由してください。

```powershell
clasp.cmd status
clasp.cmd push
```

先に `status` を実行し、`appsscript.json` と必要な `.gs` が **Tracked files** に並ぶことを確認してから `push` します。GitHubからの取得で更新されるのはPC上のファイルで、GASへの反映は `push` で行います。

| 操作 | 実行場所 | 確認すること |
|---|---|---|
| `git status -sb`、`git pull --ff-only origin main` | `gas-kakeibo-app` フォルダ | 現在のブランチが `main` で、作業中の変更を把握していること |
| `clasp.cmd status`、`clasp.cmd push` | `.clasp.json` のあるフォルダ | `scriptId` が更新対象のGASを指し、必要なファイルがTracked filesにあること |

`--ff-only` は、手元のブランチをそのまま進められる場合に更新します。手元とGitHubで別々のコミットが増えて履歴が分かれた場合は、作業中の変更と履歴を確認してください。

## ワンバンクCSVを取り込む

1. Google Driveに `ワンバンク` フォルダを用意し、対象年のCSVを `ワンバンク支出_YYYY.csv` として置きます。例は `ワンバンク支出_2026.csv` です。
2. 「設定」シートのA列をキー、B列を値として、`USER_A_NAME` と `USER_B_NAME` を設定します。D列は楽天市場扱いのショップ、E列はその他オンライン扱いのショップの設定です。
3. 手動で対象月を指定する場合は、「帳簿管理」の `A16`（年）と `B16`（月）を指定し、確認ダイアログ付きの `onButtonClick` を割り当てたボタンを押します。時間主導型トリガーでは `importCsv` を指定します。トリガー実行は前月分を取り込みます。

CSVの対象年月に一致し、支出対象フラグが `1` の行を集計します。年月の列を特定して「支出管理」「オンライン明細」に集計値を書き込みます。書き込み先に数式があるセルはスキップし、取込結果や警告は「ログ」や実行履歴で確認できます。

| 確認項目 | 内容 |
|---|---|
| 手動で取り込む月 | 「帳簿管理」の `A16`（年）と `B16`（月） |
| トリガーで取り込む月 | 実行日の前月。スプレッドシートのタイムゾーンを基準に判定 |
| 取り込み条件 | CSVが8列で、日付欄が対象年月に該当し、7列目の支出対象フラグが `1` |
| 取込後の確認 | 「ログ」の件数と警告、支出管理・オンライン明細の対象月列 |

### 過去月を取り込む

1. 対象年のCSVに各対象月の明細があることと、「支出管理」「オンライン明細」に対応する年月見出しがあることを確認します。
2. 「帳簿管理」の年・月を1か月ずつ指定し、取込ボタンを押します。対象列の既存の手入力値は上書きされるため、再取込前に確認します。該当明細が0件の場合も集計値が書き込まれるため、CSVの対象月を先に確認します。
3. 対象月の抽出件数と集計値を確認します。月次実績への保存が必要な場合は、収入・入金データと合計を確定してから月次転記を行います。

CSVの取込先は月別のカテゴリ・店舗別集計です。モバイルの月別内訳も集計済みシートを参照します。CSVの元取引は1件ずつシートに追加されません。

### 月次トリガーの順序

CSVをDriveに置いた後、先に `importCsv` で前月の支出を集計し、その結果と入金・収入を確認してから `migrateMonthlyActuals` で前月のデータを保存します。両方を定期実行する場合は、CSVの用意と確認が済むように実行日を分けます。

## 分割払いを管理する

1. 「分割払い管理」に購入日、商品名、利用カード、購入金額、支払総額、分割回数、初回引落日を入力します。分割変更日は変更があった場合に記録します。
2. 分割手数料は支払総額から購入金額を引いて求めます。支払済回数は初回引落日と今日の日付から求める予定ベースの回数です。
3. 「支出管理」の分割費で、初回引落月から最終引落予定月までの支払予定額を確認します。複数の契約がある月は合算されます。

月ごとの分割費は、支払総額を分割回数で割って円未満を切り捨て、端数を最終回に加えます。カード会社の実際の請求額とは月ごとに差が出る場合があります。この連携はスプレッドシートの数式で管理しています。

### モバイルホームの変動費予算

支出管理の家賃・通信費・分割費・ローンを固定費として、対象月の手取り収入から差し引きます。残額は、さらに対象月の変動費実績を差し引いた金額です。

入金前から予算を確認する場合は、家計簿に「変動費予算」シートを追加し、1行目のA列に「対象月」、B列に「手取り収入見込み」と入力します。2行目以降には対象月（例 `2026-11`）と金額を1か月につき1行入力します。固定費は「支出管理」の該当月に予定額を入力してください。見込みを登録していない月は、収入実績がある場合に「収入実績ベース」と表示します。

## レシートから購入品を記録する

スマホでは「レシート登録」で1枚撮影し、「読み取って登録」を押します。既存のDriveフォルダとレシート用2シートを使い、画像をOpenAI APIで読み取って、明細と合計が一致したときに登録します。モバイルからの登録は時間主導型トリガーを必要としません。失敗した画像は「読取対象」に残り、同じ画像をモバイルから再送できます。登録済み画像の再送ではAPIを呼び出しません。読み取りの入出力トークン数はApps Scriptの実行ログに記録します。


1. Driveに「読取対象」と「読取完了」を用意し、両方のIDをプロパティに設定します。
2. 「レシート」「レシート商品明細」シートの見出しを次の順序で用意します。1行目は見出しです。
3. 「読取対象」に画像を置き、手動で `importReceiptsFromDrive` を実行します。定期処理する場合も、同じ関数を自分で設定したトリガーに指定します。
4. Apps Scriptの実行履歴、シートの追加行、画像の移動先を確認します。

| シート | 1行の単位 | 列の順序 |
|---|---|---|
| レシート | 会計1件 | レシートID、購入日時、店舗名、税抜小計、消費税、支払合計、支払方法、元画像、読取状態、照合状態、明細ID |
| レシート商品明細 | 商品または値引き1行 | レシートID、行番号、行種別、レシート上の表記、表示用商品名、数量、行金額、税込・税抜、税率、商品カテゴリ |

JPEG・PNG・WebPの画像はそのまま読み込みます。HEIC・HEIFはDriveのサムネイルが取得できる場合に読み込みます。HEICで文字が判読できない場合は、JPEGなどに変換してから再試行してください。画像は読み取りのためにOpenAI APIへ送信されます。

商品・値引き・税と支払合計を照合し、両シートへの保存を確認した画像を「読取完了」へ移します。読取や検算に失敗した場合は実行ログに理由を残し、画像は「読取対象」に残ります。同じDriveファイルIDの保存が完了済みなら、再実行時は画像の移動だけを試みます。

## 月別データを月次入力・月次実績に転記する

毎月の時間主導型トリガーに `migrateMonthlyActuals` を指定します。スプレッドシートのタイムゾーンを基準に、実行日の前月1か月分を転記します。前月分の入力とCSV取込を済ませ、転記元4シート（帳簿管理、収入管理、支出管理、オンライン明細）に対象月の列を残しておきます。

| 転記先 | 見出しの順序 | 内容 |
|---|---|---|
| 月次入力 | 対象月、ユーザーID、仮入金額、実入金額 | ユーザーごとの月別入金 |
| 月次実績 | 対象月、区分、カテゴリ、内訳、金額 | 月別の収入・支出。オンライン支出は店舗別 |

転記結果は既存のスクリプトプロパティ `EMAIL_PRIMARY` 宛てに送ります。成功時は対象月と転記先ごとの追加行数、失敗時は対象月とエラーの理由を知らせます。

転記前に収入・支出の内訳と合計を確認します。同じキーと金額の既存行はスキップし、金額が異なれば書き込みを止めます。オンライン支出は店舗別内訳を使い、小計の二重計上を防ぎます。

### 年が替わるときの運用

```mermaid
flowchart TD
    finish["前年12月分を確定"] --> transfer["1月に前月分を転記"]
    transfer --> verify["月次入力・月次実績への反映を確認"]
    verify --> rollover["管理シートを新年分に切り替え"]
```

1月10日ごろを目安にする場合は、先に前年12月の入力とCSV取込を終えます。転記後に元データを修正すると、再実行時に既存行との金額差で止まります。差が出た年月とカテゴリを照合し、修正後の確定値を確認してください。

## 通知とグラフ

| 関数 | 用途 |
|---|---|
| `sendEmailRequestCsvStorage` | ワンバンクCSVをDriveに置くようメールで通知 |
| `sendEmailRequestBuckup` | 前年度実績のバックアップ作業をメールで通知 |
| `sendFamilyTransferRequest` | 前月の収支・振込依頼をLINEへ配信。家計分析コメントにはOpenAI APIを使用 |
| `onEdit` | 対象シートの年月セルを編集したとき、内訳グラフを更新 |

## よくあるエラー

| 症状 | 確認する場所 |
|---|---|
| `fatal: not a git repository` | VS Codeで、クローン時に作られた `gas-kakeibo-app` フォルダを開いているか確認 |
| `Project contents must include a manifest file named appsscript` | `clasp.cmd status` のTracked filesに小文字の `appsscript.json` があるか確認。なければファイル名と `rootDir` を確認 |
| CSVが見つからない・取り込む月が違う | Driveのフォルダ名、CSVの年、手動実行の年・月、シートの年月見出しを確認 |
| レシート画像が移動しない | 実行履歴で読取・検算・書き込み・Drive権限のどこで失敗したかを確認 |
| CSV取込後に金額が変わらない | 対象年月の見出し、ログの抽出件数、該当セルに数式が入っているかを確認 |
| 月次転記で内訳と合計が一致しない | エラーに出た年月の収入・支出の合計行と、オンライン明細の店舗別金額を照合 |

## 関数一覧

### 手動実行・トリガー・Webアプリの入口

| 関数 | 実行方法 | 処理内容 |
|---|---|---|
| `importCsv` | 時間主導型（月次）またはApps Scriptエディタから実行 | 前月のワンバンクCSVを抽出・分類し、「支出管理」と「オンライン明細」の対象月列に集計値を書き込みます。結果メールとログを確認できます。 |
| `onButtonClick` | 「帳簿管理」の取込ボタン | 確認ダイアログで「はい」を選ぶと、A16の年・B16の月を対象としてCSV取込を実行します。 |
| `migrateMonthlyActuals` | 時間主導型（月次）またはApps Scriptエディタから実行 | 前月の入金・収支・オンライン内訳を「月次入力」「月次実績」に保存し、完了または失敗をメールで通知します。 |
| `importReceiptsFromDrive` | 手動または時間主導型 | Driveの読取対象フォルダの画像を読み、会計と商品明細を検算・保存します。保存確認後に画像を読取完了へ移動します。 |
| `sendEmailRequestCsvStorage` | 手動または時間主導型 | CSVのDrive配置を依頼するメールを `EMAIL_PRIMARY` に送ります。 |
| `sendEmailRequestBuckup` | 手動または時間主導型 | 前年度実績のバックアップ依頼メールを送ります。トリガーに指定するときは表記どおりの関数名を使います。 |
| `sendFamilyTransferRequest` | 手動または時間主導型 | 前月の収支・振込依頼・家計分析をまとめ、LINEで一斉配信します。 |
| `onEdit` | シート編集時に自動実行 | 収入管理・支出管理・オンライン明細の月選択セルを編集したときに円グラフを更新します。 |
| `doGet` | デプロイしたWebアプリのURLを開く | モバイルの家計簿画面を返します。 |

### CSV取込・設定・共通処理

| 関数 | 処理内容 |
|---|---|
| `getFileId` / `findOneBankCsv_` | 実行方法に応じて対象年を決め、Drive内で年別CSVを探してファイルIDを取得します。同名のCSVが複数あるとエラーになります。 |
| `extractTargetLine` / `parseCSVLine` | CSVを1行ずつ分解し、対象年月・8列・支出対象フラグの条件を満たす明細を抽出します。引用符で囲まれた項目も解析します。 |
| `onlineTransaction` / `expendTransaction` | オンライン取引の店舗分類と一般支出のカテゴリ分類を行い、金額を集計します。一般支出では該当する一時負担分も集計します。 |
| `unmatchedTransaction` / `isCancel` | 未分類の一般支出を「その他」に加えます。取消区分の明細は金額を差し引きます。 |
| `checkSheetsDate` / `applyBasisCells` | 対象月の列を探し、カテゴリ別集計値を書き込みます。数式入りセルはスキップします。 |
| `checkImportValue` / `compNotify` | 前月の出力範囲に空欄が残っているかを確認し、自動実行時の結果メールに反映します。 |
| `getSpreadsheet` / `loadSheetSetting` / `updateExpendCategoryNames` | 対象ブックを取得し、「設定」の利用者名と店舗リストを読み込み、支出カテゴリに利用者名を反映します。 |
| `getPreviousMonth_` / `normalizeMonthKey_` / `findMonthIndex_` | タイムゾーンを基準に前月を求め、日付型や年月文字列を同じ年月キーにそろえて見出しを照合します。 |
| `outputLog` | 処理状況をログに記録し、警告・エラーを結果通知用のフラグに反映します。 |

### 月次転記・通知・グラフの内部処理

| 関数 | 処理内容 |
|---|---|
| `transferMonthlyActuals_` | 指定月の転記をロックで直列化し、内訳と合計を照合した上で転記先2シートへ保存します。 |
| `readMonthlyMigrationSources_` / `readMigrationSource_` | 転記元4シートの年月見出しと項目名を読み取り、項目と年月から金額を取得できる形にします。 |
| `planMigrationAppend_` / `appendMigrationRows_` | 見出しと既存行を確認し、同一キー・同一金額を除外します。同一キーで金額が異なる場合は停止し、計画済みの新規行だけを追記します。 |
| `sendMonthlyMigrationSuccess_` / `sendMonthlyMigrationFailure_` | 対象月と追記件数、または対象月とエラー理由をメールで通知します。 |
| `getResaltBalance` / `getExpenses` / `createMessage` | 対象月の収支と支出を取得し、LINEに送る振込依頼の本文を組み立てます。 |
| `analyzeHouseholdBudget` / `requestBudgetAnalysis_` | 収支と支出を基にOpenAI APIへ家計分析を依頼します。通常モデルのHTTP 404時は設定済みの予備モデルを試します。 |
| `createDynamicPieChart` | 年月見出しに対応する列から正の金額を取り出し、選択月の内訳グラフを生成します。 |

### モバイル画面・レシートの処理

| 関数 | 処理内容 |
|---|---|
| `getMobileDashboardMonth` / `readMobileDashboardMonth_` | 指定月の収入・支出内訳を取得します。今年分は管理シート、過去年分は月次実績を参照します。 |
| `getMobileDashboardTransactions` / `getMobileDashboardOverview` | 月別内訳とホーム画面用の集計情報を返します。 |
| `isMobileFixedExpense_` / `shiftMobileMonth_` | 固定費カテゴリを判定し、年月キーを指定月数だけ移動します。 |
| `readMobileBudget_` / `readMobileInstallments_` | 変動費予算・残額と、対象月の分割払い予定・未払額を取得します。 |
| `requireMobileOwner_` / `validateMobileDashboardRequest_` | 利用者がデプロイした本人か確認し、ダッシュボード要求の年月形式を検証します。 |
| `registerMobileReceipt` / `getMobileReceiptHistory` | スマホからの画像を受け付けてレシート取込を実行し、登録済み履歴を表示用に返します。 |
| `getMobileReceiptProgress` / `mobileReceiptProgressKey_` | リクエストIDに対応する進行状況を取得し、モバイルの進捗表示に使います。 |
| `getReceiptImportContext_` / `requireReceiptSheet_` | Driveフォルダ、レシート用シート、モデル設定を用意し、想定するシート見出しを確認します。 |
| `findReceiptIdCells_` / `receiptRowsById_` / `findDuplicateReceipt_` | 保存済みのレシートIDを照合し、購入日時・店舗・合計金額でも重複を確認します。 |
| `importReceiptFile_` / `appendReceiptRows_` | 画像単位で読取・検算・書き込みとDrive内の移動を行います。 |
| `readReceiptImage_` / `getReceiptImageUrl_` / `fetchReceiptOcr_` / `receiptResponseSchema_` | 画像をAPIへ送る形式にし、指定の構造で購入情報と商品明細を読み取ります。 |
| `parseReceiptPurchaseDate_` / `buildReceiptRows_` | 購入日時を解釈し、金額を検算して、会計と商品の書き込み行を作ります。 |

## 主なソース

| ファイル | 役割 |
|---|---|
| [config.gs](config.gs) | シート名、セル位置、支出カテゴリ、プロパティ |
| [spreadsheetSettings.gs](spreadsheetSettings.gs) | スプレッドシートと設定シートの取得 |
| [csvImportEntryPoints.gs](csvImportEntryPoints.gs)・[csvImportRows.gs](csvImportRows.gs)・[csvImportValidation.gs](csvImportValidation.gs) | 取込ボタン、CSV明細抽出、取込前後の確認 |
| [oneBankCsv.gs](oneBankCsv.gs) | ワンバンクCSV検索（同名候補が複数あるときはエラー） |
| [monthUtils.gs](monthUtils.gs) | 前月計算と年月見出しの照合 |
| [importCsv.gs](importCsv.gs) | ワンバンク明細の分類と月別集計 |
| [importReceipts.gs](importReceipts.gs) | レシートの読取、検算、保存、画像移動 |
| [migrateMonthlyActuals.gs](migrateMonthlyActuals.gs) | 前月分の月次入力・月次実績への転記 |
| [MobileWebApp.gs](MobileWebApp.gs)・[mobile/](mobile/) | モバイルWebアプリの画面、月別参照、レシート登録 |
| [monthlyBreakdownChart.gs](monthlyBreakdownChart.gs) | グラフ更新 |
| [notification.gs](notification.gs)・[analyzeAi.gs](analyzeAi.gs)・[logging.gs](logging.gs) | メール・LINE通知、AIコメント、ログ |
