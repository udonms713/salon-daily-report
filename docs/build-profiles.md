# 運用版と保守・検証版の管理

[初期構築と復旧](google-setup.md) ｜ [運用マニュアル](web-operations.md)

## 生成と確認

プロジェクトのPowerShellで実行します。追加インストールは不要です。

| 用途 | 生成 | 正本との一致確認 | 出力先 |
| --- | --- | --- | --- |
| 日常運用（通常） | `npm.cmd run build:gas` | `npm.cmd run check:gas` | `apps-script/` |
| 初期構築・設定・復旧・検証 | `npm.cmd run build:gas:maintenance` | `npm.cmd run check:gas:maintenance` | `apps-script-maintenance/` |

両版の配布物は `Code.gs`、`Headquarters.html`、`Chatwork.gs`、`appsscript.json` の4ファイルです。HTMLと既存の4権限を共用します。固定文の内部試験だけを保守版の `Chatwork.gs` に追加します。送信試験の関数は実際に送信するため、通常の設定確認では実行しません。

## ソースの役割と編集先

| 正本 | 役割 |
| --- | --- |
| `src/report.js` | JavaScriptによる入力検証・前日計算・最新回答の選択・集計・固定書式 |
| `src/store-timeline.js`・`gas/store-master.js` | 営業日別の対象・名称、台帳の照合と更新 |
| `gas/store-setup.js` | 新規作成、旧版からの移行、任意のデモ登録（保守版） |
| `config/stores.json`・`samples/demo.json` | デモと従来版の互換検証。運用版には組み込まない |
| `src/sheet-adapter.js` | 日付・整数の変換、旧店舗名形式の読込 |
| `src/account-resolver.js` | メール照合・要確認の保持・保存行の変換 |
| `src/account-input.js` | 回答照合と同じ正規化・WebとGASの共通入力検証 |
| `gas/csv.js`、`web/history.js` | CSVの採用回答・4種類の行生成・文字列保護、出力条件とダウンロード |
| `gas/business-date.js` | 営業日の訂正・取り消し、重複時の採用、両日の集計と送信状態の確認 |
| `gas/web-history.js`、`web/history.js`、`web/history.css` | 回答履歴の共通読取・集計から除外・集計に戻す、期間表示と詳細、表の書式 |
| `scripts/local-preview.js` | ローカル専用の模擬環境。GASには含めません |
| `gas/store-delete.js` | 削除条件の再検査、確認、Sheets v4による一括更新 |
| `gas/web-accounts.js`、`web/accounts.js` | 店舗アカウントの一覧・保存、確認画面と通信制御 |
| `gas/runtime.js` | 共通設定・対象同定・承認失効・回答先取得・保存・自動/C4/C7集計 |
| `gas/web.js`、`web/index.html`、`web/styles.css`、`web/client.js` | Web読取・再集計受付、日付選択・表示・全文コピー |
| `gas/maintenance.js` | 初期構築・設定確認/解除・途中停止復旧・登録・管理者用プレビュー |
| `src/sheet-verification.js` | Node/GAS共用の検証補助2関数 |
| `gas/verification.js` | 実シート検証・スモーク確認の入口 |
| `gas/chatwork.js` | 両版共通の設定読取、本人照合、通信、応答検査 |
| `gas/web-chatwork.js` | 保存済み日報の照合、手動・自動送信と履歴の保存、設定・履歴のWeb入口 |
| `web/chatwork.js`、`web/chatwork.css` | 設定、履歴一覧・絞り込み、送信時の本文の表示 |
| `gas/chatwork-test.js` | 保守版限定の非公開の固定文試験。既存の実行記録を参照 |
| `scripts/build-gas.js` | 上記正本の組合せ、HTML組込、出力・一致確認 |

共通処理はコピーしません。両版は同じ正本をそのまま取り込み、保守・検証版だけ追加ソースと4ケースのデータ・期待文を取り込みます。運用版生成ではサンプル・期待文・保守検証ソースを読み込みません。

`headers` と `previewFromRows` のNode側利用先は `require("../src/sheet-verification")` です。GAS保守版では `SalonSheetVerification` を使います。`SalonSheetAdapter` に未定義のexportや循環依存は残していません。

生成物を直接編集すると再生成で失われ、両版・Nodeの正本と食い違います。上表の正本を編集して両版を再生成・検証してください。

## 初期構築・設定変更・障害復旧

保守・検証版の `Code.gs` には初期構築2関数、保守19関数、検証5関数を追加しています。運用版の `Code.gs` から除外した26関数は以下です。

- 初期構築：`salonPreviewSheet_`、`salonInitializePreview_`
- 店舗の保守用に `salonUpgradeLabel_`、 `salonInitMaster_`、`salonSeedStores_`、`salonMigrateStores_`、`migrateStoreMaster`、`installSampleStores` を含みます。
- その他の保守：`salonEnsureItems_`、`salonEmailInstructions_`、`salonManagedSheet_`、`salonAccountsSheet_`、`salonMigrateLegacyForm_`、`salonEnsureSubmitTrigger_`、`setupTestEnvironment`、`salonSetup_`、`confirmEmailCollectionSetup`、`resetEmailCollectionConfirmation`、`previewReport`、`previewFromSheet`、`setupDailyReports`
- 検証：`verifySheetScenarios`、`prepareSmokeTest`、`verifySmokeTest`、`headers`、`previewFromRows`

通常は運用版を使用します。初期構築、途中停止、メール収集方式変更、確認失効、トリガー復旧時には保守・検証版を用意し、管理者の手順に従います。保守版にも全運用機能が含まれます。作業後は運用版へ戻す方針です。**保守・検証版をWeb公開しないでください。管理者用の公開関数が含まれます。**

コードの版と既存のフォーム・回答・シート・登録ID・プロパティ・登録済みトリガーは別です。版切替えでこれらを作り直しません。トリガーの3実行先は `onSalonFormSubmit_`、`runDailyReports_`、`onDailyReportEdit_` です。旧名の登録がある環境ではソースだけを入れ替えず、安全に登録先を移行してください。保守版の初期設定も旧名登録を検出したら重複作成せず停止します。メール確認失効・回答先再取得・旧回答読込は運用版にも必要です。

旧形式のトリガー名（末尾の下線なし）がある場合は、対応する関数が動作する版を確保します。朝の処理を避け、登録元と所有者、イベント種別、重複の有無を確認してから切り替えます。移行が中断した場合は関数と登録が対応する状態を保ち、無関係な登録を削除しないでください。

旧固定店舗版からは運用版へ切り替える前に[店舗マスターの移行](store-master.md)が必要です。

## 公開範囲と権限

運用版のトップレベルで末尾に `_` がない入口は15件です。呼び出し制限は画面のボタンの有無に依存しません。

| 機能 | 入口 |
| --- | --- |
| 表示・集計 | `doGet`、`getHeadquartersPreview`、`recalculateHeadquartersReport` |
| 店舗 | `getStoreAccounts`、`saveStoreAccount`、`saveStoreChange` |
| 履歴・営業日・CSV | `getResponseHistory`、`setResponseCancellation`、`previewBusinessDateChange`、`saveBusinessDateChange`、`exportHistoryCsv` |
| Chatwork | `sendChatworkReport`、`getChatworkSettings`、`saveChatworkSettings`、`getChatworkHistory` |

3トリガーと内部処理の末尾は `_` で、画面から直接呼び出せません。管理用入口を含む保守版は26件です。テスト用の開発URLは編集権限と最新ソースの影響を受けます。開発URLを利用者に案内せず、編集者も限定してください。利用者の認可はデプロイ設定に依存します。

`gas/appsscript.json` は日本時間、V8。両版で `forms`（フォーム）、`spreadsheets`（ブック）、`script.external_request`（Chatwork）、`script.scriptapp`（保守時のトリガー管理）を共有します。新規権限の追加・変更は利用者による確認と必要な再承認後に限ります。

## 生成・反映手順

1. [READMEの生成・照合と通常試験](../README.md)を実施します。`npm.cmd run test:profiles` は通常試験に含まれる版分離だけを再確認するコマンドです。
2. 更新時は、対象プロジェクト名・デプロイ・URL・版・実行者・本人限定設定を照合します。編集用の最新コード（HEAD）とWebアプリの固定版は[別々に管理](https://developers.google.com/apps-script/concepts/deployments)します。各版の4ファイルとマニフェストの権限を照合し、ファイル名・種類・内容とハッシュを非公開の場所に退避します。
3. トリガーの所有者・種類・対象・関数、フォーム連携とシートID、各台帳の列と件数、プロパティのキーを確認します。重要な変更前は権限を制限した保管場所へ業務データも別途バックアップします。トークンや認証ファイルを作業資料に含めません。
4. **HEADの更新前に[既存送信履歴のID登録と再照合](google-setup.md)を済ませます。** 運用版の4ファイルを対象に更新します。一時作業領域に、既存名を保った運用4ファイルだけを用意します。未知のファイル、意図しない差、権限変更、反映直前の再取得で並行変更があれば停止します。送信・朝の実行時間帯は避けます。
5. 保守版をWebに公開せず、運用版でHEADを更新し、全ファイルを再取得して全文とハッシュを照合します。改行差があれば原本と改行統一後の比較を分けます。一致後に固定バージョンを作成し、固定版を再取得して同様に確認します。
6. 更新時は既存デプロイの参照版だけを変更します。新規環境で初公開する場合だけ新規作成します。実行は「自分」、アクセスは「自分のみ」です。通常の `/exec` URL、更新時のID不変、公開版番号、アクセス設定、3トリガーの実行先を再確認します。設定確認と実行履歴の成功は別に記録します。

### 復旧

- 公開版だけの問題なら既存デプロイを退避した固定版へ戻し、ID・公開範囲を再確認します。**これだけではトリガーが使うHEADは戻りません。**
- HEADの問題は反映後の変更と台帳の互換性を先に確認します。営業日訂正後に訂正履歴を読めない旧版へ戻すと集計が変わります。影響がある場合は送信・運用を止めて復旧判断を仰ぎます。承認後、並行変更のない範囲で退避したソースを復旧し再照合します。
- データ・プロパティ・トリガーはコードと独立です。古いバックアップで新しい回答や送信記録を上書きしません。履歴欠損・部分成功時は原本と時刻を突き合わせ、必要な差分だけを別途承認の上で復旧します。初期設定や再送で代用しません。

## ローカルで確認できる例

`npm.cmd run preview` の起動日を基準に、前日が未送信、2日前が送信済み、3日前が内容変更、4日前が要確認、5日前が失敗、6日前が訂正版、7日前が自動送信の例です。先月末にもCSV用の回答が加わります。森野店には営業日の訂正例があります。「朝の集計を模擬実行」はローカル限定です。送信結果や訂正を試した後は同じ状態とは限りません。
