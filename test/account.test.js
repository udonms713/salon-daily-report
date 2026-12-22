"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const accounts = require("../src/account-resolver");
const report = require("../src/report");
const stores = require("../config/stores.json");
const { createScenario, SAMPLE_DATE } = require("../samples/scenarios");
const { createSheetScenario } = require("../samples/sheet-scenarios");
const { createFakeGoogle } = require("./helpers/fake-google");

const master = () => [accounts.MASTER_HEADERS, ...stores.map((store, i) => [store.id, store.name, `staff${i + 1}@example.test`]),
  [stores[0].id, stores[0].name, "second@example.test"]];
const fields = (overrides = {}) => ({ businessDate: SAMPLE_DATE, salesYen: "10000", visitors: "20", sameDayCancellations: "1", notes: "", ...overrides });
const metadata = (email, id = "response-1", overrides = {}) => ({
  email, responseId: id, submittedAt: new Date("2026-12-10T20:00:00+09:00"), emailSetupConfirmed: true, ...overrides
});
const aggregate = (rows) => report.aggregateDailyReports({ label:require("../samples/demo.json").label, stores, targetDate: SAMPLE_DATE,
  submissions: accounts.savedRowsToSubmissions([accounts.SAVED_HEADERS, ...rows], stores) });
const snapshot = (sheet) => JSON.stringify(sheet.getDataRange().getValues());
function setup() { const env = createFakeGoogle(); env.setupReady(); return env; }
function register(env, row = 2, id = stores[0].id, email = "staff1@example.test") {
  env.accountsSheet().getRange(row, 1).setValue(id);
  env.accountsSheet().getRange(row, 3).setValue(email);
}

test("①登録済みの回答者メールから既存の店舗ID・正本の店舗名を決定する", () => {
  const rows = master(); rows[1][1] = "手入力された別の店名";
  const actual = accounts.resolveStore(" STAFF1@EXAMPLE.TEST ", rows, stores);
  assert.deepEqual(actual, { status: "照合済み", reason: "", storeId: stores[0].id, storeName: stores[0].name });
  assert.equal(accounts.resolveStore("staff.1@example.test", rows, stores).status, "要確認");
});

test("②異なる店舗のアカウントを区別する", () => {
  assert.equal(accounts.resolveStore("staff1@example.test", master(), stores).storeId, "salon-01");
  assert.equal(accounts.resolveStore("staff2@example.test", master(), stores).storeId, "salon-02");
});

test("③同一店舗の複数担当者と、同じ店舗IDへの重複行を扱う", () => {
  const rows = master(); rows.push(rows[1].slice());
  for (const email of ["staff1@example.test", "second@example.test"]) {
    assert.equal(accounts.resolveStore(email, rows, stores).storeId, "salon-01");
  }
});

test("④未登録・メール未取得・不正店舗IDを要確認で保持し、他店へ割り当てない", () => {
  const rows = master(); rows.push(["unknown", "", "bad-store@example.test"]);
  for (const email of ["unknown@example.test", "", null, "bad-store@example.test"]) {
    const saved = accounts.createSavedRow(fields({ storeId: "salon-01" }), metadata(email), rows, stores);
    assert.equal(saved[5], "要確認"); assert.equal(saved[3], ""); assert.equal(saved[4], "");
    assert.equal(saved[8], "10000"); assert.equal(aggregate([saved]).submittedCount, 0);
  }
});

test("⑤複数店舗に重複登録されたアカウントを誤計上しない", () => {
  const rows = master(); rows.push([stores[1].id, stores[1].name, "STAFF1@example.test"]);
  const saved = accounts.createSavedRow(fields(), metadata("staff1@example.test"), rows, stores);
  assert.equal(saved[5], "要確認"); assert.match(saved[6], /複数/);
  assert.equal(saved[3], ""); assert.equal(aggregate([saved]).totals.salesYen, 0);
});

test("⑥同一店舗の別担当者が翌朝に訂正しても、店舗ID＋営業日で最新1件だけ採用する", () => {
  const original = accounts.createSavedRow(fields(), metadata("staff1@example.test", "old"), master(), stores);
  const corrected = accounts.createSavedRow(fields({ salesYen: "12000", visitors: "22", sameDayCancellations: "0" }),
    metadata("second@example.test", "new", { submittedAt: new Date("2026-12-11T08:00:00+09:00") }), master(), stores);
  const before = JSON.stringify([original, corrected]);
  const actual = aggregate([original, corrected]);
  assert.equal(actual.submittedCount, 1);
  assert.deepEqual(actual.totals, { salesYen: 12000, visitors: 22, sameDayCancellations: 0 });
  assert.equal(actual.selectedSubmissions[0].id, "account:new");
  assert.equal(JSON.stringify([original, corrected]), before);
});

for (const number of [1, 2, 3, 4]) {
  test(`⑧新形式のケース${number}も変更していない既存期待文と全文一致する`, () => {
    const rows = createScenario(number).map((record) => accounts.createSavedRow(record,
      metadata(`staff${Number(record.storeId.slice(-2))}@example.test`, record.id, { submittedAt: new Date(record.submittedAt) }), master(), stores));
    const expected = fs.readFileSync(path.join(__dirname, `expected/case-${number}.txt`), "utf8").replace(/\r\n/g, "\n");
    assert.equal(report.formatReport(aggregate(rows)) + "\n", expected);
  });
}

test("送信トリガーは回答者メールを使い、実行者メール・手入力店舗を使わない（API模擬）", () => {
  const env = setup(); register(env); register(env, 3, stores[1].id, "staff2@example.test");
  env.submitForm(fields(), "staff1@example.test");
  env.submitForm(fields(), "staff2@example.test");
  const rows = env.savedSheet().getDataRange().getValues();
  assert.equal(rows[1][3], "salon-01"); assert.equal(rows[2][3], "salon-02");
  assert.equal(rows[1][2], "staff1@example.test"); assert.equal(rows[2][2], "staff2@example.test");
  assert.equal(rows[1][5], "照合済み"); assert.equal(rows[2][5], "照合済み");
  assert.match(env.context.previewReport(SAMPLE_DATE), /20,000円/);
});

test("未登録・複数所属の送信行を保存し、要確認行の店舗名が埋まっても集計に混入させない（API模擬）", () => {
  const env = setup(); register(env); register(env, 3, stores[1].id);
  env.submitForm(fields(), "staff1@example.test");
  env.submitForm(fields(), "unknown@example.test");
  assert.equal(env.responseSheet().getLastRow(), 3); assert.equal(env.savedSheet().getLastRow(), 3);
  env.savedSheet().getRange(2, 4).setValue("salon-01");
  env.savedSheet().getRange(2, 5).setValue(stores[0].name);
  assert.match(env.context.previewReport(SAMPLE_DATE), /提出店舗数：0／12店舗/);
  for (const row of env.savedSheet().getDataRange().getValues().slice(1)) assert.equal(row[5], "要確認");
});

test("管理者未確認・メール収集停止・収集状態の読取失敗では要確認で保持する（標準機能模擬）", () => {
  for (const mode of ["NO_ADMIN_CONFIRMATION", "DO_NOT_COLLECT", "READ_ERROR"]) {
    const env = setup(); register(env);
    if (mode === "NO_ADMIN_CONFIRMATION") env.context.resetEmailCollectionConfirmation();
    else if (mode === "READ_ERROR") env.state.emailReadError = true;
    else env.state.forms.get("form-1").emailCollectionType = mode;
    env.submitForm(fields(), "staff1@example.test");
    const row = env.savedSheet().getDataRange().getValues()[1];
    assert.equal(row[5], "要確認"); assert.equal(row[3], "");
    assert.match(env.context.previewReport(SAMPLE_DATE), /提出店舗数：0／12店舗/);
  }
});

test("空欄・負数・小数は保存時も照合済みにせず、0は有効（API模擬）", () => {
  const env = setup(); register(env);
  for (const key of ["salesYen", "visitors", "sameDayCancellations"]) {
    for (const bad of ["", "-1", "0.5"]) env.submitForm(fields({ [key]: bad }), "staff1@example.test");
  }
  for (const row of env.savedSheet().getDataRange().getValues().slice(1)) assert.equal(row[5], "要確認");
  env.submitForm(fields({ salesYen: "0", visitors: "0", sameDayCancellations: "0" }), "staff1@example.test");
  assert.match(env.context.previewReport(SAMPLE_DATE), /提出店舗数：1／12店舗/);
  assert.equal(env.savedSheet().getLastRow(), 11);
});

test("送信イベントの再実行は追記重複せず、不正イベントから回答を捏造しない（API模擬）", () => {
  const env = setup(); register(env);
  const event = env.submitForm(fields(), "staff1@example.test");
  const before = snapshot(env.savedSheet());
  env.context.onSalonFormSubmit_(event);
  assert.equal(snapshot(env.savedSheet()), before);
  assert.throws(() => env.context.onSalonFormSubmit_(), /送信イベント/);
  assert.throws(() => env.context.onSalonFormSubmit_({ ...event, source: { getId: () => "other" } }), /送信イベント/);
  assert.equal(snapshot(env.savedSheet()), before);
});

test("⑥新形式の実送信相当でも別担当者の翌朝訂正を1店舗分だけ集計する（API模擬）", () => {
  const env = setup(); register(env); register(env, 14, stores[0].id, "second@example.test");
  env.submitForm(fields(), "staff1@example.test", new Date("2026-12-10T20:00:00+09:00"));
  const old = env.savedSheet().getRange(2, 1, 1, 12).getValues();
  env.submitForm(fields({ salesYen: "12000", visitors: "22", sameDayCancellations: "0" }),
    "second@example.test", new Date("2026-12-11T08:00:00+09:00"));
  const message = env.context.previewReport(SAMPLE_DATE);
  assert.match(message, /提出店舗数：1／12店舗/); assert.match(message, /12,000円/);
  assert.match(message, /来店客数：22人/); assert.match(message, /当日キャンセル件数：0件/);
  assert.equal(env.responseSheet().getLastRow(), 3); assert.equal(env.savedSheet().getLastRow(), 3);
  assert.deepEqual(env.savedSheet().getRange(2, 1, 1, 12).getValues(), old);
});

test("⑩初期設定再実行で登録メール・複数担当者・回答履歴・トリガーを破損/重複しない（API模擬）", () => {
  const env = setup(); register(env); register(env, 14, stores[0].id, "second@example.test");
  env.submitForm(fields(), "staff1@example.test");
  env.submitForm(fields({ salesYen: "12000" }), "second@example.test");
  const original = [snapshot(env.accountsSheet()), snapshot(env.savedSheet()), snapshot(env.responseSheet())];
  const formula = env.accountsSheet().getRange("B2").getFormula();
  const info = env.context.setupTestEnvironment();
  assert.deepEqual([snapshot(env.accountsSheet()), snapshot(env.savedSheet()), snapshot(env.responseSheet())], original);
  assert.equal(env.accountsSheet().getRange("B2").getFormula(), formula);
  assert.match(formula,/店舗マスター/);
  const savedStores=env.context.getStoreAccounts();
  for (const store of stores) {
    assert.ok(!formula.includes(store.id) && !formula.includes(store.name));
    assert.ok(savedStores.some(s=>s.id===store.id && s.name===store.name));
  }
  assert.equal(env.state.triggers.length, 1); assert.equal(info.questionCount, 5); assert.equal(env.state.destinations, 1);
});

function installLegacy(env, caseNumber = 1) {
  const ss = env.context.SpreadsheetApp.create(); ss.setSpreadsheetTimeZone("Asia/Tokyo");
  const form = env.context.FormApp.create();
  for (const field of env.context.SalonSheetAdapter.FIELDS) {
    form[{ LIST: "addListItem", DATE: "addDateItem", TEXT: "addTextItem", PARAGRAPH_TEXT: "addParagraphTextItem" }[field.kind]]().setTitle(field.title);
  }
  form.setDestination("SPREADSHEET", ss.id); form.setAcceptingResponses(true);
  const response = ss.sheets.find((sheet) => sheet.getFormUrl());
  const rows = createSheetScenario(caseNumber); response.getRange(1, 1, rows.length, 7).setValues(rows);
  env.properties.setProperties({ "salon.formId": form.id, "salon.spreadsheetId": ss.id, "salon.responseSheetId": response.id });
  return { form, response, ss };
}

test("⑦旧フォーム/旧回答/検証タブを保全して移行し、新形式の別担当者訂正と混在集計する（API模擬）", () => {
  const env = createFakeGoogle(); const legacy = installLegacy(env);
  const preserved = snapshot(legacy.response); const oldItems = legacy.form.items.map((item) => item.id);
  // 初期状態の既存検証タブも移行で上書きされない。
  const testSheet = legacy.ss.insertSheet("検証_ケース1"); testSheet.getRange("A1").setValue("保持する既存データ");
  env.setupReady(); register(env, 2, stores[0].id, "second@example.test");
  const corrected = createScenario(4).at(-1);
  env.submitForm(fields(corrected), "second@example.test", new Date(corrected.submittedAt));
  const expected = fs.readFileSync(path.join(__dirname, "expected/case-4.txt"), "utf8").replace(/\r\n/g, "\n");
  assert.equal(env.context.previewReport(SAMPLE_DATE) + "\n", expected);
  env.context.setupTestEnvironment();
  assert.equal(snapshot(legacy.response), preserved); assert.deepEqual(legacy.form.items.map((item) => item.id), oldItems);
  assert.equal(legacy.form.accepting, false); assert.equal(env.state.forms.size, 2); assert.equal(env.state.destinations, 2);
  assert.equal(testSheet.getRange("A1").getValue(), "保持する既存データ");
  assert.equal(env.state.triggers.length, 1); assert.equal(env.responseSheet().getLastRow(), 2);
});

test("移行途中の手動確認待ちでも旧フォームを閉じず、明示確認で新フォームを増やさず続行する（標準機能模擬）", () => {
  const env = createFakeGoogle(); const legacy = installLegacy(env, 4); const before = snapshot(legacy.response);
  assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  assert.equal(legacy.form.accepting, true); assert.equal(env.state.forms.size, 2);
  assert.equal(env.state.forms.get("form-2").published, false); assert.equal(env.state.triggers.length, 0);
  env.chooseVerifiedEmail(); env.context.confirmEmailCollectionSetup();
  assert.equal(env.state.forms.size, 2); assert.equal(legacy.form.accepting, false);
  assert.equal(snapshot(legacy.response), before);
});

test("管理者未確認の新規フォームは公開せず、手動設定後に同じIDで初期設定を続行する（標準機能模擬）", () => {
  const env = createFakeGoogle();
  assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  assert.equal(env.state.forms.get("form-1").published, false); assert.equal(env.state.triggers.length, 0);
  env.chooseVerifiedEmail(); env.context.confirmEmailCollectionSetup();
  assert.equal(env.state.forms.size, 1); assert.equal(env.state.forms.get("form-1").emailCollectionType, "VERIFIED");
});

test("自由記述の先頭=は数式として実行せず、本文として保存する（API模擬）", () => {
  const env = setup(); register(env);
  env.submitForm(fields({ notes: "=1+1" }), "staff1@example.test");
  assert.equal(env.savedSheet().getRange(2, 12).getValue(), "=1+1");
  assert.equal(env.savedSheet().getRange(2, 12).getFormula(), "");
  assert.match(env.context.previewReport(SAMPLE_DATE), /：=1\+1/);
});
