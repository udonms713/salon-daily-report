"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const { createFakeGoogle } = require("./helpers/fake-google");
const { browser } = require("./helpers/web-browser");
const { createSheetScenario } = require("../samples/sheet-scenarios");
const { createScenario } = require("../samples/scenarios");

function fixture(maintenance = false, number = 4) {
  const prepared = createFakeGoogle(); prepared.setupReady(); prepared.context.setupDailyReports();
  const env = createFakeGoogle({ maintenance, persisted: prepared.exportPersistentState() });
  env.state.now = Date.parse("2026-12-11T08:40:00+09:00");
  const ss = env.state.spreadsheets.get(env.properties.getProperty("salon.spreadsheetId"));
  const sheet = ss.getSheetByName("本部報告プレビュー"); sheet.id = 0;
  env.properties.setProperty("salon.previewSheetId", "0");
  const rows = createSheetScenario(number);
  env.responseSheet().getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  env.context.runDailyReports_();
  return { env, sheet, ss };
}
const state = env => JSON.stringify(env.exportPersistentState());
const data = env => JSON.parse(JSON.stringify(env.context.getHeadquartersPreview()));
const request = (env, businessDate = "2026-12-10") => ({ businessDate, snapshot: data(env).snapshot });
function check(env, sheet) {
  const range = sheet.getRange("C7"); range.setValue(true);
  return env.context.onDailyReportEdit_({ source: sheet.getParent(), range, value: "TRUE" });
}

for (const maintenance of [false, true]) for (const number of [1, 2, 3, 4]) {
  test(`${maintenance ? "保守" : "運用"}版Webケース${number}：自動・C7・Webが共通集計を各1回呼び固定期待文と全文一致`, () => {
    const { env, sheet } = fixture(maintenance, number);
    const expected = fs.readFileSync(`test/expected/case-${number}.txt`, "utf8");
    const history = JSON.stringify(env.responseSheet().getDataRange().getValues());
    const aggregate = env.context.SalonDailyReport.aggregateDailyReports;
    const format = env.context.SalonDailyReport.formatReport;
    let aggregates = 0, formats = 0;
    env.context.SalonDailyReport.aggregateDailyReports = options => { aggregates++; return aggregate(options); };
    env.context.SalonDailyReport.formatReport = result => { formats++; return format(result); };
    assert.equal(env.context.runDailyReports_() + "\n", expected);
    assert.equal(check(env, sheet) + "\n", expected);
    const output = env.context.recalculateHeadquartersReport(request(env));
    assert.equal(output.report + "\n", expected);
    assert.equal(output.canCopy, true);
    assert.equal(aggregates, 3); assert.equal(formats, 3);
    assert.equal(sheet.getRange("C7").getValue(), false);
    assert.equal(sheet.getRange("B8").getValue(), output.report);
    assert.equal(sheet.getRange("C5").getValue(), "生成済み（手動再集計）");
    assert.equal(JSON.stringify(env.responseSheet().getDataRange().getValues()), history);
    if (number === 4) assert.equal(env.responseSheet().getLastRow() - 1, 13);
    assert.equal(env.state.locks, 0);
  });
}

test("Web過去日・同日再集計と読込を区別し、翌朝だけ前日へ戻す", () => {
  const { env, sheet } = fixture();
  const past = env.context.recalculateHeadquartersReport(request(env, "2026-12-09"));
  assert.equal(past.businessDate, "2026-12-09"); assert.ok(past.warning); assert.equal(past.canCopy, true);
  const before = state(env);
  for (let i = 0; i < 2; i++) assert.equal(data(env).report, past.report);
  assert.equal(state(env), before, "読込だけでは再集計・C4書込をしない");
  const same = env.context.recalculateHeadquartersReport(request(env, "2026-12-09"));
  assert.equal(same.report, past.report); assert.notEqual(same.snapshot, past.snapshot);
  env.context.runDailyReports_();
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-10");
  assert.match(data(env).report, /122,000円/);
});

test("Webの不正日付・引数・任意セルや関数の指定は保存内容を変更せず拒否", () => {
  const { env } = fixture(), valid = request(env);
  const invalid = [null, [], "2026-12-10", {}, { ...valid, snapshot: "x" },
    ...["", "2026/12/10", "2026-2-1", "2026-02-30", "2026-12-10T00:00:00Z", 0, null].map(businessDate => ({ ...valid, businessDate })),
    ...["spreadsheetId", "sheet", "cell", "mode", "functionName", "triggerUid"].map(key => ({ ...valid, [key]: "任意指定" }))];
  for (const value of invalid) {
    const before = state(env);
    assert.throws(() => env.context.recalculateHeadquartersReport(value));
    assert.equal(state(env), before);
  }
});

test("Webも別担当者の最新回答・0訂正を採用し、要確認回答を除外して履歴を残す", () => {
  const { env } = fixture(false, 1);
  const stores = env.context.salonStoresOn_("2026-12-10");
  env.accountsSheet().getRange(2, 3).setValue("first@example.test");
  env.accountsSheet().getRange(14, 1, 1, 3).setValues([[stores[0].id, stores[0].name, "second@example.test"]]);
  const zero = { businessDate: "2026-12-10", salesYen: 0, visitors: 0, sameDayCancellations: 0, notes: "ゼロへの訂正" };
  env.context.onSalonFormSubmit_(env.makeEvent(zero, "first@example.test", new Date("2026-12-11T08:00:00+09:00"), "zero"));
  const first = env.context.recalculateHeadquartersReport(request(env));
  assert.match(first.report, /提出店舗数：12／12店舗/); assert.match(first.report, /110,000円/); assert.match(first.report, /ゼロへの訂正/);
  const corrected = createScenario(4).at(-1);
  const fields = { ...zero, salesYen: corrected.salesYen, visitors: corrected.visitors, sameDayCancellations: 0, notes: corrected.notes };
  env.context.onSalonFormSubmit_(env.makeEvent(fields, "second@example.test", new Date("2026-12-11T08:10:00+09:00"), "correction"));
  env.context.onSalonFormSubmit_(env.makeEvent({ ...fields, salesYen: 999999 }, "unknown@example.test", new Date("2026-12-11T08:20:00+09:00"), "review"));
  assert.equal(env.context.recalculateHeadquartersReport(request(env)).report + "\n", fs.readFileSync("test/expected/case-4.txt", "utf8"));
  assert.equal(env.savedSheet().getLastRow() - 1, 3); assert.equal(env.responseSheet().getLastRow() - 1, 12);
  assert.equal(env.savedSheet().getRange(4, 6).getValue(), "要確認");
});

test("古い画面の要求は、別画面・自動集計・C4変更・同秒同内容の更新後に拒否", () => {
  for (const change of [
    ({ env }) => env.context.recalculateHeadquartersReport(request(env)),
    ({ env }) => env.context.runDailyReports_(),
    ({ sheet }) => sheet.getRange("C4").setValue("2026-12-09"),
    ({ sheet }) => sheet.getRange("B8").setValue("別の更新")
  ]) {
    const fixtureData = fixture(), stale = request(fixtureData.env, "2026-12-08");
    change(fixtureData);
    const before = state(fixtureData.env);
    assert.throws(() => fixtureData.env.context.recalculateHeadquartersReport(stale), /別の操作/);
    assert.equal(state(fixtureData.env), before);
  }
});

test("フォーム確認の途中でC4が編集された場合も、再集計前に競合として拒否", () => {
  const { env, sheet } = fixture(), stale = request(env, "2026-12-08");
  const open = env.context.FormApp.openById;
  env.context.FormApp.openById = id => { sheet.getRange("C4").setValue("2026-12-09"); return open(id); };
  assert.throws(() => env.context.recalculateHeadquartersReport(stale), /別の操作/);
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-09");
});

for (const automatic of [true, false]) test(`環境確認中のC4編集を${automatic ? "自動" : "C7"}集計で上書きしない`, () => {
  const { env, sheet } = fixture();
  const open = env.context.FormApp.openById;
  env.context.FormApp.openById = id => { sheet.getRange("C4").setValue("2026-12-09"); return open(id); };
  let aggregates = 0;
  const aggregate = env.context.SalonDailyReport.aggregateDailyReports;
  env.context.SalonDailyReport.aggregateDailyReports = options => { aggregates++; return aggregate(options); };
  if (automatic) env.context.runDailyReports_(); else check(env, sheet);
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-09");
  assert.equal(sheet.getRange("C5").getValue(), "日付変更・再集計待ち");
  assert.equal(data(env).canCopy, false); assert.equal(aggregates, 0);
  if (!automatic) assert.equal(sheet.getRange("C7").getValue(), false);
});

test("集計中にC4が変わったら選択日で上書きせず、報告の返却とコピーを止める", () => {
  const { env, sheet } = fixture(), value = request(env, "2026-12-08");
  env.state.beforeSheetRead = () => { env.state.beforeSheetRead = null; sheet.getRange("C4").setValue("2026-12-09"); };
  const output = env.context.recalculateHeadquartersReport(value);
  assert.equal(output.canCopy, false); assert.equal(output.report, "");
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-09");
});

test("C7待機中はWebを拒否し、集計途中のC7操作も上書きせずシート側へ引き渡す", () => {
  const { env, sheet } = fixture();
  sheet.getRange("C7").setValue(true);
  const waiting = data(env); assert.equal(waiting.canCopy, false);
  const before = state(env);
  assert.throws(() => env.context.recalculateHeadquartersReport({ businessDate: "2026-12-09", snapshot: waiting.snapshot }), /別の操作/);
  assert.equal(state(env), before);
  sheet.getRange("C7").setValue(false);
  const value = request(env, "2026-12-08");
  env.state.beforeSheetRead = () => { env.state.beforeSheetRead = null; sheet.getRange("C7").setValue(true); };
  assert.equal(env.context.recalculateHeadquartersReport(value).canCopy, false);
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-10");
  check(env, sheet);
  assert.equal(sheet.getRange("C7").getValue(), false);
  assert.match(data(env).report, /122,000円/);
});

test("Webのロック競合は副作用なく拒否し、集計失敗は旧本文・日時を成功扱いしない", () => {
  const { env, sheet } = fixture(), value = request(env), before = state(env);
  env.state.locks = 1;
  assert.throws(() => env.context.recalculateHeadquartersReport(value));
  assert.equal(state(env), before); assert.equal(env.state.locks, 1);
  env.state.locks = 0;
  env.responseSheet().getRange(2, 4).setValue("");
  assert.throws(() => env.context.recalculateHeadquartersReport(request(env)));
  assert.equal(sheet.getRange("C5").getValue(), "集計失敗");
  assert.equal(sheet.getRange("C6").getValue(), ""); assert.equal(data(env).canCopy, false);
});

test("旧公開形式では時間処理を直接実行でき、新運用版はCSV読取を含む14入口だけで禁止処理を呼べない", () => {
  const { env } = fixture(), persisted = env.exportPersistentState();
  const source = fs.readFileSync("apps-script/Code.gs", "utf8");
  const publicNames = code => [...code.matchAll(/^function (\w+)\(/gm)].map(match => match[1]).filter(name => !name.endsWith("_"));
  const invoke = (environment, code, name, args = []) => {
    if (!publicNames(code).includes(name)) throw Error("RPC非公開");
    return environment.context[name](...args);
  };
  const legacySource = source.replace("function runDailyReports_(", "function runDailyReports(");
  const legacy = createFakeGoogle({ maintenance: false, persisted, source: legacySource });
  legacy.state.now = env.state.now; const legacyBefore = state(legacy);
  invoke(legacy, legacySource, "runDailyReports"); assert.notEqual(state(legacy), legacyBefore);
  assert.deepEqual(publicNames(source), ["doGet", "getHeadquartersPreview", "recalculateHeadquartersReport", "getStoreAccounts", "saveStoreAccount", "getResponseHistory", "setResponseCancellation", "sendChatworkReport", "getChatworkSettings", "saveChatworkSettings", "getChatworkHistory", "previewBusinessDateChange", "saveBusinessDateChange", "exportHistoryCsv", "saveStoreChange"]);
  const original = state(env);
  const csv = invoke(env, source, "exportHistoryCsv", [{format:"日別集計", start:"2026-12-10", end:"2026-12-10", storeId:""}]);
  assert.match(csv.csv,/2026-12-10,12,12,0,122000,242,11,504/);
  assert.equal(state(env), original);
  for (const name of ["salonCsvDays_", "salonCsvMonthly_", "salonCsvContacts_", "salonCsvTotals_", "salonCsvRows_", "salonCsvField_",
    "runDailyReports", "runDailyReports_", "onDailyReportEdit", "onDailyReportEdit_", "onSalonFormSubmit", "onSalonFormSubmit_",
    "setupTestEnvironment", "confirmEmailCollectionSetup", "resetEmailCollectionConfirmation", "setupDailyReports", "verifySheetScenarios", "prepareSmokeTest", "diagnoseSalonForms403", "salonDatePlan_", "salonApplyDateMove_", "salonMorningDelivery_", "salonSendReport_", "salonDeliverReport_", "salonPreview_", "salonAccountState_", "salonDigest_", "salonAccountNameFormula_"]) {
    const before = state(env);
    assert.throws(() => invoke(env, source, name, [{ authMode: "FULL", triggerUid: "1", source: {}, functionName: name }]), /RPC非公開/);
    assert.equal(state(env), before);
  }
});

test("旧名の日次トリガーがある保守環境では重複登録せず移行を要求する", () => {
  const prepared = createFakeGoogle(); prepared.setupReady(); prepared.context.setupDailyReports();
  const persisted = prepared.exportPersistentState();
  persisted.triggers.forEach(trigger => { if (["runDailyReports_", "onDailyReportEdit_"].includes(trigger.handler)) trigger.handler = trigger.handler.slice(0, -1); });
  const env = createFakeGoogle({ persisted }); const before = state(env);
  assert.throws(() => env.context.setupDailyReports(), /旧名/);
  assert.equal(state(env), before);
});

test("旧名の送信トリガーがある場合も新しい登録を勝手に追加しない", () => {
  const prepared = createFakeGoogle(); prepared.setupReady();
  const persisted = prepared.exportPersistentState(); persisted.triggers[0].handler = "onSalonFormSubmit";
  const env = createFakeGoogle({ persisted }); const before = state(env);
  assert.throws(() => env.context.salonEnsureSubmitTrigger_(env.state.forms.get(env.properties.getProperty("salon.formId"))), /旧名/);
  assert.equal(state(env), before);
});

test("日付確定の待機中はRPCを増やさず本文とコピーを無効化し、再読込は読取だけ", () => {
  const { env } = fixture(), ui = browser(); ui.requests[0].success(data(env));
  const before = state(env); ui.changeDate("2026-12-09");
  assert.equal(ui.requests.length, 1); assert.equal(state(env), before);
  assert.equal(ui.elements.get("copyButton").disabled, true); assert.equal(ui.elements.get("reportText").textContent, "");
  assert.equal(ui.elements.get("statusText").textContent, "日付変更・再集計待ち");
  ui.click("reloadButton"); assert.equal(ui.requests[1].kind, "read");
  ui.requests[1].success(data(env)); assert.equal(state(env), before);
});

test("Web再集計成功は全文表示・全文コピーを更新し、連打と競合操作を拒否", async () => {
  const { env } = fixture(), ui = browser(), first = data(env); ui.requests[0].success(first);
  ui.click("recalculateButton"); assert.equal(ui.requests[1].kind, "recalculate");
  assert.deepEqual(Object.keys(ui.requests[1].request).sort(), ["businessDate", "snapshot"]);
  assert.equal(ui.elements.get("businessDateInput").disabled, true);
  ui.click("recalculateButton"); ui.click("reloadButton"); assert.equal(ui.requests.length, 2);
  const result = dataAfter(env, ui.requests[1].request); ui.requests[1].success(result);
  assert.equal(ui.elements.get("copyButton").disabled, false);
  await ui.click("copyButton"); assert.deepEqual(ui.copied, [result.report]);
  assert.equal(result.report + "\n", fs.readFileSync("test/expected/case-4.txt", "utf8"));
  assert.equal(ui.registrations.get("recalculateButton:click"), 1);
});
function dataAfter(env, value) { return JSON.parse(JSON.stringify(env.context.recalculateHeadquartersReport(value))); }

test("過去日をWeb再集計した後の再読込は保存済みの過去日を表示する", () => {
  const { env } = fixture(), ui = browser(); ui.requests[0].success(data(env));
  ui.changeDate("2026-12-09"); ui.click("recalculateButton");
  ui.requests[1].success(dataAfter(env, ui.requests[1].request));
  ui.click("reloadButton"); ui.requests[2].success(data(env));
  assert.equal(ui.elements.get("businessDateInput").value, "2026-12-09");
  assert.equal(ui.elements.get("copyButton").disabled, false);
  assert.equal(ui.elements.get("dateWarning").hidden, false);
});

test("再集計通信失敗・タイムアウトは再送せず、遅い成功を採用せず再読込を要求", () => {
  for (const fail of [ui => ui.requests[1].failure(Error("network")), ui => ui.timeout(35000)]) {
    const { env } = fixture(), ui = browser(); ui.requests[0].success(data(env));
    ui.click("recalculateButton"); fail(ui);
    assert.equal(ui.requests.length, 2); assert.equal(ui.elements.get("copyButton").disabled, true);
    assert.equal(ui.elements.get("reportText").textContent, "");
    ui.requests[1].success(data(env)); assert.equal(ui.elements.get("reportText").textContent, "");
    ui.click("recalculateButton"); assert.equal(ui.requests.length, 2);
    ui.click("reloadButton"); assert.equal(ui.requests[2].kind, "read");
    ui.requests[2].success(data(env)); assert.equal(ui.elements.get("copyButton").disabled, false);
  }
});

test("ブラウザーも空欄・不正形式・存在しない日を拒否しサーバーへ送らない", () => {
  const { env } = fixture(), ui = browser(); ui.requests[0].success(data(env));
  for (const value of ["", "2026/12/10", "2026-02-30", "2026-2-1", "2026-12-10T00:00:00Z"]) {
    ui.changeDate(value); ui.click("recalculateButton");
    assert.equal(ui.requests.length, 1); assert.equal(ui.elements.get("copyButton").disabled, true);
  }
  ui.changeDate("2024-02-29"); assert.equal(ui.elements.get("recalculateButton").disabled, false);
});

test("新しい再取得の後に届く再集計応答や対象日不一致の応答で古い本文を復活させない", () => {
  const { env } = fixture(), ui = browser(); ui.requests[0].success(data(env));
  ui.changeDate("2026-12-09"); ui.click("recalculateButton");
  ui.pageshow(true); ui.requests[2].success(data(env));
  const current = ui.elements.get("reportText").textContent;
  ui.requests[1].success({ ...data(env), report: "古い応答" });
  assert.equal(ui.elements.get("reportText").textContent, current);
  ui.click("recalculateButton");
  ui.requests[3].success({ ...data(env), businessDate: "2026-12-08" });
  assert.equal(ui.elements.get("copyButton").disabled, true);
  assert.equal(ui.elements.get("reportText").textContent, "");
});
