"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const os = require("node:os");
const vm = require("node:vm");
const { spawnSync } = require("node:child_process");
const { buildArtifacts } = require("../scripts/build-gas");
const { createFakeGoogle } = require("./helpers/fake-google");
const { createScenario } = require("../samples/scenarios");
const { createSheetScenario } = require("../samples/sheet-scenarios");
const stores = require("../config/stores.json");

const ROOT = path.resolve(__dirname, "..");
const excluded = [
  "salonPreviewSheet_", "salonInitializePreview_", "salonEnsureItems_", "salonEmailInstructions_",
  "salonManagedSheet_", "salonAccountsSheet_", "salonMigrateLegacyForm_", "salonEnsureSubmitTrigger_",
  "setupTestEnvironment", "salonSetup_", "confirmEmailCollectionSetup", "resetEmailCollectionConfirmation",
  "previewReport", "previewFromSheet", "setupDailyReports", "verifySheetScenarios", "prepareSmokeTest",
  "verifySmokeTest", "headers", "previewFromRows", "salonInitMaster_", "salonSeedStores_",
  "salonMigrateStores_", "salonUpgradeLabel_", "migrateStoreMaster", "installSampleStores"
];
const handlers = ["onSalonFormSubmit_", "runDailyReports_", "onDailyReportEdit_"];
const directory = maintenance => maintenance ? "apps-script-maintenance" : "apps-script";
const code = maintenance => fs.readFileSync(path.join(ROOT, directory(maintenance), "Code.gs"), "utf8");
const names = source => [...source.matchAll(/\bfunction\s+(\w+)\s*\(/g)].map(match => match[1]);
const plain = value => JSON.parse(JSON.stringify(value));
function compile(maintenance) {
  const context = vm.createContext({});
  vm.runInContext(code(maintenance), context);
  return context;
}
function preview(env) {
  return env.state.spreadsheets.get(env.properties.getProperty("salon.spreadsheetId"))
    .sheets.find(sheet => String(sheet.id) === env.properties.getProperty("salon.previewSheetId"));
}
function edit(env, cell, value) {
  const sheet = preview(env), range = sheet.getRange(cell);
  range.setValue(value);
  return env.context.onDailyReportEdit_({ source: sheet.getParent(), range, value: value === true ? "TRUE" : String(value) });
}
function fields(record) {
  return { businessDate: record.businessDate, salesYen: record.salesYen, visitors: record.visitors,
    sameDayCancellations: record.sameDayCancellations, notes: record.notes };
}
// この関数から持ち出すのは構造化クローン可能な永続データだけ。保守VMは返さない。
function preparedData({ confirmed = true } = {}) {
  const env = createFakeGoogle({ maintenance: true });
  if (confirmed) env.setupReady(); else {env.context.setupTestEnvironment();env.context.installSampleStores();}
  env.context.setupDailyReports();
  const sheet = preview(env);
  sheet.id = 0;
  env.properties.setProperty("salon.previewSheetId", "0");
  stores.forEach((store, index) => env.accountsSheet().getRange(index + 2, 3).setValue(`staff-${index}@example.test`));
  env.accountsSheet().getRange(14, 1, 1, 3).setValues([[stores[0].id, stores[0].name, "second@example.test"]]);
  return env.exportPersistentState();
}
function fresh(maintenance = false, data = preparedData()) {
  const env = createFakeGoogle({ maintenance, persisted: data });
  env.state.now = Date.parse("2026-12-11T08:40:00+09:00");
  return env;
}
function assertNoMaintenance(env) {
  for (const name of excluded.slice(0, 18)) assert.equal(typeof env.context[name], "undefined", name);
  assert.equal(env.context.SalonSheetVerification, undefined);
  assert.equal(env.context.SalonVerificationCases, undefined);
  assert.equal(env.context.SalonSheetAdapter.headers, undefined);
  assert.equal(env.context.SalonSheetAdapter.previewFromRows, undefined);
}

const accountFunctions = ["validateChange", "salonDigest_", "salonAccountNameFormula_", "salonAccountState_", "getStoreAccounts", "saveStoreAccount"];
const historyFunctions = ["salonHistoryRecords_","salonHistoryKey_","salonHistoryDay_","salonHistoryWarning_","salonHistoryTime_","salonHistoryWeek_","salonHistoryDetail_","salonHistoryEnvironment_","getResponseHistory","setResponseCancellation",
  "salonDateLedger_","salonApplyDateMove_","salonDateCandidates_","salonDateImpact_","salonDatePlan_",
  "previewBusinessDateChange","saveBusinessDateChange","requireValid","impacts"];
function checkAccountFunctions(declared, originalCount) {
  const dynamic=["salonEditorVersion_","salonInvalidateStores_","salonProtectedStores_","salonDeleteStore_","salonBatchMaster_","shortName","businessDay","displayName","compileTimeline","effective","salonMaster_","salonStoresOn_","salonWriteChanges_","salonStoreView_","saveStoreChange"];
  if(originalCount===68) dynamic.push("salonUpgradeLabel_","salonMigrateStores_","salonInitMaster_","salonSeedStores_","migrateStoreMaster","installSampleStores");
  for (const name of dynamic) assert.equal(declared.filter(n=>n===name).length,1,name);
  declared=declared.filter(n=>!dynamic.includes(n));
  const csv = ["salonCsvDays_", "salonCsvMonthly_", "salonCsvContacts_", "salonCsvTotals_",
    "salonCsvRows_", "salonCsvField_", "exportHistoryCsv"];
  for (const name of csv) assert.equal(declared.filter(n => n === name).length, 1, name);
  declared = declared.filter(n => !csv.includes(n));
  const delivery = ["salonSendRows_", "salonSendStatus_", "salonSendTime_", "salonDeliverReport_", "salonSendReport_",
    "sendChatworkReport", "salonMorningDelivery_", "salonRoomLabel_", "salonChatworkSettings_",
    "getChatworkSettings", "saveChatworkSettings", "salonSendErrorLabel_", "getChatworkHistory"];
  for (const name of delivery) assert.equal(declared.filter(n => n === name).length, 1, name);
  declared = declared.filter(n => !delivery.includes(n));
  for (const name of historyFunctions) assert.equal(declared.filter(n => n === name).length, 1, name);
  declared = declared.filter(n => !historyFunctions.includes(n));
  for (const name of accountFunctions) assert.equal(declared.filter(n => n === name).length, 1, name);
  assert.equal(declared.filter(n => !accountFunctions.includes(n)).length, originalCount);
}

test("運用版は従来48関数とアカウント関連6関数・回答履歴関数を持ち、指定26関数・検証データ・期待文を含まない", () => {
  const source = code(false), declared = names(source), context = compile(false);
  checkAccountFunctions(declared, 48);
  for (const local of ["requireValid", "impacts"]) assert.equal(typeof context[local], "undefined");
  assert.equal(new Set(declared).size, declared.length);
  for (const name of excluded) assert.ok(!declared.includes(name), name);
  assert.doesNotMatch(source, /SalonDemo|salon-01|サロンこもれび|migrateStoreMaster|installSampleStores|SalonVerificationCases|SalonSheetVerification|sample-2026|検証_ケース/);
  for (let number = 1; number <= 4; number++) {
    const expected = fs.readFileSync(path.join(ROOT, `test/expected/case-${number}.txt`), "utf8");
    assert.ok(!source.includes(JSON.stringify(expected)), "固定期待文を埋め込まない");
  }
  assertNoMaintenance({ context });
  for (const name of handlers) assert.equal(typeof context[name], "function");
});

test("保守検証版は従来68関数・追加6関数・回答履歴関数と4ケースを持ち、両版の全公開定義が初期化可能で重複しない", () => {
  const operation = compile(false), maintenance = compile(true), declared = names(code(true));
  checkAccountFunctions(declared, 68);
  for (const local of ["requireValid", "impacts"]) assert.equal(typeof maintenance[local], "undefined");
  assert.equal(new Set(declared).size, declared.length);
  for (const name of excluded) assert.ok(declared.includes(name), name);
  for (const [name, value] of Object.entries(operation).filter(([, value]) => typeof value === "function")) {
    assert.equal(String(maintenance[name]), String(value), name + "は同じ実装");
  }
  for (const namespace of ["SalonDailyReport", "SalonSheetAdapter", "SalonAccounts","StoreTimeline"]) {
    for (const [name, value] of Object.entries(operation[namespace]).filter(([, value]) => typeof value === "function")) {
      assert.equal(String(maintenance[namespace][name]), String(value), namespace + "." + name);
    }
  }
  assert.equal(maintenance.SalonVerificationCases.length, 4);
  assert.equal(typeof maintenance.SalonSheetVerification.headers, "function");
  assert.equal(typeof maintenance.SalonSheetVerification.previewFromRows, "function");
  assert.equal(maintenance.SalonSheetAdapter.headers, undefined);
  for (const flag of [false, true]) {
    assert.doesNotMatch(code(flag), /SALON403|diagnoseSalonForms403|salon403\w+_|UrlFetchApp|forms\.googleapis\.com/);
    for (const value of Object.values(compile(flag))) assert.notEqual(value, undefined);
  }
});

test("運用版の生成はサンプル・固定期待文・保守検証ソースを読み込まない", () => {
  const script = `
    const fs = require('fs'), path = require('path');
    const read = fs.readFileSync;
    fs.readFileSync = function(file, ...args) {
      const f = String(file).split(path.sep).join('/');
      if (['/samples/', '/test/expected/', '/src/sheet-verification', '/gas/maintenance', '/gas/verification', '/gas/chatwork-test', '/diagnostics/'].some(part => f.includes(part))) throw Error('不要な読込: ' + f);
      return read.call(this, file, ...args);
    };
    const files = require('./scripts/build-gas').buildArtifacts();
    if (!files['Code.gs'] || Object.keys(require.cache).some(f => /samples/.test(f))) throw Error('不要な依存');
  `;
  const result = spawnSync(process.execPath, ["-e", script], { cwd: ROOT, encoding: "utf8", windowsHide: true, timeout: 10000 });
  assert.equal(result.error, undefined);
  assert.equal(result.status, 0, result.stderr);
});

test("両出力は正本と一致し、HTML/CSS/JS・4権限・通信処理が共通で固定文試験は保守版だけに含める", () => {
  for (const maintenance of [false, true]) {
    for (const [name, expected] of Object.entries(buildArtifacts({ maintenance }))) {
      assert.equal(fs.readFileSync(path.join(ROOT, directory(maintenance), name), "utf8"), expected);
    }
  }
  const operation = buildArtifacts(), maintenance = buildArtifacts({ maintenance: true });
  assert.equal(operation["Headquarters.html"], maintenance["Headquarters.html"]);
  assert.equal(operation["appsscript.json"], maintenance["appsscript.json"]);
  const gas = name => fs.readFileSync(path.join(ROOT, "gas", name), "utf8").replace(/\r\n/g, "\n");
  assert.equal(operation["Chatwork.gs"], gas("chatwork.js"));
  assert.equal(maintenance["Chatwork.gs"], gas("chatwork.js") + "\n" + gas("chatwork-test.js"));
  for (const files of [operation, maintenance]) {
    const all = names(files["Code.gs"] + files["Chatwork.gs"]);
    assert.equal(all.length, new Set(all).size);
    assert.ok(!all.includes("runChatworkTest"));
  }
  assert.deepEqual(JSON.parse(buildArtifacts()["appsscript.json"]).dependencies.enabledAdvancedServices,
    [{userSymbol:"Sheets",serviceId:"sheets",version:"v4"}]);
  assert.deepEqual(JSON.parse(buildArtifacts()["appsscript.json"]).oauthScopes,
    ["https://www.googleapis.com/auth/forms", "https://www.googleapis.com/auth/script.scriptapp", "https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/script.external_request"]);
});

test("実生成を交互に繰り返しても他方を変更せず、両版のcheckが成功する", () => {
  const temporaryRoot = fs.realpathSync(os.tmpdir());
  const temporary = fs.mkdtempSync(path.join(temporaryRoot, "salon-profile-build-"));
  try {
    for (const folder of ["src", "samples", "config", "gas", "web", "scripts", "test/expected"]) {
      fs.cpSync(path.join(ROOT, folder), path.join(temporary, folder), { recursive: true });
    }
    const execute = args => {
      const result = spawnSync(process.execPath, ["scripts/build-gas.js", ...args], {
        cwd: temporary, encoding: "utf8", windowsHide: true, timeout: 10000
      });
      assert.equal(result.error, undefined);
      assert.equal(result.status, 0, result.stderr);
    };
    const snapshot = maintenance => Object.fromEntries(fs.readdirSync(path.join(temporary, directory(maintenance))).map(name =>
      [name, fs.readFileSync(path.join(temporary, directory(maintenance), name), "utf8")]));
    execute([]); execute(["--maintenance"]);
    const operation = snapshot(false), maintenance = snapshot(true);
    execute([]); assert.deepEqual(snapshot(true), maintenance); assert.deepEqual(snapshot(false), operation);
    execute(["--maintenance"]); assert.deepEqual(snapshot(false), operation); assert.deepEqual(snapshot(true), maintenance);
    execute(["--check"]); execute(["--maintenance", "--check"]);
  } finally {
    // 削除するのはこの試験で作った一時ディレクトリだけ。
    assert.equal(path.dirname(fs.realpathSync(temporary)), temporaryRoot);
    fs.rmSync(temporary, { recursive: true, force: true });
  }
});

test("永続データだけから新しい運用VMを作り、保守関数や旧APIオブジェクトを引き継がない", () => {
  const data = preparedData(), env = fresh(false, data);
  assert.deepEqual(Object.keys(data).sort(), ["forms", "properties", "spreadsheets", "triggers"]);
  assert.deepEqual(env.exportPersistentState(), data);
  assertNoMaintenance(env);
  assert.equal(preview(env).getSheetId(), 0);
  assert.equal(env.state.triggers.length, 3);
  assert.deepEqual(env.state.triggers.map(t => t.getHandlerFunction()).sort(), handlers.slice().sort());
  assert.equal(env.state.writes.length, 0);
  assert.equal(env.state.logs.length, 0);
  assert.equal(env.context.doGet().content, fs.readFileSync(path.join(ROOT, "apps-script/Headquarters.html"), "utf8"));
  const second = fresh(false, data);
  env.accountsSheet().getRange(2, 3).setValue("changed@example.test");
  assert.equal(second.accountsSheet().getRange(2, 3).getValue(), "staff-0@example.test");
  assert.deepEqual(second.exportPersistentState(), data);
});

test("運用版は回答シートIDが未保存でも既存連携を取得し、回答先を重複作成しない", () => {
  const env = fresh(), original = env.properties.getProperty("salon.responseSheetId");
  const before = env.exportPersistentState();
  env.properties.setProperty("salon.responseSheetId", "");
  env.context.onSalonFormSubmit_(env.makeEvent(fields(createScenario(1)[0]), "staff-0@example.test",
    new Date("2026-12-10T20:00:00+09:00"), "existing-destination"));
  assert.equal(env.properties.getProperty("salon.responseSheetId"), original);
  assert.equal(env.state.destinations, 1);
  assert.equal(env.state.forms.size, before.forms.length);
  assert.equal(preview(env).getParent().sheets.length, before.spreadsheets[0].sheets.length);
  assert.equal(env.savedSheet().getRange(2, 6).getValue(), "照合済み");
  assert.match(env.context.runDailyReports_(), /提出店舗数：1／12店舗/);
});

test("運用版も対象外フォーム・他シート・無関係セル・チェック解除を処理しない", () => {
  const env = fresh(), sheet = preview(env), ss = sheet.getParent();
  const other = ss.insertSheet("無関係"); other.getRange("C7").insertCheckboxes().setValue(true);
  const before = env.exportPersistentState();
  const event = env.makeEvent(fields(createScenario(1)[0]), "staff-0@example.test");
  event.source = { getId: () => "対象外フォーム" };
  assert.throws(() => env.context.onSalonFormSubmit_(event), /対象フォーム/);
  for (const event of [
    { source: ss, range: other.getRange("C7"), value: "TRUE" },
    { source: ss, range: sheet.getRange("C3"), value: "TRUE" },
    { source: ss, range: sheet.getRange("C7"), value: "FALSE" },
    { source: { getId: () => "別ファイル" }, range: sheet.getRange("C7"), value: "TRUE" }
  ]) env.context.onDailyReportEdit_(event);
  assert.deepEqual(env.exportPersistentState(), before);
  assert.equal(env.state.locks, 0);
});

for (const maintenance of [false, true]) {
  for (const number of [1, 2, 3, 4]) test(`${directory(maintenance)}単独：新形式4ケース${number}を保存・自動/C7集計・Web読取し元期待文と全文一致`, () => {
    const env = fresh(maintenance), records = createScenario(number);
    if (!maintenance) assertNoMaintenance(env);
    for (const record of records) {
      const index = stores.findIndex(store => store.id === record.storeId);
      env.submitForm(fields(record), `staff-${index}@example.test`, new Date(record.submittedAt), record.id);
    }
    const before = env.savedSheet().getDataRange().getValues();
    assert.equal(before.length - 1, number === 2 ? 11 : number === 4 ? 13 : 12);
    const expected = fs.readFileSync(path.join(ROOT, `test/expected/case-${number}.txt`), "utf8");
    assert.equal(env.context.runDailyReports_() + "\n", expected);
    assert.equal(preview(env).getRange("C4").getValue(), "2026-12-10");
    const result = env.context.SalonDailyReport.aggregateDailyReports({ stores: env.context.salonStoresOn_("2026-12-10"),
      submissions: env.context.SalonAccounts.savedRowsToSubmissions(before, env.context.salonStoresOn_("2026-12-10")), targetDate: "2026-12-10" });
    const totals = [[120000, 240, 12], [110000, 220, 11], [110000, 220, 11], [122000, 242, 11]][number - 1];
    assert.deepEqual(plain(result.totals), { salesYen: totals[0], visitors: totals[1], sameDayCancellations: totals[2] });
    assert.equal(result.submittedCount, number === 2 ? 11 : 12);
    assert.equal(result.selectedSubmissions.length, number === 2 ? 11 : 12);
    for (let repeat = 0; repeat < 2; repeat++) {
      assert.equal(edit(env, "C7", true) + "\n", expected);
      assert.equal(preview(env).getRange("C7").getValue(), false);
    }
    assert.equal(env.context.getHeadquartersPreview().report + "\n", expected);
    assert.equal(env.context.getHeadquartersPreview().canCopy, true);
    assert.deepEqual(env.savedSheet().getDataRange().getValues(), before);
    assert.equal(env.state.locks, 0);
    assert.equal(env.state.apiCalls.length, 0);
  });
}

test("運用版はC4変更後に旧本文を消し、過去日C7再集計と翌朝の前日復帰ができる", () => {
  const env = fresh(), record = createScenario(1)[0];
  env.submitForm(fields(record), "staff-0@example.test", new Date(record.submittedAt));
  const original = env.context.runDailyReports_();
  edit(env, "C4", "2026-12-09");
  assert.equal(preview(env).getRange("C5").getValue(), "日付変更・再集計待ち");
  assert.equal(preview(env).getRange("C6").getValue(), "");
  assert.ok(!preview(env).getRange("B8").getValue().includes(original));
  assert.equal(env.context.getHeadquartersPreview().canCopy, false);
  edit(env, "C7", true);
  const past = env.context.getHeadquartersPreview();
  assert.equal(past.canCopy, true); assert.ok(past.warning); assert.equal(past.businessDate, "2026-12-09");
  assert.equal(env.context.runDailyReports_(), original);
  assert.equal(preview(env).getRange("C4").getValue(), "2026-12-10");
});

test("運用版の集計失敗は本文とコピーを無効化し、C7解除後に修正して再操作できる", () => {
  const env = fresh(); env.context.runDailyReports_();
  for (const value of ["", "不正", "2026-02-30"]) {
    edit(env, "C4", value);
    assert.throws(() => edit(env, "C7", true), /営業日/);
    assert.equal(preview(env).getRange("C5").getValue(), "集計失敗");
    assert.equal(preview(env).getRange("C7").getValue(), false);
    assert.equal(preview(env).getRange("C6").getValue(), "");
    const blocked = env.context.getHeadquartersPreview();
    assert.equal(blocked.canCopy, false); assert.equal(blocked.report, "");
  }
  edit(env, "C4", "2026-12-10"); edit(env, "C7", true);
  assert.equal(env.context.getHeadquartersPreview().canCopy, true);
  assert.equal(env.state.locks, 0);
});

test("運用版は別担当者の訂正・0への訂正と回答ID再処理を正しく扱う", () => {
  const env = fresh(), record = createScenario(1)[0];
  const first = env.submitForm(fields(record), "staff-0@example.test", new Date(record.submittedAt), "first");
  env.context.onSalonFormSubmit_(first);
  assert.equal(env.savedSheet().getLastRow(), 2);
  env.submitForm({ ...fields(record), salesYen: 12000, visitors: 22, sameDayCancellations: 0, notes: "訂正後" },
    "second@example.test", new Date("2026-12-11T08:10:00+09:00"), "second");
  let message = env.context.runDailyReports_();
  assert.match(message, /提出店舗数：1／12店舗/); assert.match(message, /12,000円/); assert.match(message, /22人/);
  assert.match(message, /当日キャンセル件数：0件/); assert.match(message, /訂正後/); assert.doesNotMatch(message, /タオル/);
  env.submitForm({ ...fields(record), salesYen: 0, visitors: 0, sameDayCancellations: 0, notes: "ゼロ訂正" },
    "staff-0@example.test", new Date("2026-12-11T08:30:00+09:00"), "zero");
  message = edit(env, "C7", true);
  assert.match(message, /提出店舗数：1／12店舗/); assert.match(message, /売上金額（税込）：0円/);
  assert.match(message, /来店客数：0人/); assert.match(message, /ゼロ訂正/); assert.doesNotMatch(message, /訂正後/);
  assert.equal(env.savedSheet().getLastRow() - 1, 3);
  assert.equal(env.context.getHeadquartersPreview().report, message);
});

test("運用版は未登録・複数店舗・確認前の遅延回答を要確認で残して集計しない", () => {
  const env = fresh(), record = createScenario(1)[0];
  env.accountsSheet().getRange(15, 1, 1, 3).setValues([[stores[1].id, stores[1].name, "staff-0@example.test"]]);
  env.submitForm(fields(record), "unknown@example.test", new Date(record.submittedAt), "unknown");
  env.submitForm(fields(record), "staff-0@example.test", new Date(record.submittedAt), "ambiguous");
  const approval = JSON.parse(env.properties.getProperty("salon.emailApproval"));
  env.submitForm(fields(record), "staff-1@example.test", new Date(approval.confirmedAt), "delayed");
  const rows = env.savedSheet().getDataRange().getValues().slice(1);
  assert.equal(rows.length, 3);
  for (const row of rows) { assert.equal(row[3], ""); assert.equal(row[5], "要確認"); }
  assert.match(env.context.runDailyReports_(), /提出店舗数：0／12店舗/);
});

test("管理者未確認の永続状態を運用版へ渡しても勝手に確認済みにしない", () => {
  const env = fresh(false, preparedData({ confirmed: false }));
  env.submitForm(fields(createScenario(1)[0]), "staff-0@example.test", new Date("2026-12-10T20:00:00+09:00"));
  assert.equal(env.properties.getProperty("salon.emailApproval"), null);
  assert.equal(env.savedSheet().getRange(2, 6).getValue(), "要確認");
  assert.match(env.context.runDailyReports_(), /提出店舗数：0／12店舗/);
});

test("運用版の収集停止で確認を失効し、保守版で再確認しても過去の要確認を採用しない", () => {
  let env = fresh(); const record = createScenario(1)[0];
  const form = env.state.forms.get(env.properties.getProperty("salon.formId"));
  form.emailCollectionType = "DO_NOT_COLLECT";
  env.submitForm(fields(record), "staff-0@example.test", new Date("2026-12-11T08:00:00+09:00"), "stopped");
  assert.equal(env.properties.getProperty("salon.emailApproval"), null);
  form.emailCollectionType = "VERIFIED";
  env.submitForm(fields(record), "staff-0@example.test", new Date("2026-12-11T08:10:00+09:00"), "resumed");
  assert.match(env.context.runDailyReports_(), /提出店舗数：0／12店舗/);
  const maintenance = fresh(true, env.exportPersistentState());
  maintenance.context.confirmEmailCollectionSetup();
  env = fresh(false, maintenance.exportPersistentState());
  assertNoMaintenance(env);
  assert.match(env.context.runDailyReports_(), /提出店舗数：0／12店舗/);
  env.submitForm(fields(record), "staff-0@example.test", new Date("2026-12-11T08:50:00+09:00"), "after-confirmation");
  assert.match(env.context.runDailyReports_(), /提出店舗数：1／12店舗/);
  assert.equal(env.savedSheet().getLastRow() - 1, 3);
  assert.equal(env.savedSheet().getRange(2, 6).getValue(), "要確認");
  assert.equal(env.savedSheet().getRange(3, 6).getValue(), "要確認");
});

test("旧回答と新訂正を混在集計し、運用→保守の初期設定再実行でも全資産を保持する", () => {
  let env = fresh();
  const ss = preview(env).getParent();
  const legacy = env.context.FormApp.create("旧フォーム");
  legacy.addTextItem().setTitle("旧回答の保全用");
  legacy.setDestination("SPREADSHEET", ss.getId());
  const legacySheet = ss.sheets.find(sheet => sheet.formUrl === legacy.getPublishedUrl());
  const rows = createSheetScenario(1);
  legacySheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  env.properties.setProperty("salon.legacyFormId", legacy.getId());
  env.properties.setProperty("salon.legacyResponseSheetId", String(legacySheet.id));
  const record = createScenario(4).at(-1);
  env.submitForm(fields(record), "second@example.test", new Date(record.submittedAt));
  const expected = fs.readFileSync(path.join(ROOT, "test/expected/case-4.txt"), "utf8");
  assert.equal(env.context.runDailyReports_() + "\n", expected);
  const data = env.exportPersistentState();
  env = fresh(true, data);
  const before = env.exportPersistentState();
  env.context.setupTestEnvironment(); env.context.setupDailyReports();
  env.context.setupTestEnvironment(); env.context.setupDailyReports();
  assert.deepEqual(env.exportPersistentState(), before);
  assert.equal(env.state.forms.size, 2); assert.equal(env.state.triggers.length, 3);
  assert.equal(env.context.previewFromSheet() + "\n", expected);
  const results = env.context.verifySheetScenarios();
  assert.equal(results.length, 4);
  results.forEach((result, index) => assert.equal(result.message + "\n", fs.readFileSync(path.join(ROOT, `test/expected/case-${index + 1}.txt`), "utf8")));
  const operation = fresh(false, env.exportPersistentState());
  assertNoMaintenance(operation);
  assert.equal(operation.context.runDailyReports_() + "\n", expected);
  assert.deepEqual(operation.state.spreadsheets.get(ss.id).sheets.find(sheet => sheet.id === legacySheet.id).getDataRange().getValues(), rows);
});

for (const [now, yesterday] of [["2026-03-01T08:10:00+09:00", "2026-02-28"],
  ["2027-01-01T08:10:00+09:00", "2026-12-31"], ["2024-03-01T08:10:00+09:00", "2024-02-29"]]) {
  test(`運用版だけで日本時間の前日を計算する：${now}`, () => {
    const env = fresh(); env.state.now = Date.parse(now);
    env.context.runDailyReports_();
    assert.equal(preview(env).getRange("C4").getValue(), yesterday);
    assert.equal(env.context.getHeadquartersPreview().businessDate, yesterday);
  });
}
