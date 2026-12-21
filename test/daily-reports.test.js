"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const stores = require("../config/stores.json");
const { createFakeGoogle } = require("./helpers/fake-google");
const { createSheetScenario } = require("../samples/sheet-scenarios");

function ready(setup = true) {
  const env = createFakeGoogle();
  env.setupReady();
  const ss = env.state.spreadsheets.get(env.properties.getProperty("salon.spreadsheetId"));
  const sheet = ss.getSheets().find(s => String(s.id) === env.properties.getProperty("salon.previewSheetId"));
  // 実機の本部報告プレビューと同じID。0が欠落扱いされる実装ならここから失敗する。
  sheet.id = 0;
  env.properties.setProperty("salon.previewSheetId", "0");
  env.state.now = Date.parse("2026-12-14T08:40:00+09:00");
  env.accountsSheet().getRange(2, 3).setValue("aoba@example.test");
  env.accountsSheet().getRange(14, 1, 1, 3).setValues([[stores[0].id, stores[0].name, "aoba-second@example.test"]]);
  if (setup) env.context.setupDailyReports();
  return { env, ss, sheet };
}

function edit(fixture, reference, value, options = {}) {
  const { env, ss, sheet } = fixture;
  const range = (options.sheet || sheet).getRange(reference);
  if (!reference.includes(":")) range.setValue(value);
  return env.context.onDailyReportEdit_({ source: options.source || ss, range,
    value: typeof value === "boolean" ? String(value).toUpperCase() : value });
}

function fields(salesYen = "10000", visitors = "20", sameDayCancellations = "1", notes = "初回の連絡") {
  return { businessDate: "2026-12-13", salesYen, visitors, sameDayCancellations, notes };
}

function submit(env, corrected = false) {
  return env.submitForm(corrected ? fields("12000", "22", "0", "訂正後の連絡") : fields(),
    corrected ? "aoba-second@example.test" : "aoba@example.test",
    new Date(corrected ? "2026-12-14T08:20:00+09:00" : "2026-12-13T20:00:00+09:00"), corrected ? "correction" : "first");
}

const correctedReport = [
  "サロン12店舗 日報集計", "対象日：2026-12-13", "提出店舗数：1／12店舗",
  "未提出店舗：" + stores.slice(1).map(store => store.name).join("、"), "", "提出済み店舗の合計",
  "売上金額（税込）：12,000円", "来店客数：22人", "当日キャンセル件数：0件", "",
  "本部への連絡事項", "・" + stores[0].name + "：訂正後の連絡"
].join("\n");

test("日次初期設定はID0の既存プレビューにB7/C7を追加し、8時台JSTと編集の2トリガーを登録する", () => {
  const f = ready(false), { env, sheet, ss } = f;
  const formTrigger = env.state.triggers[0];
  const properties = JSON.stringify([...env.state.properties]);
  const saved = JSON.stringify(env.savedSheet().getDataRange().getValues());
  const form = [...env.state.forms.values()][0];
  const items = JSON.stringify(form.items);
  sheet.getRange("B8").setValue("既存の報告"); sheet.getRange("C6").setValue("既存の生成日時");
  const info = env.context.setupDailyReports();
  env.context.setupDailyReports(); env.context.setupDailyReports();
  assert.equal(info.previewUrl, ss.getUrl() + "#gid=0");
  assert.equal(sheet.getRange("B7").getValue(), "再集計");
  assert.equal(sheet.getRange("C7").isChecked(), false);
  assert.equal(sheet.getRange("B8").getValue(), "既存の報告");
  assert.equal(sheet.getRange("C6").getValue(), "既存の生成日時");
  assert.equal(env.state.triggers.length, 3); assert.equal(env.state.triggers[0], formTrigger);
  const daily = env.state.triggers.find(t => t.getHandlerFunction() === "runDailyReports_");
  assert.deepEqual(daily.schedule, { hour: 8, days: 1, timeZone: "Asia/Tokyo" });
  assert.equal(daily.getEventType(), "CLOCK");
  const onEdit = env.state.triggers.find(t => t.getHandlerFunction() === "onDailyReportEdit_");
  assert.equal(onEdit.getTriggerSourceId(), ss.getId()); assert.equal(onEdit.getEventType(), "ON_EDIT");
  assert.equal(JSON.stringify([...env.state.properties]), properties);
  assert.equal(JSON.stringify(env.savedSheet().getDataRange().getValues()), saved);
  assert.equal(JSON.stringify(form.items), items); assert.equal(env.state.locks, 0);
});

test("B7/C7の別用途・数式・独自チェックボックス・結合は上書きせず、トリガーも増やさない", () => {
  for (const occupy of [
    s => s.getRange("B7").setValue("別用途"), s => s.getRange("C7").setValue("既存入力"),
    s => s.getRange("B7").setFormula('=""'), s => s.getRange("C7").setFormula('=""'),
    s => s.getRange("C7").insertCheckboxes(), s => s.getRange("B7:C7").merge(),
    s => { s.getRange("B7").setValue("再集計"); s.getRange("C7").setValue(false).setDataValidation({ getCriteriaType: () => "CHECKBOX", getCriteriaValues: () => ["yes", "no"] }); }
  ]) {
    const { env, sheet } = ready(false); occupy(sheet);
    const cells = JSON.stringify([...sheet.cells]), formulas = JSON.stringify([...sheet.formulas]);
    assert.throws(() => env.context.setupDailyReports(), /別用途/);
    assert.equal(JSON.stringify([...sheet.cells]), cells); assert.equal(JSON.stringify([...sheet.formulas]), formulas);
    assert.equal(env.state.triggers.length, 1); assert.equal(env.state.locks, 0);
  }
});

test("既存の日次用トリガーが重複・別対象・別種なら、削除やUI書込をせず停止する", () => {
  for (const kind of ["duplicate", "wrongSource", "wrongType"]) {
    const { env, sheet } = ready(false);
    const trigger = { getHandlerFunction: () => kind === "duplicate" ? "runDailyReports_" : "onDailyReportEdit_",
      getEventType: () => kind === "duplicate" ? "CLOCK" : "ON_EDIT",
      getTriggerSource: () => kind === "wrongType" ? "FORMS" : kind === "duplicate" ? "CLOCK" : "SPREADSHEETS",
      getTriggerSourceId: () => "other-spreadsheet" };
    env.state.triggers.push(trigger); if (kind === "duplicate") env.state.triggers.push(trigger);
    const before = env.state.triggers.slice();
    assert.throws(() => env.context.setupDailyReports(), /トリガー/);
    assert.deepEqual(env.state.triggers, before); assert.equal(sheet.getRange("B7").getValue(), "");
  }
});

test("実行時間の正本は1定数で、設定値をトリガーに使い、不正値では書き込まない", () => {
  const { env } = ready(false); env.context.SALON_DAILY_HOUR_ = 9;
  env.context.setupDailyReports();
  assert.equal(env.state.triggers.find(t => t.getHandlerFunction() === "runDailyReports_").schedule.hour, 9);
  const invalid = ready(false); invalid.env.context.SALON_DAILY_HOUR_ = 24;
  assert.throws(() => invalid.env.context.setupDailyReports(), /時刻/);
  assert.equal(invalid.sheet.getRange("B7").getValue(), ""); assert.equal(invalid.env.state.triggers.length, 1);
});

for (const [now, expected] of [
  ["2026-12-13T23:40:00Z", "2026-12-13"],
  ["2026-03-01T08:10:00+09:00", "2026-02-28"],
  ["2027-01-01T08:10:00+09:00", "2026-12-31"],
  ["2024-03-01T08:10:00+09:00", "2024-02-29"],
  ["2026-05-01T08:10:00+09:00", "2026-04-30"]
]) test(`自動集計は日本時間の前日を使う：${now} → ${expected}`, () => {
  const { env, sheet } = ready(); env.state.now = Date.parse(now);
  sheet.getRange("C4").setValue("2020-01-01");
  const report = env.context.runDailyReports_();
  assert.equal(sheet.getRange("C4").getValue(), expected); assert.match(report, new RegExp("対象日：" + expected));
  assert.equal(sheet.getRange("C5").getValue(), "生成済み（自動集計）");
  assert.notEqual(sheet.getRange("C6").getValue(), ""); assert.equal(env.state.locks, 0);
});

test("青葉店12/13の初回・8時過ぎの別担当者訂正を、実行時点の最新1件として自動集計する", () => {
  const { env, sheet } = ready(); submit(env); submit(env, true);
  assert.equal(stores[0].name, "サロンこもれび 青葉店");
  const submissions = env.context.SalonAccounts.savedRowsToSubmissions(env.savedSheet().getDataRange().getValues(), stores);
  const result = env.context.SalonDailyReport.aggregateDailyReports({ stores, submissions, targetDate: "2026-12-13" });
  assert.equal(result.submittedCount, 1); assert.equal(result.missingStores.length, 11);
  assert.equal(JSON.stringify(result.totals), JSON.stringify({ salesYen: 12000, visitors: 22, sameDayCancellations: 0 }));
  assert.equal(result.selectedSubmissions.length, 1); assert.match(result.selectedSubmissions[0].id, /correction$/);
  assert.equal(result.contacts.length, 1); assert.equal(result.contacts[0].storeName, stores[0].name);
  assert.equal(result.contacts[0].text, "訂正後の連絡");
  const before = JSON.stringify(env.savedSheet().getDataRange().getValues());
  assert.equal(env.context.runDailyReports_(), correctedReport);
  assert.equal(sheet.getRange("B8").getValue(), correctedReport);
  assert.equal(env.savedSheet().getLastRow(), 3);
  assert.equal(JSON.stringify(env.savedSheet().getDataRange().getValues()), before);
  assert.equal(sheet.getRange("C6").getValue(), "2026-12-14 08:40:00");
});

test("過去日の日付セル指定・同一日の繰り返し再集計が可能で、毎回チェックを解除する", () => {
  const f = ready(), { env, sheet } = f; submit(env); submit(env, true);
  edit(f, "C4", new Date("2026-12-13T00:00:00+09:00"));
  assert.equal(edit(f, "C7", true), correctedReport);
  assert.equal(sheet.getRange("C7").isChecked(), false);
  assert.equal(sheet.getRange("C5").getValue(), "生成済み（手動再集計）");
  const firstTime = sheet.getRange("C6").getValue(); env.state.now += 60000;
  assert.equal(edit(f, "C7", true), correctedReport);
  assert.notEqual(sheet.getRange("C6").getValue(), firstTime); assert.equal(sheet.getRange("C7").isChecked(), false);
  assert.equal(env.state.locks, 0);
});

test("手動で過去日を集計しても翌朝は前日分に戻り、自動・手動で同じ報告になる", () => {
  const f = ready(), { env, sheet } = f; submit(env); submit(env, true);
  edit(f, "C4", "2026-12-01"); assert.match(edit(f, "C7", true), /対象日：2026-12-01/);
  const automatic = env.context.runDailyReports_();
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-13");
  assert.equal(edit(f, "C7", true), automatic); assert.equal(automatic, correctedReport);
});

test("訂正到着後の再集計は旧連絡を除き、0への訂正も提出済みとして履歴を保持する", () => {
  const f = ready(), { env, sheet } = f; submit(env);
  edit(f, "C4", "2026-12-13"); assert.match(edit(f, "C7", true), /10,000円/);
  submit(env, true); assert.equal(edit(f, "C7", true), correctedReport);
  env.submitForm(fields("0", "0", "0", ""), "aoba@example.test", new Date("2026-12-14T08:30:00+09:00"), "zero-correction");
  const report = edit(f, "C7", true);
  assert.match(report, /提出店舗数：1／12店舗/); assert.match(report, /売上金額（税込）：0円\n来店客数：0人\n当日キャンセル件数：0件/);
  assert.doesNotMatch(report.split("\n").find(s => s.startsWith("未提出店舗：")), /青葉店/);
  assert.doesNotMatch(report, /初回の連絡|訂正後の連絡/); assert.equal(env.savedSheet().getLastRow(), 4);
  assert.equal(sheet.getRange("C7").getValue(), false);
});

test("C4だけの変更直後に旧報告と生成日時を除去し、集計せず日本語で待機表示する", () => {
  const f = ready(), { env, sheet } = f; submit(env); env.context.runDailyReports_();
  let calls = 0; env.context.SalonDailyReport.aggregateDailyReports = () => { calls++; throw Error("集計してはいけない"); };
  edit(f, "C4", "2026-12-01");
  assert.equal(calls, 0); assert.equal(sheet.getRange("C5").getValue(), "日付変更・再集計待ち");
  assert.equal(sheet.getRange("C6").getValue(), ""); assert.doesNotMatch(sheet.getRange("B8").getValue(), /10,000円|対象日：2026-12-13/);
});

test("空欄・不正・存在しない日付は別日へ補完せず、原因表示・失敗・チェック解除後に再操作できる", () => {
  const f = ready(), { env, sheet } = f; submit(env); env.context.runDailyReports_();
  for (const date of ["", "not-a-date", "2026-02-30", "2026-13-01", new Date(NaN)]) {
    edit(f, "C4", date);
    assert.equal(sheet.getRange("C5").getValue(), "日付変更・再集計待ち");
    assert.match(sheet.getRange("B8").getValue(), /営業日/);
    assert.throws(() => edit(f, "C7", true), /営業日/);
    assert.equal(sheet.getRange("C5").getValue(), "集計失敗"); assert.equal(sheet.getRange("C6").getValue(), "");
    assert.equal(sheet.getRange("C7").isChecked(), false); assert.equal(String(sheet.getRange("C4").getValue()), String(date));
    assert.doesNotMatch(sheet.getRange("B8").getValue(), /10,000円/);
  }
  edit(f, "C4", "2026-12-13"); assert.match(edit(f, "C7", true), /10,000円/);
  assert.equal(env.state.locks, 0);
});

test("集計データの不備で失敗しても古い結果・日時は残さず、修復後に同じ日を再集計できる", () => {
  const f = ready(), { env, sheet } = f; submit(env); env.context.runDailyReports_();
  env.savedSheet().getRange(2, 9).setValue("");
  assert.throws(() => edit(f, "C7", true), /日報保存/);
  assert.equal(sheet.getRange("C5").getValue(), "集計失敗"); assert.equal(sheet.getRange("C6").getValue(), "");
  assert.equal(sheet.getRange("C7").getValue(), false); assert.doesNotMatch(sheet.getRange("B8").getValue(), /10,000円/);
  env.savedSheet().getRange(2, 9).setValue(10000);
  assert.match(edit(f, "C7", true), /10,000円/); assert.equal(env.state.locks, 0);
});

test("環境の読取失敗も失敗表示し、手動チェックを解除する。自動失敗でも前日の対象日は示す", () => {
  const f = ready(), { env, sheet } = f; submit(env); env.context.runDailyReports_();
  env.properties.setProperty("salon.formId", "unavailable");
  assert.throws(() => edit(f, "C7", true), /unavailable/);
  assert.equal(sheet.getRange("C5").getValue(), "集計失敗"); assert.equal(sheet.getRange("C6").getValue(), "");
  assert.equal(sheet.getRange("C7").getValue(), false);
  sheet.getRange("C4").setValue("2026-12-01");
  assert.throws(() => env.context.runDailyReports_(), /unavailable/);
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-13");
  assert.equal(sheet.getRange("C5").getValue(), "集計失敗");
});

test("対象外ファイル・他シート・無関係セル・チェック解除・複数セルの貼付では集計しない", () => {
  const f = ready(), { env, ss, sheet } = f;
  let calls = 0; env.context.SalonDailyReport.aggregateDailyReports = () => { calls++; throw Error("集計してはいけない"); };
  edit(f, "D7", true); edit(f, "C6", true); edit(f, "C7", false);
  edit(f, "C7:D7", true); edit(f, "C7", "TRUE");
  edit(f, "C4", "2026-12-01", { sheet: ss.insertSheet("無関係") });
  edit(f, "C7", true, { source: { getId: () => "unrelated" } });
  env.context.onDailyReportEdit_();
  assert.equal(calls, 0); assert.equal(env.state.locks, 0);
  sheet.getRange("C7").setValue(false);
  env.context.onDailyReportEdit_({ source: ss, range: sheet.getRange("C7"), value: "TRUE" });
  assert.equal(calls, 0);
});

test("C4を含む複数セル編集は旧結果を除去して待機するが、集計しない", () => {
  const f = ready(), { env, sheet } = f; env.context.runDailyReports_();
  let calls = 0; env.context.SalonDailyReport.aggregateDailyReports = () => { calls++; };
  sheet.getRange("C4").setValue("2026-12-01"); edit(f, "B4:D5", "");
  assert.equal(calls, 0); assert.equal(sheet.getRange("C6").getValue(), "");
  assert.equal(sheet.getRange("C5").getValue(), "日付変更・再集計待ち");
});

test("集計中にユーザーがC4を変更したら、変更を戻さず旧日付の報告を表示しない", () => {
  const f = ready(), { env, sheet } = f; submit(env); edit(f, "C4", "2026-12-13");
  env.state.beforeSheetRead = s => { if (s === env.savedSheet()) { env.state.beforeSheetRead = null; sheet.getRange("C4").setValue("2026-12-01"); } };
  edit(f, "C7", true);
  assert.equal(sheet.getRange("C4").getValue(), "2026-12-01");
  assert.equal(sheet.getRange("C5").getValue(), "日付変更・再集計待ち");
  assert.equal(sheet.getRange("C6").getValue(), ""); assert.doesNotMatch(sheet.getRange("B8").getValue(), /10,000円/);
  assert.equal(sheet.getRange("C7").getValue(), false); assert.equal(env.state.locks, 0);
});

test("ロックを取得できなくてもチェックは解除し、既に動いている集計の表示を書き換えない", () => {
  const f = ready(), { env, sheet } = f; sheet.getRange("C5").setValue("集計中"); env.state.locks = 1;
  assert.throws(() => edit(f, "C7", true), /Nested lock/);
  assert.equal(sheet.getRange("C7").getValue(), false); assert.equal(sheet.getRange("C5").getValue(), "集計中");
  env.state.locks = 0;
});

test("既存4ケースは自動・チェック再集計・previewFromSheetのすべてで元の期待文全文と一致する", () => {
  for (const number of [1, 2, 3, 4]) {
    const f = ready(), { env, sheet } = f;
    const rows = createSheetScenario(number); env.responseSheet().getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    env.state.now = Date.parse("2026-12-11T08:10:00+09:00");
    const expected = fs.readFileSync(`test/expected/case-${number}.txt`, "utf8");
    assert.equal(env.context.runDailyReports_() + "\n", expected);
    assert.equal(edit(f, "C7", true) + "\n", expected);
    assert.equal(env.context.previewFromSheet() + "\n", expected);
    assert.equal(sheet.getRange("C7").getValue(), false);
  }
});

test("状態は集計中から成功へ遷移し、日次設定はフォーム送信や外部通信を追加しない", () => {
  const f = ready(), { env, sheet } = f; env.state.writes.length = 0;
  env.context.runDailyReports_();
  const statuses = env.state.writes.filter(w => w.sheetId === 0 && w.row === 5 && w.column === 3).map(w => w.value);
  assert.deepEqual(statuses, ["集計中", "生成済み（自動集計）"]);
  assert.equal(sheet.getRange("C7").getValue(), false); assert.equal(env.state.apiCalls.length, 0);
  assert.equal(env.state.triggers.filter(t => t.getHandlerFunction() === "onSalonFormSubmit_").length, 1);
});
