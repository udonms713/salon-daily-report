"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const stores = require("../config/stores.json");
const { createScenario, SAMPLE_DATE } = require("../samples/scenarios");
const report = require("../src/report");

function aggregate(submissions, options = {}) {
  return report.aggregateDailyReports({ label:require("../samples/demo.json").label, stores, submissions, targetDate: SAMPLE_DATE, ...options });
}

const cases = [
  { number: 1, count: 12, sales: 120000, visitors: 240, cancellations: 12 },
  { number: 2, count: 11, sales: 110000, visitors: 220, cancellations: 11 },
  { number: 3, count: 12, sales: 110000, visitors: 220, cancellations: 11 },
  { number: 4, count: 12, sales: 122000, visitors: 242, cancellations: 11 }
];
for (const expected of cases) {
  test(`必須ケース${expected.number}：提出数・3項目合計・報告全文`, () => {
    const result = aggregate(createScenario(expected.number));
    assert.equal(result.submittedCount, expected.count);
    assert.equal(result.totalStores, 12);
    assert.deepEqual(result.totals, {
      salesYen: expected.sales, visitors: expected.visitors, sameDayCancellations: expected.cancellations
    });
    const missing = expected.number === 2 ? [stores[11]] : [];
    assert.deepEqual(result.missingStores, missing);
    const expectedText = fs.readFileSync(path.join(__dirname, `expected/case-${expected.number}.txt`), "utf8");
    assert.equal(report.formatReport(result) + "\n", expectedText.replace(/\r\n/g, "\n"));
  });
}

test("3項目すべて0でも提出済みで、未提出店舗に含めない", () => {
  const result = aggregate(createScenario(3));
  const zero = result.selectedSubmissions.find((record) => record.storeId === stores[11].id);
  assert.equal(zero.salesYen, 0);
  assert.equal(zero.visitors, 0);
  assert.equal(zero.sameDayCancellations, 0);
  assert.equal(result.missingStores.length, 0);
  assert.equal(result.submittedCount, 12);
});

test("翌朝の訂正は同じ営業日に反映し、旧回答13件を変更せず残す", () => {
  const records = createScenario(4);
  const before = JSON.stringify(records);
  const result = aggregate(records);
  assert.equal(records.length, 13);
  assert.equal(JSON.stringify(records), before);
  assert.equal(records[0].salesYen, 10000);
  assert.equal(result.selectedSubmissions.length, 12);
  assert.equal(result.selectedSubmissions[0].salesYen, 12000);
  assert.equal(result.selectedSubmissions[0].submittedAt, "2026-12-11T08:00:00+09:00");
  // 呼び出し側が結果を編集しても元回答には波及しない。
  result.selectedSubmissions[0].salesYen = 999;
  assert.equal(records[12].salesYen, 12000);
});

test("入力順によらず回答日時の最新を採用する", () => {
  const records = createScenario(4).reverse();
  assert.equal(aggregate(records).totals.salesYen, 122000);
});

test("タイムゾーン表記が異なる回答日時も時刻として比較する", () => {
  const records = createScenario(1);
  records.push({ ...records[0], id: "utc-correction", salesYen: 12000,
    visitors: 22, sameDayCancellations: 0, submittedAt: "2026-12-10T23:00:00Z" });
  assert.equal(aggregate(records).totals.salesYen, 122000);
});

test("営業日が異なれば回答日時が対象日内でも集計しない", () => {
  const records = createScenario(1);
  records.push({ ...records[0], id: "other-business-date", businessDate: "2026-12-09",
    salesYen: 999999, submittedAt: "2026-12-10T23:59:00+09:00" });
  assert.equal(aggregate(records).totals.salesYen, 120000);
  const yesterday = aggregate(records, { targetDate: "2026-12-09" });
  assert.equal(yesterday.submittedCount, 1);
  assert.equal(yesterday.totals.salesYen, 999999);
});

test("回答日時が同じなら保存順で後の回答を1件だけ採用する", () => {
  const records = createScenario(1);
  records.push({ ...records[0], id: "tied-time", salesYen: 12000 });
  assert.equal(aggregate(records).totals.salesYen, 122000);
});

for (const key of ["salesYen", "visitors", "sameDayCancellations"]) {
  test(`${key}：空欄・未入力・負数・小数・文字列・非有限数・範囲超過を拒否する`, () => {
    for (const value of [undefined, null, "", "0", -1, 0.5, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
      const records = createScenario(1);
      records[0][key] = value;
      assert.throws(() => aggregate(records), /0以上の安全な整数/);
    }
  });
}

test("不正な営業日と実在しない日付を拒否する", () => {
  for (const date of ["", "2026-2-01", "2026-02-29", "2026-04-31", "2026-13-01", null]) {
    assert.throws(() => aggregate([], { targetDate: date }), /営業日/);
  }
  assert.equal(report.validateBusinessDate("2024-02-29"), "2024-02-29");
});

test("未登録店・回答ID重複・不正な回答日時を拒否する", () => {
  const unknown = createScenario(1);
  unknown[0].storeId = "not-registered";
  assert.throws(() => aggregate(unknown), /未登録/);
  const duplicate = createScenario(1);
  duplicate.push({ ...duplicate[0] });
  assert.throws(() => aggregate(duplicate), /回答IDが重複/);
  for (const time of ["2026-12-10T20:00:00", "2026-02-30T20:00:00Z", "2026-12-10T24:00:00Z", "2026-12-10T20:00:00+25:00"]) {
    const records = createScenario(1);
    records[0].submittedAt = time;
    assert.throws(() => aggregate(records));
  }
});

test("登録店舗数は可変、IDと名前は一意である必要がある", () => {
  for(const n of [0,1,11,12,13,100]) {
    const group=Array.from({length:n},(_,i)=>({id:String(i),name:"店舗"+i}));
    assert.deepEqual(report.validateStores(group),group);
  }
  assert.throws(()=>report.validateStores(null), /配列/);
  const duplicate = [...stores];
  duplicate[11] = duplicate[0];
  assert.throws(() => report.validateStores(duplicate), /重複/);
});

test("合計の整数精度が失われる場合は報告を中止する", () => {
  const records = createScenario(1);
  records[0].salesYen = Number.MAX_SAFE_INTEGER;
  assert.throws(() => aggregate(records), /合計が安全な整数の範囲/);
});

test("連絡事項は最新回答の非空欄だけを店舗名付きで掲載する", () => {
  const records = createScenario(4);
  records[1].notes = " \n\t ";
  records[2].notes = "1行目\r\n2行目";
  const result = aggregate(records);
  assert.equal(result.contacts.length, 3);
  assert.equal(result.contacts[0].storeName, stores[0].name);
  assert.match(result.contacts[0].text, /訂正しました/);
  assert.doesNotMatch(report.formatReport(result), /在庫が少ない/);
  assert.match(report.formatReport(result), /1行目\n  2行目/);
  records[12].notes = "";
  assert.equal(aggregate(records).contacts.some((contact) => contact.storeId === stores[0].id), false);
});

test("提出0件でも未提出12店・合計0・連絡事項なしを表示する", () => {
  const result = aggregate([]);
  assert.equal(result.submittedCount, 0);
  assert.equal(result.missingStores.length, 12);
  assert.deepEqual(result.totals, { salesYen: 0, visitors: 0, sameDayCancellations: 0 });
  const text = report.formatReport(result);
  assert.match(text, /提出済み店舗の合計/);
  assert.match(text, /売上金額（税込）：0円/);
  assert.match(text, /本部への連絡事項\n記入なし$/);
});

test("日本時間の昨日：月曜は日曜、月末・年末・JST日付境界を扱う", () => {
  const times = [
    ["2026-12-13T15:00:00Z", "2026-12-13"], // 月曜00:00 JST → 日曜
    ["2026-11-30T15:00:00Z", "2026-11-30"], // 12月1日 JST
    ["2026-12-31T15:00:00Z", "2026-12-31"], // 元日 JST
    ["2026-12-10T14:59:59Z", "2026-12-09"],
    ["2026-12-10T15:00:00Z", "2026-12-10"]
  ];
  for (const [now, expected] of times) assert.equal(report.getYesterdayInJapan(now), expected);
  const result = report.aggregateDailyReports({ stores, submissions: createScenario(1), now: "2026-12-10T23:30:00Z" });
  assert.equal(result.targetDate, SAMPLE_DATE);
  assert.equal(result.submittedCount, 12);
});

test("店舗の6入力項目に回答日時・回答IDを混入させない", () => {
  const { id, submittedAt, ...fields } = createScenario(1)[0];
  const system = { id, submittedAt };
  assert.equal(report.createSubmission(fields, system, stores).submittedAt, submittedAt);
  assert.throws(() => report.createSubmission({ ...fields, submittedAt }, system, stores), /店舗の入力項目/);
  assert.throws(() => report.createSubmission({ ...fields, id }, system, stores), /店舗の入力項目/);
});

test("Node固有APIなしの環境でも共通JavaScriptだけで集計・報告できる", () => {
  const context = vm.createContext({});
  vm.runInContext(fs.readFileSync(path.join(__dirname, "../src/report.js"), "utf8"), context);
  assert.equal(typeof context.SalonDailyReport.aggregateDailyReports, "function");
  const result = context.SalonDailyReport.aggregateDailyReports({ stores, submissions: createScenario(4), targetDate: SAMPLE_DATE });
  assert.equal(result.totals.salesYen, 122000);
  assert.match(context.SalonDailyReport.formatReport(result), /122,000円/);
});
