"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const adapter = require("../src/sheet-adapter");
const verification = require("../src/sheet-verification");
const report = require("../src/report");
const stores = require("../config/stores.json");
const { createScenario, SAMPLE_DATE } = require("../samples/scenarios");
const { createSheetScenario } = require("../samples/sheet-scenarios");

function preview(rows, targetDate = SAMPLE_DATE) {
  return verification.previewFromRows(rows, { stores, label:require("../samples/demo.json").label, targetDate, sheetId: 123 });
}

for (let number = 1; number <= 4; number++) {
  test(`シート読込ケース${number}：既存の期待報告全文・Node版と一致する`, () => {
    const rows = createSheetScenario(number);
    const snapshot = JSON.stringify(rows);
    const actual = preview(rows);
    const node = report.formatReport(report.aggregateDailyReports({ label:require("../samples/demo.json").label, stores, submissions: createScenario(number), targetDate: SAMPLE_DATE }));
    const expected = fs.readFileSync(path.join(__dirname, `expected/case-${number}.txt`), "utf8").replace(/\r\n/g, "\n");
    assert.equal(actual.message, node);
    assert.equal(actual.message + "\n", expected);
    assert.equal(JSON.stringify(rows), snapshot);
    if (number === 4) {
      const all = adapter.rowsToSubmissions(rows, { stores, sheetId: 123 });
      assert.equal(all.length, 13);
      assert.equal(all[0].salesYen, 10000);
      assert.equal(all[12].salesYen, 12000);
      assert.equal(actual.result.selectedSubmissions.length, 12);
      assert.equal(actual.result.selectedSubmissions[0].submittedAt, "2026-12-10T23:00:00.000Z");
    }
  });
}

test("列の位置変更・英語Timestampヘッダーにも対応し、設問名で読み取る", () => {
  const rows = createSheetScenario(4).map((row) => row.slice().reverse());
  rows[0][6] = "Timestamp";
  assert.equal(preview(rows).message, preview(createSheetScenario(4)).message);
});

test("シートの数値文字列を読めるが、3数値の空欄・負数・小数は0へ変換しない", () => {
  const strings = createSheetScenario(3);
  strings.slice(1).forEach((row) => { for (let i = 3; i <= 5; i++) row[i] = String(row[i]); });
  assert.equal(preview(strings).result.submittedCount, 12);
  assert.equal(preview(strings).result.totals.salesYen, 110000);
  for (const column of [3, 4, 5]) {
    for (const value of ["", null, undefined, " ", -1, "-1", 0.5, "0.5", "1e3", "+1", "9007199254740992"]) {
      const rows = createSheetScenario(1);
      rows[1][column] = value;
      assert.throws(() => preview(rows), /2行目/);
    }
  }
});

test("フォームで使用する数値パターンは0を許可し、空欄・負数・小数を拒否する", () => {
  const pattern = new RegExp(adapter.INTEGER_PATTERN);
  for (const value of ["0", "10000", "20"]) assert.equal(pattern.test(value), true);
  for (const value of ["", " ", "-1", "0.5", "1.0", "1e3", "+1", "1,000"]) assert.equal(pattern.test(value), false);
  assert.equal(adapter.FIELDS.length, 6);
  assert.deepEqual(adapter.FIELDS.filter((field) => !field.required).map((field) => field.key), ["notes"]);
});

test("営業日セルはJSTで読み、ISO日付や日本語ロケールの日付表記も解釈する", () => {
  assert.equal(adapter.businessDateFromCell(new Date("2026-12-09T15:00:00Z")), SAMPLE_DATE);
  assert.equal(adapter.businessDateFromCell("2026/12/10"), SAMPLE_DATE);
  assert.equal(adapter.businessDateFromCell("2026-2-1"), "2026-02-01");
  for (const value of ["2026-02-30", "", 0, new Date(NaN)]) assert.throws(() => adapter.businessDateFromCell(value));
  const rows = createSheetScenario(4);
  rows[1][0] = "2026-12-10T20:00:00+09:00";
  assert.equal(preview(rows).result.totals.salesYen, 122000);
  rows[1][0] = "2026-12-10T20:00:00";
  assert.throws(() => preview(rows), /回答日時/);
});

test("翌朝提出も営業日で抽出し、異なる営業日の行は合計しない", () => {
  const rows = createSheetScenario(4);
  rows.push([new Date("2026-12-10T12:00:00+09:00"), stores[0].name, new Date("2026-12-09T00:00:00+09:00"), 999999, 9, 9, "別営業日"]);
  assert.equal(preview(rows).result.totals.salesYen, 122000);
  assert.doesNotMatch(preview(rows).message, /別営業日/);
});

test("空シート・ヘッダーだけ・空行は提出0件として扱う", () => {
  for (const rows of [[], [[""]], [verification.headers()], [verification.headers(), ["", "", "", "", "", "", ""]]]) {
    assert.equal(preview(rows).result.submittedCount, 0);
  }
  const rows = createSheetScenario(1);
  rows.splice(2, 0, ["", "", "", "", "", "", ""]);
  assert.equal(preview(rows).result.submittedCount, 12);
});

test("未登録店舗名・不足/重複ヘッダー・不正回答日時を明示的に拒否する", () => {
  const unknown = createSheetScenario(1);
  unknown[1][1] = "未登録店";
  assert.throws(() => preview(unknown), /2行目.*未登録/);
  const missing = createSheetScenario(1);
  missing[0][1] = "改名された設問";
  assert.throws(() => preview(missing), /店舗名/);
  const duplicate = createSheetScenario(1);
  duplicate[0].push("営業日");
  assert.throws(() => preview(duplicate), /重複/);
  const badTime = createSheetScenario(1);
  badTime[1][0] = new Date(NaN);
  assert.throws(() => preview(badTime), /2行目.*回答日時/);
});
