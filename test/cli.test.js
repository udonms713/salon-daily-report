"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { spawnSync } = require("node:child_process");
const { readSubmissions } = require("../src/cli");
const { createScenario, SAMPLE_DATE } = require("../samples/scenarios");
const ROOT = path.resolve(__dirname, "..");
function run(args, input, root = ROOT) {
  return spawnSync(process.execPath, [path.join(root, "src/cli.js"), ...args], {
    cwd: root, encoding: "utf8", input, timeout: 10000, windowsHide: true
  });
}
function expected(caseNumber) {
  return fs.readFileSync(path.join(__dirname, `expected/case-${caseNumber}.txt`), "utf8").replace(/\r\n/g, "\n");
}
function temporaryData(t) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), "salon-daily-report-"));
  const file = path.join(directory, "submissions.jsonl");
  t.after(() => {
    if (fs.existsSync(file)) fs.unlinkSync(file);
    fs.rmdirSync(directory);
  });
  return file;
}

for (let caseNumber = 1; caseNumber <= 4; caseNumber++) {
  test(`CLIケース${caseNumber}：実プロセスの報告全文が期待値と一致する`, () => {
    const result = run(["--date", SAMPLE_DATE, "--case", String(caseNumber)]);
    assert.equal(result.error, undefined);
    assert.equal(result.status, 0, result.stderr);
    assert.equal(result.stderr, "");
    assert.equal(result.stdout.replace(/\r\n/g, "\n"), expected(caseNumber));
  });
}

test("保存済みのサンプル13回答を読み込み、訂正後の報告を出す", (t) => {
  // 手入力後もテストで個別データを読み込まないよう、初回利用を別の空フォルダーで再現する。
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "salon-cli-"));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  for (const dir of ["config", "src", "samples"]) {
    fs.cpSync(path.join(ROOT, dir), path.join(root, dir), { recursive: true });
  }
  const records = readSubmissions(path.join(ROOT, "samples/submissions.jsonl"));
  assert.deepEqual(records, createScenario(4));
  assert.equal(records.length, 13);
  assert.equal(records[0].salesYen, 10000);
  assert.equal(records[12].salesYen, 12000);
  const result = run(["--date", SAMPLE_DATE], undefined, root);
  assert.equal(result.status, 0, result.stderr);
  assert.equal(result.stdout.replace(/\r\n/g, "\n"), expected(4));

  const input = "1\n2026-12-12\n0\n0\n0\n\n";
  const submit = run(["submit"], input, root);
  assert.equal(submit.status, 0, submit.stderr);
  const saved = readSubmissions(path.join(root, "data/submissions.jsonl"));
  assert.deepEqual(saved.slice(0, 13), records);
  assert.equal(saved.length, 14);
  assert.match(run(["--date", "2026-12-12"], undefined, root).stdout, /提出店舗数：1／12店舗/);
  assert.equal(run(["submit", "--data", "samples/submissions.jsonl"], input, root).status, 1);
  assert.deepEqual(readSubmissions(path.join(root, "samples/submissions.jsonl")), records);
});

test("入力CLI：6項目を保存し、0を維持し、回答日時を自動付与する", (t) => {
  const file = temporaryData(t);
  const before = Date.now();
  const result = run(["submit", "--data", file], `12\n${SAMPLE_DATE}\n0\n0\n0\n\n`);
  const after = Date.now();
  assert.equal(result.status, 0, result.stderr);
  const [record] = readSubmissions(file);
  assert.equal(record.storeId, "salon-12");
  assert.equal(record.businessDate, SAMPLE_DATE);
  assert.equal(record.salesYen, 0);
  assert.equal(record.visitors, 0);
  assert.equal(record.sameDayCancellations, 0);
  assert.equal(record.notes, "");
  assert.match(record.id, /^[\da-f-]{36}$/);
  assert.ok(Date.parse(record.submittedAt) >= before && Date.parse(record.submittedAt) <= after);
  assert.equal(Object.keys(record).length, 8); // 入力6項目＋システム情報2項目
  const output = run(["--date", SAMPLE_DATE, "--data", file]);
  assert.equal(output.status, 0, output.stderr);
  assert.match(output.stdout, /提出店舗数：1／12店舗/);
  const missingLine = output.stdout.split(/\r?\n/).find((line) => line.startsWith("未提出店舗："));
  assert.doesNotMatch(missingLine, /虹坂店/);
});

test("入力CLI：店舗・日付・整数の不正入力は再入力し、未入力を0として保存しない", (t) => {
  const file = temporaryData(t);
  const answers = ["13", "1", "2026-02-30", SAMPLE_DATE, "", "-1", "10000", "1.5", "20", "", "0", "連絡あり", ""].join("\n");
  const result = run(["submit", "--data", file], answers);
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /0の場合も0を入力/);
  const [record] = readSubmissions(file);
  assert.equal(record.salesYen, 10000);
  assert.equal(record.visitors, 20);
  assert.equal(record.sameDayCancellations, 0);
  assert.equal(record.notes, "連絡あり");
});

test("入力CLI：再提出は旧回答を一字も書き換えずファイル末尾に追記する", (t) => {
  const file = temporaryData(t);
  const first = run(["submit", "--data", file], `1\n${SAMPLE_DATE}\n10000\n20\n1\n旧連絡\n`);
  assert.equal(first.status, 0, first.stderr);
  const original = fs.readFileSync(file, "utf8");
  const second = run(["submit", "--data", file], `1\n${SAMPLE_DATE}\n12000\n22\n0\n訂正連絡\n`);
  assert.equal(second.status, 0, second.stderr);
  assert.equal(fs.readFileSync(file, "utf8").startsWith(original), true);
  const records = readSubmissions(file);
  assert.equal(records.length, 2);
  assert.notEqual(records[0].id, records[1].id);
  const result = run(["--date", SAMPLE_DATE, "--data", file]);
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /提出店舗数：1／12店舗/);
  assert.match(result.stdout, /売上金額（税込）：12,000円/);
  assert.match(result.stdout, /来店客数：22人/);
  assert.match(result.stdout, /当日キャンセル件数：0件/);
  assert.match(result.stdout, /訂正連絡/);
  assert.doesNotMatch(result.stdout, /旧連絡/);
});

test("入力CLI：途中終了は不完全な回答を保存しない", (t) => {
  const file = temporaryData(t);
  const result = run(["submit", "--data", file], `1\n${SAMPLE_DATE}\n`);
  assert.equal(result.status, 1);
  assert.match(result.stderr, /保存していません/);
  assert.equal(fs.existsSync(file), false);
});

test("CLI：不正引数・不正データは失敗として終了する", (t) => {
  const file = temporaryData(t);
  fs.writeFileSync(file, '{"broken":\n', "utf8");
  for (const args of [
    ["--date", "2026-02-30"], ["--date"], ["--case", "5"], ["--unknown"],
    ["--case", "1", "--data", file], ["--date", SAMPLE_DATE, "--data", file]
  ]) {
    const result = run(args);
    assert.equal(result.status, 1);
    assert.match(result.stderr, /エラー：/);
    assert.equal(result.stdout, "");
  }
});
