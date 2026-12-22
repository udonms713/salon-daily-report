"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const stores = require("../config/stores.json");
const { buildArtifacts } = require("../scripts/build-gas");
const { createSheetScenario } = require("../samples/sheet-scenarios");
const { createFakeGoogle } = require("./helpers/fake-google");
const ROOT = path.resolve(__dirname, "..");

test("生成したGASは共通集計・店舗マスター・アダプターの現在ソースと完全一致する", () => {
  for (const [name, expected] of Object.entries(buildArtifacts())) {
    assert.equal(fs.readFileSync(path.join(ROOT, "apps-script", name), "utf8"), expected, "npm run build:gasが必要です：" + name);
  }
});

test("既存4ケースの期待文は表題だけを更新し改行を含めて旧SHA-256と照合", () => {
  const originalHashes = [
    "f8d0220fbd9fcb2fc7794055d4d5e98c614ac350ae747b952a1796dc152d95b8",
    "a87a4b99b22f49a591d7864bb072d63de56a2e79f85b5776746de3bd586643e7",
    "1ded6163fff7c0ade01b03b7f0f64151fb4bb273c434e9b8c035bfd5c0936763",
    "30bd38dd74bf84c42d08ffe0f1e26c82f12afc98e8e82803a6e2ed22322afd6c"
  ];
  // 改行差を含め、この作業を始める前に記録したSHA-256で照合する。
  originalHashes.forEach((hash, index) => {
    const text=fs.readFileSync(path.join(ROOT, `test/expected/case-${index + 1}.txt`),"utf8");
    assert.match(text,/^サロン 日報集計\n/);
    const previous=text.replace(/^サロン 日報集計/,"サロン12店舗 日報集計");
    assert.equal(crypto.createHash("sha256").update(previous).digest("hex"),hash);
  });
});

test("GAS初期設定を繰り返してもフォーム1件・設問5件・回答先1件で、既存行を保持する（API模擬）", () => {
  const env = createFakeGoogle();
  const first = env.setupReady();
  const form = [...env.state.forms.values()][0];
  const ids = form.items.map((item) => item.id);
  const sheet = env.responseSheet();
  sheet.getRange(1, 1, 14, 7).setValues(createSheetScenario(4));
  const original = JSON.stringify(sheet.getDataRange().getValues());
  const second = env.context.setupTestEnvironment();
  assert.equal(first.formUrl, second.formUrl);
  assert.equal(first.spreadsheetUrl, second.spreadsheetUrl);
  assert.equal(env.state.forms.size, 1);
  assert.equal(env.state.spreadsheets.size, 1);
  assert.equal(env.state.spreadsheets.get("spreadsheet-1").zone, "Asia/Tokyo");
  assert.equal(env.state.spreadsheets.get("spreadsheet-1").locale, "ja_JP");
  assert.equal(env.state.destinations, 1);
  assert.equal(form.items.length, 5);
  assert.deepEqual(form.items.map((item) => item.id), ids);
  assert.deepEqual(form.items.map((item) => item.required), [true, true, true, true, false]);
  assert.equal(form.items[0].year, true);
  assert.equal(form.items.some((item) => item.title === "店舗名"), false);
  for (const item of form.items.filter((item) => item.kind === "TEXT")) assert.equal(item.validation.pattern, "^[0-9]+$");
  assert.equal(form.emailCollectionType, "VERIFIED");
  assert.equal(form.oneResponse, false);
  assert.equal(form.allowEdits, false);
  assert.equal(form.summary, false);
  assert.equal(JSON.stringify(sheet.getDataRange().getValues()), original);
  assert.equal(env.state.locks, 0);
});

test("初期設定の設問作成途中・回答先設定直後で失敗しても再実行で重複しない（API模擬）", () => {
  for (const fault of ["failValidationOnce", "failDestinationOnce"]) {
    const env = createFakeGoogle();
    env.state[fault] = true;
    assert.throws(() => env.context.setupTestEnvironment(), /Simulated/);
    assert.equal(env.state.locks, 0);
    env.setupReady();
    assert.equal(env.state.forms.size, 1);
    assert.equal(env.state.spreadsheets.size, 1);
    assert.equal([...env.state.forms.values()][0].items.length, 5);
    assert.equal(env.state.destinations, 1);
  }
});

test("保存済みフォームを開けない・別の回答先の場合は代替ファイルを作らない（API模擬）", () => {
  const env = createFakeGoogle();
  env.setupReady();
  env.properties.setProperty("salon.formId", "unavailable");
  assert.throws(() => env.context.setupTestEnvironment(), /unavailable/);
  assert.equal(env.state.forms.size, 1);
  env.properties.setProperty("salon.formId", "form-1");
  env.state.forms.get("form-1").destination = "other-spreadsheet";
  assert.throws(() => env.context.setupTestEnvironment(), /回答先が別ファイル/);
  assert.equal(env.state.destinations, 1);
});

test("回答先取得の権限エラーを未設定と誤認せず、既存の回答先を付け替えない（API模擬）", () => {
  const env = createFakeGoogle();
  env.setupReady();
  env.state.destinationReadError = "Permission denied";
  assert.throws(() => env.context.setupTestEnvironment(), /Permission denied/);
  assert.equal(env.state.destinations, 1);
  assert.equal(env.state.spreadsheets.size, 1);
});

test("GASの検証関数もgetValues()経由で4ケースの全文が一致し、実回答シートは変更しない（API模擬）", () => {
  const env = createFakeGoogle();
  env.setupReady();
  const original = JSON.stringify(env.responseSheet().getDataRange().getValues());
  const results = env.context.verifySheetScenarios();
  assert.equal(results.length, 4);
  for (let index = 0; index < results.length; index++) {
    const expected = fs.readFileSync(path.join(ROOT, `test/expected/case-${index + 1}.txt`), "utf8").replace(/\r\n/g, "\n");
    assert.equal(results[index].message + "\n", expected);
  }
  const sheetCount = env.state.spreadsheets.get("spreadsheet-1").sheets.length;
  env.context.verifySheetScenarios();
  assert.equal(env.state.spreadsheets.get("spreadsheet-1").sheets.length, sheetCount);
  assert.equal(JSON.stringify(env.responseSheet().getDataRange().getValues()), original);
  const testSheet = env.state.spreadsheets.get("spreadsheet-1").getSheetByName("検証_ケース2");
  testSheet.getRange(2, 4).setValue(99999);
  assert.throws(() => env.context.verifySheetScenarios(), /一致しません/);
  assert.equal(testSheet.getRange(2, 4).getValue(), 99999);
});

test("GASのC4対象日指定・最新回答のプレビューと、エラー時の古い報告の除去（API模擬）", () => {
  const env = createFakeGoogle();
  env.setupReady();
  const response = env.responseSheet();
  response.getRange(1, 1, 14, 7).setValues(createSheetScenario(4));
  const before = JSON.stringify(response.getDataRange().getValues());
  const preview = env.state.spreadsheets.get("spreadsheet-1").getSheetByName("本部報告プレビュー");
  preview.getRange("C4").setValue("2026-12-10");
  const actual = env.context.previewFromSheet();
  assert.match(actual, /122,000円/);
  assert.equal(preview.getRange("B8").getValue(), actual);
  assert.equal(JSON.stringify(response.getDataRange().getValues()), before);
  response.getRange(2, 4).setValue("");
  assert.throws(() => env.context.previewFromSheet(), /2行目/);
  assert.equal(preview.getRange("C5").getValue(), "集計失敗");
  assert.doesNotMatch(preview.getRange("B8").getValue(), /122,000円/);
});

test("実フォーム確認用のプリフィル作成は未送信、送信相当後は0の回答がプレビューに採用される（API模擬）", () => {
  const env = createFakeGoogle();
  env.setupReady();
  env.accountsSheet().getRange(13, 3).setValue("staff@example.test");
  const before = env.responseSheet().getLastRow();
  assert.match(env.context.prepareSmokeTest(), /prefilled/);
  assert.equal(env.responseSheet().getLastRow(), before);
  assert.throws(() => env.context.verifySmokeTest(), /まだシートにありません/);
  env.submitPrepared();
  const actual = env.context.verifySmokeTest();
  assert.match(actual, /提出店舗数：1／12店舗/);
  assert.match(actual, /売上金額（税込）：0円/);
  assert.match(actual, /動作確認 /);
  const missing = actual.split("\n").find((line) => line.startsWith("未提出店舗："));
  assert.doesNotMatch(missing, /虹坂店/);
});

test("日本時間以外の設定では誤集計せず、未管理の設問も削除しない（API模擬）", () => {
  const env = createFakeGoogle();
  env.state.scriptTimeZone = "Etc/UTC";
  assert.throws(() => env.context.setupTestEnvironment(), /Asia\/Tokyo/);
  assert.equal(env.state.forms.size, 0);
  env.state.scriptTimeZone = "Asia/Tokyo";
  env.setupReady();
  const form = env.state.forms.get("form-1");
  form.addTextItem().setTitle("未管理の質問");
  assert.throws(() => env.context.setupTestEnvironment(), /未管理の設問/);
  assert.equal(form.items.length, 6);
});
