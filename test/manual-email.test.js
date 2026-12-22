"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { createFakeGoogle } = require("./helpers/fake-google");
const { createSheetScenario } = require("../samples/sheet-scenarios");
const stores = require("../config/stores.json");
const ROOT = path.resolve(__dirname, "..");
const fields = (overrides = {}) => ({ businessDate: "2026-12-10", salesYen: "10000", visitors: "20", sameDayCancellations: "1", notes: "", ...overrides });
const savedRows = (env) => env.savedSheet().getDataRange().getValues().slice(1);
const approval = (env) => JSON.parse(env.properties.getProperty("salon.emailApproval") || "null");
function register(env, row = 2, email = "staff@example.test") {
  env.accountsSheet().getRange(row, 1).setValue("salon-01"); env.accountsSheet().getRange(row, 3).setValue(email);
}
function preserved(env) {
  return JSON.stringify({
    properties: [...env.state.properties].filter(([key]) => key !== "salon.emailApproval"),
    forms: [...env.state.forms].map(([id, form]) => [id, form]),
    sheets: [...env.state.spreadsheets].map(([id, ss]) => [id, ss.sheets.map(sheet => ({ id: sheet.id, name: sheet.name,
      cells: [...sheet.cells], formulas: [...sheet.formulas], formUrl: sheet.formUrl }))]),
    triggerSources: env.state.triggers.map(trigger => trigger.getTriggerSourceId()), destinations: env.state.destinations
  });
}
function formWithFiveItems(env) {
  const form = env.context.FormApp.create(); const ids = {};
  for (const field of env.context.SalonAccounts.FORM_FIELDS) {
    const item = form[{ DATE: "addDateItem", TEXT: "addTextItem", PARAGRAPH_TEXT: "addParagraphTextItem" }[field.kind]]().setTitle(field.title);
    ids[field.key] = item.getId();
  }
  return { form, ids };
}

function stopped403(linked) {
  const env = createFakeGoogle();
  const ss = env.context.SpreadsheetApp.create(); ss.setSpreadsheetTimeZone("Asia/Tokyo");
  const old = env.context.FormApp.create();
  for (const field of env.context.SalonSheetAdapter.FIELDS) old[{ LIST: "addListItem", DATE: "addDateItem", TEXT: "addTextItem", PARAGRAPH_TEXT: "addParagraphTextItem" }[field.kind]]().setTitle(field.title);
  old.setDestination("SPREADSHEET", ss.id); old.setAcceptingResponses(true);
  const oldSheet = ss.sheets.find(sheet => sheet.formUrl);
  const oldRows = createSheetScenario(4); oldSheet.getRange(1, 1, oldRows.length, 7).setValues(oldRows);
  const preview = ss.sheets[0].setName("本部報告プレビュー"); env.context.salonInitializePreview_(preview);
  for (let number = 1; number <= 4; number++) {
    const rows = createSheetScenario(number); ss.insertSheet("検証_ケース" + number).getRange(1, 1, rows.length, 7).setValues(rows);
  }
  const { form, ids } = formWithFiveItems(env);
  form.description = "403で停止した新フォーム";
  env.properties.setProperties({ "salon.formId": form.id, "salon.itemIds": JSON.stringify(ids),
    "salon.spreadsheetId": ss.id, "salon.responseSheetId": "", "salon.previewSheetId": preview.id,
    "salon.legacyFormId": old.id, "salon.legacyResponseSheetId": oldSheet.id, "custom.keep": "変更しない" });
  let linkedSheet;
  if (linked) {
    form.setDestination("SPREADSHEET", ss.id); linkedSheet = ss.sheets.at(-1);
    linkedSheet.getRange(2, 1, 1, 6).setValues([[new Date(env.state.now - 1000), "2026-12-10", "0", "0", "0", "確認前の生回答"]]);
  }
  return { env, ss, old, oldSheet, form, ids, linkedSheet };
}

test("通常初期設定は日本語の手動設定手順と編集URLを示し、確認・トリガー・公開を自動化しない", () => {
  const env = createFakeGoogle(); const info = env.context.setupTestEnvironment();
  assert.equal(info.status, "AWAITING_EMAIL_CONFIRMATION"); assert.equal(approval(env), null);
  assert.equal(env.state.triggers.length, 0); assert.equal(env.state.forms.get("form-1").published, false);
  assert.equal(env.state.forms.get("form-1").emailCollectionType, "DO_NOT_COLLECT");
  const log = env.state.logs.join("\n");
  assert.ok(log.includes(info.formEditUrl)); assert.match(log, /設定\n→ 回答\n→ メールアドレスを収集する\n→ 確認済み/);
  assert.match(log, /confirmEmailCollectionSetup/); assert.equal(env.state.apiCalls.length, 0);
});

test("メール収集オンだけでは承認せず、管理者の明示確認だけがIDと日時を保存する", () => {
  const env = createFakeGoogle(); env.context.setupTestEnvironment(); env.chooseVerifiedEmail();
  assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  assert.equal(approval(env), null); assert.equal(env.state.triggers.length, 0);
  const ready = env.context.confirmEmailCollectionSetup();
  assert.equal(ready.status, "READY"); assert.equal(approval(env).formId, env.properties.getProperty("salon.formId"));
  assert.equal(approval(env).confirmedAt, new Date(env.state.now).toISOString()); assert.equal(env.state.triggers.length, 1);
});

test("手入力方式もcollectsEmailはオンになるため、通常初期設定だけで確認済みと証明しない", () => {
  const env = createFakeGoogle(); env.context.setupTestEnvironment();
  env.state.forms.get("form-1").emailCollectionType = "RESPONDER_INPUT";
  assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  assert.equal(approval(env), null); assert.equal(env.state.triggers.length, 0);
});

test("確認用関数は収集オフ・読取不能時に確認を保存せず、トリガーも作らない", () => {
  for (const unreadable of [false, true]) {
    const env = createFakeGoogle(); env.context.setupTestEnvironment();
    if (unreadable) { env.chooseVerifiedEmail(); env.state.emailReadError = true; }
    assert.throws(() => env.context.confirmEmailCollectionSetup(), /オフまたは確認不能/);
    assert.equal(approval(env), null); assert.equal(env.state.triggers.length, 0);
  }
});

test("確認後の初期設定再開時に収集確認が失敗しても確認を残さずトリガーを新設しない", () => {
  const env = createFakeGoogle(); env.context.setupTestEnvironment(); env.chooseVerifiedEmail();
  env.state.emailReadErrorAt = env.state.emailReads + 2;
  assert.equal(env.context.confirmEmailCollectionSetup().status, "AWAITING_EMAIL_CONFIRMATION");
  assert.equal(approval(env), null); assert.equal(env.state.triggers.length, 0);
});

test("通常初期設定と確認用関数を繰り返しても確認日時・登録・既存回答・設問・回答先を保持する", () => {
  const env = createFakeGoogle(); env.setupReady(); register(env); env.submitForm(fields(), "staff@example.test");
  const before = preserved(env); const original = env.properties.getProperty("salon.emailApproval");
  env.state.now += 3600000;
  assert.equal(env.context.setupTestEnvironment().status, "READY");
  assert.equal(env.context.confirmEmailCollectionSetup().status, "READY");
  assert.equal(env.properties.getProperty("salon.emailApproval"), original); assert.equal(preserved(env), before);
  assert.equal(env.state.triggers.length, 1); assert.equal(env.state.apiCalls.length, 0);
});

for (const linked of [false, true]) {
  test(`403停止状態を復旧する：既存連携${linked ? "あり・回答シートID空" : "なし"}でも新フォームと5設問を再利用する`, () => {
    const { env, ss, oldSheet, form, ids, linkedSheet } = stopped403(linked);
    const old = JSON.stringify(oldSheet.getDataRange().getValues());
    const verification = ss.sheets.filter(sheet => sheet.name.startsWith("検証_")).map(sheet => JSON.stringify(sheet.getDataRange().getValues()));
    const linkedBefore = linkedSheet && JSON.stringify(linkedSheet.getDataRange().getValues());
    const pending = env.context.setupTestEnvironment();
    assert.equal(pending.status, "AWAITING_EMAIL_CONFIRMATION"); assert.equal(env.state.forms.size, 2);
    assert.equal(env.properties.getProperty("salon.formId"), form.id); assert.equal(env.properties.getProperty("salon.itemIds"), JSON.stringify(ids));
    assert.equal(env.state.destinations, 2); assert.equal(env.state.triggers.length, 0);
    if (linked) { assert.equal(env.responseSheet().id, linkedSheet.id); assert.equal(JSON.stringify(linkedSheet.getDataRange().getValues()), linkedBefore); }
    env.context.setupTestEnvironment(); env.chooseVerifiedEmail(); env.context.confirmEmailCollectionSetup();
    assert.equal(env.state.forms.size, 2); assert.equal(env.state.destinations, 2); assert.equal(env.state.triggers.length, 1);
    assert.equal(JSON.stringify(oldSheet.getDataRange().getValues()), old);
    assert.deepEqual(ss.sheets.filter(sheet => sheet.name.startsWith("検証_")).map(sheet => JSON.stringify(sheet.getDataRange().getValues())), verification);
    assert.equal(env.properties.getProperty("custom.keep"), "変更しない"); assert.equal(env.state.apiCalls.length, 0);
  });
}

test("未確認状態で届いたイベントは店舗未確定の要確認として保持し、集計しない", () => {
  const env = createFakeGoogle(); env.context.setupTestEnvironment(); env.context.installSampleStores(); env.chooseVerifiedEmail(); register(env);
  env.submitForm(fields(), "staff@example.test");
  const row = savedRows(env)[0]; assert.equal(row[5], "要確認"); assert.equal(row[3], ""); assert.equal(row[4], "");
  assert.match(env.context.previewReport("2026-12-10"), /提出店舗数：0／12店舗/);
});

test("確認前の遅延回答と確認時刻ちょうどの回答を除外し、確認後だけを採用する", () => {
  const env = createFakeGoogle(); env.setupReady(); register(env);
  env.submitForm(fields(), "staff@example.test", new Date(env.state.now - 1), "before");
  env.submitForm(fields(), "staff@example.test", new Date(env.state.now), "equal");
  env.submitForm(fields(), "staff@example.test", new Date(env.state.now + 1), "after");
  assert.deepEqual(savedRows(env).map(row => row[5]), ["要確認", "要確認", "照合済み"]);
  assert.match(savedRows(env)[0][6], /確認日時以前/); assert.match(savedRows(env)[1][6], /確認日時以前/);
  assert.match(env.context.previewReport("2026-12-10"), /提出店舗数：1／12店舗/);
});

test("確認前に要確認で保存した回答IDを確認後に再処理しても二重保存・自動採用しない", () => {
  const env = createFakeGoogle(); env.context.setupTestEnvironment(); env.context.installSampleStores(); env.chooseVerifiedEmail(); register(env);
  const event = env.submitForm(fields(), "staff@example.test", new Date(env.state.now - 1), "already-reviewed");
  const before = JSON.stringify(savedRows(env)); env.state.now += 10000; env.context.confirmEmailCollectionSetup();
  env.context.onSalonFormSubmit_(event);
  assert.equal(JSON.stringify(savedRows(env)), before); assert.equal(savedRows(env).length, 1);
  assert.match(env.context.previewReport("2026-12-10"), /提出店舗数：0／12店舗/);
});

test("収集停止を検知したら確認を無効化し、オンへの復旧だけでは再開しない", () => {
  const env = createFakeGoogle(); env.setupReady(); register(env); const first = approval(env).confirmedAt;
  env.state.forms.get("form-1").emailCollectionType = "DO_NOT_COLLECT";
  env.submitForm(fields(), "staff@example.test"); assert.equal(approval(env), null);
  env.chooseVerifiedEmail(); env.state.now += 10000;
  assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  env.submitForm(fields(), "staff@example.test"); assert.equal(savedRows(env)[1][5], "要確認");
  env.context.confirmEmailCollectionSetup(); assert.notEqual(approval(env).confirmedAt, first);
  env.submitForm(fields(), "staff@example.test"); assert.equal(savedRows(env)[2][5], "照合済み");
  assert.equal(env.state.triggers.length, 1);
});

test("収集状態の読取不能を保存時に検知すると、確認を無効化して回答を要確認で残す", () => {
  const env = createFakeGoogle(); env.setupReady(); register(env); env.state.emailReadError = true;
  env.submitForm(fields(), "staff@example.test");
  assert.equal(approval(env), null); assert.equal(savedRows(env)[0][5], "要確認");
  env.state.emailReadError = false; assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
});

test("回答者メール未取得・取得例外を実行者メールで代用せず要確認にする", () => {
  const env = createFakeGoogle(); env.setupReady(); register(env);
  env.submitForm(fields(), "");
  const event = env.makeEvent(fields(), "staff@example.test"); event.response.getRespondentEmail = () => { throw new Error("取得失敗"); };
  env.context.onSalonFormSubmit_(event);
  for (const row of savedRows(env)) { assert.equal(row[5], "要確認"); assert.equal(row[3], ""); assert.equal(row[2], ""); }
  assert.equal(approval(env), null);
});

test("未登録・複数店舗登録は手動設定確認後も要確認で、登録修正後の同一回答も自動採用しない", () => {
  const env = createFakeGoogle(); env.setupReady();
  const event = env.submitForm(fields(), "staff@example.test");
  register(env); env.context.onSalonFormSubmit_(event); assert.equal(savedRows(env)[0][5], "要確認");
  env.accountsSheet().getRange(3, 3).setValue("staff@example.test");
  env.submitForm(fields(), "staff@example.test");
  assert.equal(savedRows(env)[1][5], "要確認"); assert.match(savedRows(env)[1][6], /複数/);
  assert.match(env.context.previewReport("2026-12-10"), /提出店舗数：0／12店舗/);
});

test("別担当者の同一店舗訂正と0への再訂正を最新1件として集計し、旧行を残す", () => {
  const env = createFakeGoogle(); env.setupReady(); register(env); register(env, 14, "second@example.test");
  env.submitForm(fields(), "staff@example.test", new Date(env.state.now + 1000));
  env.submitForm(fields({ salesYen: "12000", visitors: "22", sameDayCancellations: "0" }), "second@example.test", new Date(env.state.now + 2000));
  assert.match(env.context.previewReport("2026-12-10"), /12,000円/);
  env.submitForm(fields({ salesYen: "0", visitors: "0", sameDayCancellations: "0" }), "staff@example.test", new Date(env.state.now + 3000));
  const message = env.context.previewReport("2026-12-10");
  assert.match(message, /提出店舗数：1／12店舗/); assert.match(message, /売上金額（税込）：0円/);
  assert.equal(savedRows(env).length, 3); assert.equal(savedRows(env)[0][8], 10000); assert.equal(savedRows(env)[1][8], 12000);
});

test("対象外フォームのイベントはプロパティ・回答・確認状態を変えず拒否する", () => {
  const env = createFakeGoogle(); env.setupReady(); const before = preserved(env); const approved = approval(env);
  const event = env.makeEvent(fields(), "staff@example.test"); event.source = { getId: () => "other-form" };
  assert.throws(() => env.context.onSalonFormSubmit_(event), /送信イベント/);
  assert.equal(preserved(env), before); assert.deepEqual(approval(env), approved);
});

test("対象フォームIDが変わったら旧確認を無効化し、新対象の確認前にトリガーを作らない", () => {
  const env = createFakeGoogle(); env.setupReady(); const oldApproval = approval(env); const oldSource = env.state.triggers[0].getTriggerSourceId();
  const { form, ids } = formWithFiveItems(env);
  env.properties.setProperties({ "salon.formId": form.id, "salon.itemIds": JSON.stringify(ids), "salon.responseSheetId": "" });
  assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  assert.equal(approval(env), null); assert.equal(env.state.triggers.length, 1);
  assert.equal(env.state.triggers[0].getTriggerSourceId(), oldSource); assert.notEqual(oldApproval.formId, form.id);
});

test("不明なフォーム・設問IDのキー不整合・5設問不足・ID消失では既存データを変更しない", () => {
  for (const fault of ["wrong-key", "wrong-title", "missing-id", "missing-form"]) {
    const env = createFakeGoogle(); env.setupReady();
    if (fault === "wrong-key") {
      const ids = JSON.parse(env.properties.getProperty("salon.itemIds")); ids.visitors = ids.salesYen;
      env.properties.setProperty("salon.itemIds", JSON.stringify(ids));
    } else if (fault === "wrong-title") env.state.forms.get("form-1").items[0].title = "識別できない設問";
    else if (fault === "missing-id") env.properties.setProperty("salon.itemIds", "{}");
    else env.properties.setProperty("salon.formId", "");
    const before = preserved(env);
    assert.throws(() => env.context.setupTestEnvironment()); assert.equal(approval(env), null); assert.equal(preserved(env), before);
    assert.throws(() => env.context.confirmEmailCollectionSetup()); assert.equal(preserved(env), before);
  }
});

test("収集方式の変更前に明示解除し、再確認では新しい確認日時を記録する", () => {
  const env = createFakeGoogle(); env.setupReady(); const oldTime = approval(env).confirmedAt;
  env.context.resetEmailCollectionConfirmation(); assert.equal(approval(env), null); assert.equal(env.state.triggers.length, 1);
  env.state.now += 10000; assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION");
  env.context.confirmEmailCollectionSetup(); assert.notEqual(approval(env).confirmedAt, oldTime); assert.equal(env.state.triggers.length, 1);
});

test("不正な確認JSON・日時・別対象の確認では通常初期設定が確認済みに復旧しない", () => {
  for (const value of ["broken", JSON.stringify({ formId: "form-1", confirmedAt: "invalid" }),
    JSON.stringify({ formId: "other", confirmedAt: "2026-12-10T00:00:00.000Z" })]) {
    const env = createFakeGoogle(); env.setupReady(); env.properties.setProperty("salon.emailApproval", value);
    assert.equal(env.context.setupTestEnvironment().status, "AWAITING_EMAIL_CONFIRMATION"); assert.equal(approval(env), null);
  }
});

test("本番のフォーム処理はREST・トークン・収集設定の上書きに依存せず、診断は無効のまま", () => {
  const code = fs.readFileSync(path.join(ROOT, "apps-script/Code.gs"), "utf8");
  assert.doesNotMatch(code, /UrlFetchApp|forms\.googleapis\.com|getOAuthToken|setCollectEmail|salonFormsApi_/);
  const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, "gas/appsscript.json"), "utf8"));
  assert.deepEqual(manifest.oauthScopes, ["https://www.googleapis.com/auth/forms", "https://www.googleapis.com/auth/script.scriptapp", "https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/script.external_request"]);
  // 配布物は無効化フラグに依存せず、旧診断そのものを含まない。
  assert.equal(fs.existsSync(path.join(ROOT, "diagnostics/Forms403Diagnostic.gs")), false);
  assert.doesNotMatch(code, /SALON403/);
  for (const dir of ["gas", "apps-script", "apps-script-maintenance"]) {
    for (const file of fs.readdirSync(path.join(ROOT, dir))) {
      assert.doesNotMatch(file, /Forms403Diagnostic/i);
      const source = fs.readFileSync(path.join(ROOT, dir, file), "utf8");
      assert.doesNotMatch(source, /SALON403|diagnoseSalonForms403|forms\.googleapis\.com|getOAuthToken/i);
    }
  }
});
