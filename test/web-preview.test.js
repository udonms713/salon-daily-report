"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { createFakeGoogle } = require("./helpers/fake-google");
const { browser } = require("./helpers/web-browser");
const { createSheetScenario } = require("../samples/sheet-scenarios");

const html = () => fs.readFileSync("apps-script/Headquarters.html", "utf8");
function fixture(number = 4) {
  const prepared = createFakeGoogle(); prepared.setupReady(); prepared.context.setupDailyReports();
  const env = createFakeGoogle({ maintenance: false, persisted: prepared.exportPersistentState() });
  env.state.now = Date.parse("2026-12-11T08:40:00+09:00");
  const ss = env.state.spreadsheets.get(env.properties.getProperty("salon.spreadsheetId"));
  const sheet = ss.getSheetByName("本部報告プレビュー");
  sheet.id = 0; env.properties.setProperty("salon.previewSheetId", "0");
  const rows = createSheetScenario(number);
  env.responseSheet().getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange("C4").setValue("2026-12-10");
  const range = sheet.getRange("C7"); range.setValue(true);
  env.context.onDailyReportEdit_({ source: ss, range, value: "TRUE" });
  return { env, ss, sheet };
}
function snapshot(env) {
  return JSON.stringify({ properties: [...env.state.properties], writes: env.state.writes,
    sheets: [...env.state.spreadsheets.values()].map(ss => ss.sheets.map(s => [s.id, [...s.cells], [...s.formulas]])),
    triggers: env.state.triggers.map(t => [t.getHandlerFunction(), t.getTriggerSourceId()]),
    forms: [...env.state.forms.values()].map(f => [f.id, f.destination, f.items, f.published, f.accepting]) });
}
function plain(value) { return JSON.parse(JSON.stringify(value)); }

// ビルドした実際のHTML内のクライアントを実行する。ブラウザーやGoogle実機の代替証拠にはしない。

function readyData() { return plain(fixture().env.context.getHeadquartersPreview()); }
function assertBlocked(ui, status) {
  assert.equal(ui.elements.get("copyButton").disabled, true);
  assert.equal(ui.elements.get("reportText").textContent, "");
  assert.equal(ui.elements.get("generatedAt").textContent, "—");
  if (status) assert.equal(ui.elements.get("statusText").textContent, status);
}

test("ビルドがHTML/CSS/JSの正本を全文取り込み、外部依存なしの日本語・閲覧専用・レスポンシブ画面を生成する", () => {
  const page = html();
  assert.ok(page.includes("<style>\n" + fs.readFileSync("web/styles.css", "utf8").replace(/\r\n/g, "\n") + "</style>"));
  assert.ok(page.includes("<script>\n" + fs.readFileSync("web/client.js", "utf8").replace(/\r\n/g, "\n") + "</script>"));
  assert.doesNotMatch(page, /<!-- STYLES -->|<!-- SCRIPT -->|<script[^>]+src=|<link[^>]+href=|contenteditable|<form/i);
  assert.match(page, /<html lang="ja">/); assert.match(page, /id="copyButton"[^>]*disabled/);
  assert.match(page, /<pre id="reportText"/); assert.match(page, /white-space: pre-wrap/);
  assert.match(page, /@media \(max-width: 600px\)/); assert.match(page, /min-height: 48px/);
});

test("doGetは生成HTMLとviewportを返し、集計・シート書込・外部通信を行わない", () => {
  const { env } = fixture(); const before = snapshot(env);
  const output = env.context.doGet();
  assert.equal(output.content, html()); assert.equal(output.title, "本部向け日報プレビュー");
  assert.equal(output.meta.name, "viewport"); assert.equal(snapshot(env), before); assert.equal(env.state.apiCalls.length, 0);
});

for (const number of [1, 2, 3, 4]) test(`Web取得ケース${number}：既存期待文と全文一致し、既存集計を再実行しない`, () => {
  const { env } = fixture(number), before = snapshot(env);
  env.context.SalonDailyReport.aggregateDailyReports = () => { throw Error("Webから集計してはいけない"); };
  const data = env.context.getHeadquartersPreview();
  assert.equal(data.report + "\n", fs.readFileSync(`test/expected/case-${number}.txt`, "utf8"));
  assert.equal(data.canCopy, true); assert.equal(data.businessDate, "2026-12-10");
  assert.equal(data.yesterday, "2026-12-10"); assert.equal(data.warning, "");
  assert.equal(data.generatedAt, "2026-12-11 08:40:00");
  assert.equal(JSON.stringify(data), JSON.stringify(plain(data))); assert.equal(snapshot(env), before); assert.equal(env.state.locks, 0);
});

test("シートID0と既存のシート特定を使い、フォームの可用性に依存せず読み取る", () => {
  const { env } = fixture(); env.properties.setProperty("salon.formId", "unavailable");
  const before = snapshot(env); assert.equal(env.context.getHeadquartersPreview().canCopy, true); assert.equal(snapshot(env), before);
});

test("不明な対象・権限相当エラー・タイムゾーン不一致は、詳細を漏らさず失敗して何も変更しない", () => {
  for (const change of [
    f => f.env.properties.setProperty("salon.spreadsheetId", "secret-unavailable-id"),
    f => f.env.properties.setProperty("salon.previewSheetId", ""),
    f => f.sheet.getRange("B2").setValue("別用途"),
    f => { f.ss.zone = "Etc/GMT"; }
  ]) {
    const f = fixture(); change(f); const before = snapshot(f.env);
    assert.throws(() => f.env.context.getHeadquartersPreview(), error => {
      assert.equal(error.message, "プレビューを取得できませんでした。時間をおいて再読み込みしてください。"); return true;
    });
    assert.equal(snapshot(f.env), before); assert.equal(f.env.state.locks, 0);
  }
});

test("集計中・再集計待ち・失敗・未生成・未知の状態では、シートに旧結果があっても本文と日時を返さない", () => {
  const { env, sheet } = fixture();
  for (const state of ["集計中", "日付変更・再集計待ち", "集計失敗", "未生成", "不明な状態"]) {
    sheet.getRange("C5").setValue(state); const before = snapshot(env);
    const data = env.context.getHeadquartersPreview();
    assert.equal(data.canCopy, false); assert.equal(data.report, ""); assert.equal(data.generatedAt, "");
    assert.equal(data.status, state); assert.equal(snapshot(env), before);
  }
});

test("C4と本文先頭の対象日不一致を検知し、連絡事項中の偽の日付では一致扱いしない", () => {
  const { env, sheet } = fixture();
  sheet.getRange("C4").setValue("2026-12-09");
  sheet.getRange("B8").setValue(sheet.getRange("B8").getValue() + "\n対象日：2026-12-09");
  const data = env.context.getHeadquartersPreview();
  assert.equal(data.canCopy, false); assert.equal(data.status, "対象日不一致"); assert.equal(data.report, ""); assert.equal(data.generatedAt, "");
});

test("対象日が空欄・不正・存在しない日は別日に補完しない", () => {
  const { env, sheet } = fixture();
  for (const date of ["", "2026-02-30", "not-a-date", 0]) {
    sheet.getRange("C4").setValue(date); const data = env.context.getHeadquartersPreview();
    assert.equal(data.businessDate, ""); assert.equal(data.status, "対象日不一致"); assert.equal(data.report, ""); assert.equal(data.canCopy, false);
  }
});

test("正常な過去日は前日以外の注意を付け、C4と本文が一致する報告だけ表示・コピーできる", () => {
  const { env } = fixture(); env.state.now = Date.parse("2026-12-14T08:00:00+09:00");
  const data = env.context.getHeadquartersPreview();
  assert.equal(data.businessDate, "2026-12-10"); assert.equal(data.yesterday, "2026-12-13");
  assert.match(data.warning, /前日（2026-12-13）ではありません/); assert.equal(data.canCopy, true);
});

test("生成日時の空欄・不正値は成功扱いせず、Dateセルは日本時間の文字列へ変換する", () => {
  const { env, sheet } = fixture();
  for (const time of ["", "2026-02-30 08:00:00", "2026-12-11 25:00:00", new Date(NaN), 123]) {
    sheet.getRange("C6").setValue(time); const data = env.context.getHeadquartersPreview();
    assert.equal(data.report, ""); assert.equal(data.generatedAt, ""); assert.equal(data.canCopy, false);
  }
  sheet.getRange("C6").setValue(new Date("2026-12-10T23:40:00Z"));
  assert.equal(env.context.getHeadquartersPreview().generatedAt, "2026-12-11 08:40:00");
});

test("初期表示で1回取得し、対象日・状態・日時・報告文を正しく表示する", () => {
  const data = readyData(), ui = browser(); assert.equal(ui.requests.length, 1); assertBlocked(ui, "取得中");
  ui.requests[0].success(data);
  assert.equal(ui.elements.get("businessDate").textContent, data.businessDate);
  assert.equal(ui.elements.get("statusText").textContent, data.status);
  assert.equal(ui.elements.get("generatedAt").textContent, data.generatedAt);
  assert.equal(ui.elements.get("reportText").textContent, data.report);
  assert.equal(ui.elements.get("copyButton").disabled, false); assert.equal(ui.elements.get("dateWarning").hidden, true);
});

test("通常のページ表示では二重取得せず、戻る操作で復元されたときは旧表示を消して取得し直す", () => {
  const ui = browser(); ui.pageshow(false); assert.equal(ui.requests.length, 1);
  ui.requests[0].success(readyData()); ui.pageshow(true);
  assert.equal(ui.requests.length, 2); assertBlocked(ui, "取得中");
  ui.requests[1].failure(Error("unavailable")); assertBlocked(ui, "取得失敗");
});

test("表示・コピー対象は末尾空白、空行、CRLF、日本語、HTML風入力を含め全文一致する", async () => {
  const data = readyData();
  data.report += '\r\n\r\n・青葉店：<img src=x onerror="alert(1)"></script><script>alert(2)</script>&\r\n  末尾空白  ';
  const ui = browser(); ui.requests[0].success(data); await ui.click("copyButton");
  assert.equal(ui.elements.get("reportText").textContent, data.report); assert.deepEqual(ui.copied, [data.report]);
  assert.equal(ui.elements.get("copyFeedback").textContent, "コピーしました");
  assert.equal(ui.elements.get("copySuccessIcon").hidden, false);
});

test("再読み込み開始時点で旧報告・日時を消し、取得失敗後もコピーできない", async () => {
  const ui = browser(); ui.requests[0].success(readyData()); ui.click("reloadButton"); assertBlocked(ui, "取得中");
  await ui.click("copyButton"); assert.equal(ui.copied.length, 0);
  ui.requests[1].failure(Error("secret internal id")); assertBlocked(ui, "取得失敗");
  assert.doesNotMatch(ui.elements.get("notice").textContent, /secret/); assert.equal(ui.elements.get("reloadButton").disabled, false);
});

test("異常状態の応答に旧本文が混入しても、前の成功表示を残さずコピー不可にする", async () => {
  for (const status of ["集計中", "日付変更・再集計待ち", "集計失敗", "対象日不一致"]) {
    const ui = browser(), data = readyData(); ui.requests[0].success(data); ui.click("reloadButton");
    ui.requests[1].success({ ...data, status, canCopy: false, message: "確認が必要です。" });
    assertBlocked(ui, status); await ui.click("copyButton"); assert.equal(ui.copied.length, 0);
  }
});

test("過去日の注意は安全なテキストで明確に表示する", () => {
  const ui = browser(), data = readyData(); data.warning = "前日以外です。<b>対象日を確認</b>";
  ui.requests[0].success(data); assert.equal(ui.elements.get("dateWarning").hidden, false);
  assert.equal(ui.elements.get("dateWarning").textContent, data.warning); assert.equal(ui.elements.get("copyButton").disabled, false);
});

test("欠落・壊れた応答は安全側で取得失敗とし、空本文をコピー可能にしない", () => {
  for (const value of [null, {}, { ...readyData(), report: "" }, { ...readyData(), canCopy: "true" }]) {
    const ui = browser(); ui.requests[0].success(value); assertBlocked(ui, "取得失敗");
  }
});

test("Google接続のないローカルHTMLでも未捕捉例外にならず取得失敗を表示する", () => {
  const ui = browser({ noGoogle: true }); assertBlocked(ui, "取得失敗"); assert.equal(ui.timers.size, 0);
});

test("タイムアウト後の遅い成功応答を採用せず、再試行なら正常に表示できる", () => {
  const ui = browser(); ui.timeout(); assertBlocked(ui, "取得失敗");
  ui.requests[0].success(readyData()); assertBlocked(ui, "取得失敗");
  ui.click("reloadButton"); ui.requests[1].success(readyData()); assert.equal(ui.elements.get("copyButton").disabled, false);
});

test("古いリクエストの成功・失敗が新しい表示を上書きしない", () => {
  const ui = browser(), old = readyData(), latest = { ...old, report: old.report + "\n新しい連絡" };
  ui.click("reloadButton"); assert.equal(ui.requests.length, 1, "取得中の再読込は重複しない");
  ui.pageshow(true); ui.requests[1].success(latest); ui.requests[0].success(old); ui.requests[0].failure(Error("old"));
  assert.equal(ui.elements.get("reportText").textContent, latest.report); assert.equal(ui.elements.get("copyButton").disabled, false);
});

test("クリップボード拒否時は互換コピーへ切替え、全文を保ち一時入力欄を片付ける", async () => {
  const ui = browser({ writeText: () => Promise.reject(Error("denied")) }); const data = readyData(); data.report += "\r\n改行\n";
  ui.requests[0].success(data); await ui.click("copyButton");
  assert.deepEqual(ui.copied, [data.report]); assert.equal(ui.children.length, 0); assert.equal(ui.elements.get("copyButton").disabled, false);
});

test("互換コピーも失敗した場合は成功と表示せず、本文を保ち再試行できる", async () => {
  const ui = browser({ noClipboard: true, execFails: true }); ui.requests[0].success(readyData()); await ui.click("copyButton");
  assert.match(ui.elements.get("copyFeedback").textContent, /コピーできませんでした/); assert.equal(ui.children.length, 0);
  assert.equal(ui.copied.length, 0); assert.equal(ui.elements.get("copyButton").disabled, false);
});

test("コピー中に再取得が失敗しても、遅いコピー完了通知で表示・ボタンを復活させない", async () => {
  let finish; const ui = browser({ writeText: () => new Promise(resolve => { finish = resolve; }) });
  ui.requests[0].success(readyData()); const copying = ui.click("copyButton"); ui.click("reloadButton"); ui.requests[1].failure(Error("unavailable"));
  finish(); await copying; assertBlocked(ui, "取得失敗"); assert.equal(ui.elements.get("copyFeedback").textContent, "");
});

test("表示文字列とコピー用の状態が食い違えばコピーせず、再読込を促す", async () => {
  const ui = browser(); ui.requests[0].success(readyData()); ui.elements.get("reportText").textContent += "変更";
  await ui.click("copyButton"); assertBlocked(ui, "取得失敗"); assert.equal(ui.copied.length, 0);
});

test("Webの公開入口は日報3入口・アカウント2入口・履歴2入口・手動送信1入口・設定と送信履歴3入口・営業日訂正2入口・CSV読取と店舗変更各1入口だけで、トリガー処理は直接公開しない", () => {
  const code = fs.readFileSync("apps-script/Code.gs", "utf8");
  const publicNames = [...code.matchAll(/^function (\w+)\(/gm)].map(m => m[1]).filter(name => !name.endsWith("_"));
  assert.deepEqual(publicNames, ["doGet", "getHeadquartersPreview", "recalculateHeadquartersReport", "getStoreAccounts", "saveStoreAccount", "getResponseHistory", "setResponseCancellation", "sendChatworkReport", "getChatworkSettings", "saveChatworkSettings", "getChatworkHistory", "previewBusinessDateChange", "saveBusinessDateChange", "exportHistoryCsv", "saveStoreChange"]);
  const maintenance = fs.readFileSync("apps-script-maintenance/Code.gs", "utf8");
  const maintenanceNames = [...maintenance.matchAll(/^function (\w+)\(/gm)].map(m => m[1]).filter(name => !name.endsWith("_"));
  assert.deepEqual(maintenanceNames.sort(), ["installSampleStores","migrateStoreMaster","setupTestEnvironment", "confirmEmailCollectionSetup", "resetEmailCollectionConfirmation",
    "previewReport", "previewFromSheet", "setupDailyReports", "verifySheetScenarios", "prepareSmokeTest", "verifySmokeTest", "doGet", "getHeadquartersPreview", "recalculateHeadquartersReport", "getStoreAccounts", "saveStoreAccount", "getResponseHistory", "setResponseCancellation", "sendChatworkReport", "getChatworkSettings", "saveChatworkSettings", "getChatworkHistory", "previewBusinessDateChange", "saveBusinessDateChange", "exportHistoryCsv", "saveStoreChange"].sort());
  const client = fs.readFileSync("web/client.js", "utf8") + fs.readFileSync("web/accounts.js", "utf8") + fs.readFileSync("web/history.js", "utf8");
  assert.match(client, /\.getResponseHistory\(request\)/);
  assert.match(client, /\.exportHistoryCsv\(request\)/);
  assert.doesNotMatch(client, /\.salonCsv\w+_\(/);
  assert.match(client, /\.setResponseCancellation\(request\)/);
  assert.match(client, /\.getStoreAccounts\(true\)/);
  assert.match(client, /\.saveStoreAccount\(request\)/);
  assert.match(client, /\.getHeadquartersPreview\(\)/);
  for (const name of maintenanceNames.filter(n => !publicNames.includes(n))) assert.ok(!client.includes(name + "("));
  assert.doesNotMatch(client, /innerHTML|insertAdjacentHTML|document\.write|eval\(/);
});

test("コピーは報告文の見出し内に1個だけ置き、SVG・短い表示・全文コピーのアクセシブル名を持つ", () => {
  const page = html();
  assert.equal((page.match(/id="copyButton"/g) || []).length, 1);
  const heading = page.slice(page.indexOf('<div class="report-heading">'), page.indexOf('<pre id="reportText"'));
  assert.match(heading, /id="copyButton"/); assert.match(heading, /aria-label="報告文を全文コピー"/);
  assert.match(heading, /<svg class="copy-icon"[^>]+aria-hidden="true"/); assert.match(heading, /<span>コピー<\/span>/);
  assert.match(heading, /id="copyFeedback" role="status" aria-live="polite"><\/span>/);
  const summary = page.slice(page.indexOf('id="previewPanel"'), page.indexOf('class="card report-card"'));
  assert.doesNotMatch(summary, /id="copyButton"/); assert.match(summary, /id="reloadButton"/);
  assert.doesNotMatch(page, /集計済みの報告文を確認して|この画面から日付変更/);
});

test("正常時は重複説明を隠し、過去日の注意と報告文を維持する", () => {
  const ui = browser(), data = readyData(); data.warning = "前日以外の営業日です。";
  ui.requests[0].success(data);
  assert.equal(ui.elements.get("notice").hidden, true); assert.equal(ui.elements.get("notice").textContent, "");
  assert.equal(ui.elements.get("dateWarning").hidden, false); assert.equal(ui.elements.get("copyButton").disabled, false);
  assert.equal(ui.elements.get("reportText").textContent, data.report);
});

test("成功時だけチェックとコピーしましたを一時表示し、2500ms後は通常状態へ戻る", async () => {
  const ui = browser(), data = readyData(); ui.requests[0].success(data); await ui.click("copyButton");
  assert.equal(ui.elements.get("copySuccessIcon").hidden, false); assert.equal(ui.elements.get("copyFeedback").hidden, false);
  assert.equal(ui.elements.get("copyFeedback").textContent, "コピーしました");
  ui.timeout(2500);
  assert.equal(ui.elements.get("copyFeedback").textContent, ""); assert.equal(ui.elements.get("copyFeedback").hidden, false);
  assert.equal(ui.elements.get("copySuccessIcon").hidden, true); assert.equal(ui.elements.get("copyButton").disabled, false);
  assert.equal(ui.elements.get("reportText").textContent, data.report); assert.deepEqual(ui.copied, [data.report]);
});

test("連続コピーでも成功通知タイマーとクリックイベントを重複登録しない", async () => {
  const ui = browser(), data = readyData(); ui.requests[0].success(data);
  await ui.click("copyButton"); await ui.click("copyButton");
  assert.equal(ui.registrations.get("copyButton:click"), 1); assert.equal(ui.registrations.get("reloadButton:click"), 1);
  assert.equal(ui.timers.size, 1); assert.deepEqual(ui.copied, [data.report, data.report]);
  ui.click("reloadButton"); assert.equal(ui.elements.get("copySuccessIcon").hidden, true);
  assert.equal(ui.elements.get("copyFeedback").textContent, ""); assert.equal(ui.timers.size, 1);
  ui.requests[1].success(data); await ui.click("copyButton"); assert.equal(ui.registrations.get("copyButton:click"), 1);
});

test("コピー失敗時はチェックや成功文を表示せず、再操作で正常に回復する", async () => {
  const options = { noClipboard: true, execFails: true }; const ui = browser(options), data = readyData(); ui.requests[0].success(data);
  await ui.click("copyButton"); assert.equal(ui.elements.get("copySuccessIcon").hidden, true);
  assert.doesNotMatch(ui.elements.get("copyFeedback").textContent, /コピーしました/); assert.equal(ui.elements.get("copyButton").disabled, false);
  options.execFails = false; await ui.click("copyButton");
  assert.deepEqual(ui.copied, [data.report]); assert.equal(ui.elements.get("copySuccessIcon").hidden, false);
});

test("コピーの完了待ちに再度押しても処理は1回で、画面用の文字列を混ぜない", async () => {
  let finish, calls = 0, copied; const ui = browser({ writeText: text => { calls++; copied = text; return new Promise(resolve => { finish = resolve; }); } });
  const data = readyData(); ui.requests[0].success(data); const first = ui.click("copyButton"); await ui.click("copyButton");
  assert.equal(calls, 1); assert.equal(copied, data.report); finish(); await first;
  assert.equal(ui.elements.get("copyButton").disabled, false);
});

test("本文は切り詰めず、見出しを通常フロー内で追従させ、内部スクロールを作らない", () => {
  const css = fs.readFileSync("web/styles.css", "utf8");
  const heading = css.match(/\.report-heading \{([^}]+)\}/)[1], report = css.match(/pre \{([^}]+)\}/)[1];
  assert.match(heading, /position: sticky/); assert.match(heading, /top: 0/); assert.match(heading, /grid-template-columns: minmax\(0, 1fr\) auto/);
  assert.match(report, /white-space: pre-wrap/); assert.match(report, /overflow-wrap: anywhere/);
  assert.match(css, /#sendDialog \.send-details \{[^}]*overflow-y: auto/);
  assert.doesNotMatch(css.replace(/^#sendDialog[^\n]+/gm, ""), /max-height|text-overflow|line-clamp|overflow(?:-y)?:\s*(?:auto|scroll|hidden)/);
  assert.match(report, /scroll-margin-top:/);
});
