"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const { browser } = require("./helpers/web-browser"); // Node VM のみ
const { deliveryDemo } = require("../scripts/local-preview");

const { fixture } = require("./helpers/delivery");

test("運用版で保存済み原文を1回だけ送信。再読込・別タブ・再起動後も履歴を復元", () => {
  const f = fixture(), p = f.recalc(), req = f.request(p);
  assert.equal(p.chatwork.status, "未送信");
  assert.equal(f.ledger(), null);
  const triggers = f.e.state.triggers.length;
  assert.equal(f.send(req).status, "送信済み");
  assert.equal(f.calls.length, 2);
  assert.ok(f.calls.every(x => x.pending === "送信中" && x.locked && x.secure));
  assert.equal(f.read().snapshot, p.snapshot);
  assert.equal(f.read().chatwork.status, "送信済み 2026/12/11 08:40");
  assert.equal(f.read().chatwork.canSend, false);
  f.send(req); f.send();
  assert.deepEqual(f.sent, [p.report]);
  assert.equal(f.rows()[0][6], p.report);
  assert.equal(f.rows()[0][10], "9223372036854775810");
  assert.equal(f.e.state.triggers.length, triggers);
  const fresh = fixture(f.e.exportPersistentState());
  assert.equal(fresh.read().chatwork.canSend, false);
  fresh.send(req);
  assert.equal(fresh.calls.length, 0);
});

test("日付・本文・確認値・送信先の改変、未集計、別画面での再集計を拒否", () => {
  const f = fixture();
  f.send({}); const p = f.recalc(), req = f.request(p);
  for (const patch of [{ body: "任意" }, { room: "1" }, { businessDate: "2026-12-09" }, { confirmation: "0".repeat(64) }]) {
    f.send({ ...req, ...patch });
  }
  f.props.setProperty("CHATWORK_ROOM_ID", "323"); f.send(req);
  f.props.setProperty("CHATWORK_ROOM_ID", "322");
  f.preview.getRange("C4").setValue("2026-12-01"); f.send(req);
  f.preview.getRange("C4").setValue(p.businessDate);
  f.preview.getRange("C7").setValue(true); f.send(req);
  f.preview.getRange("C7").setValue(false);
  f.preview.getRange("B8").setValue(p.report + "更新"); f.send(req);
  f.recalc(); f.send(req);
  assert.equal(f.calls.length, 0);
  assert.equal(f.ledger(), null);
});

test("本人照合中に日報や宛先が変わってもPOSTしない", () => {
  for (const change of [f => f.preview.getRange("B8").setValue("更新"), f => f.props.setProperty("CHATWORK_ROOM_ID", "12")]) {
    const f = fixture(); f.recalc();
    f.mock.me = () => { change(f); return { room_id: 322 }; };
    assert.equal(f.send().status, "送信失敗");
    assert.equal(f.sent.length, 0);
  }
});

test("同一内容の再集計は再送禁止。訂正後と原文に戻った場合は直近成功と比較し訂正版を各1回", () => {
  const f = fixture(), p = f.recalc();
  f.send();
  f.e.state.now += 120000;
  const again = f.recalc();
  assert.notEqual(again.generatedAt, p.generatedAt);
  assert.equal(again.report, p.report);
  assert.equal(again.chatwork.canSend, false);
  const b = p.report.replace("122,000円","215,000円");
  assert.notEqual(b, p.report);
  for (const report of [b, p.report]) {
    f.preview.getRange("B8").setValue(report);
    assert.equal(f.read().chatwork.status, "送信後に内容変更あり");
    assert.equal(f.send().status, "送信済み");
    assert.equal(f.read().chatwork.canSend, false);
    f.send();
  }
  assert.deepEqual(f.sent, [p.report, "【訂正版】\n" + b, "【訂正版】\n" + p.report]);
  assert.equal(f.rows().length, 3);
  assert.equal(f.rows()[0][7], f.rows()[2][7]);
});

test("設定不備・本人不一致・本人通信失敗・API拒否を区別し、秘密情報を返さない", () => {
  for (const cause of ["token","room","mismatch","get","post"]) {
    const f = fixture(); f.recalc();
    if (cause === "token") f.props.deleteProperty("CHATWORK_API_TOKEN");
    if (cause === "room") f.props.deleteProperty("CHATWORK_ROOM_ID");
    if (cause === "mismatch") f.mock.me = () => ({room_id: 999});
    if (cause === "get") f.mock.me = s => { throw Error("PRIVATE_RESPONSE"+s); };
    if (cause === "post") f.mock.post = s => ({ code: 403, error: "PRIVATE_RESPONSE"+s });
    assert.notEqual(f.send().status, "送信済み");
    assert.equal(f.sent.length, cause === "post" ? 1 : 0);
    if (cause === "room") assert.equal(f.read().chatwork.canSend, false);
    else assert.equal(f.read().chatwork.status, "送信失敗");
  }
});

test("排他と送信中記録で同時送信を拒否。送信結果不明の再起動後も再送禁止", () => {
  for (const mode of ["lost","bad","write","flush"]) {
    const f = fixture(), req = f.request(f.recalc());
    let nested;
    f.mock.post = s => {
      nested = f.c.sendChatworkReport(req);
      if (mode === "lost") throw Error("PRIVATE_RESPONSE"+s);
      if (mode === "bad") return { message_id: null };
      if (mode === "write") {
        const sheet = f.ledger(), range = sheet.getRange.bind(sheet);
        sheet.getRange = (...args) => { if (args[1] === 9) throw Error(s); return range(...args); };
      }
      if (mode === "flush") f.c.SpreadsheetApp.flush = () => { throw Error(s); };
      return { message_id: "83" };
    };
    assert.equal(f.send(req).status, "送信結果要確認");
    assert.notEqual(nested.status, "送信済み");
    assert.equal(f.sent.length, 1);
    const fresh = fixture(f.e.exportPersistentState());
    assert.equal(fresh.read().chatwork.canSend, false);
    if (mode !== "flush") assert.equal(fresh.read().chatwork.status, "送信結果要確認");
    fresh.send(req); fresh.send();
    assert.equal(fresh.sent.length, 0);
  }
});

test("送信前の永続化失敗や同名別用途シートで通信せず、既存セルを保全", () => {
  const f = fixture(); const req = f.request(f.recalc());
  f.c.SpreadsheetApp.flush = () => { throw Error("PRIVATE_RESPONSE"); };
  f.send(req);
  assert.equal(f.calls.length, 0);
  const g = fixture(); const r = g.request(g.recalc());
  g.ss.insertSheet("Chatwork送信履歴").getRange("A1").setValue("別用途");
  g.send(r);
  assert.equal(g.calls.length, 0);
  assert.equal(g.ledger().getRange("A1").getValue(), "別用途");
  assert.equal(g.read().canCopy, true);
});

function uiFor(p) {
  const ui = browser(), el = id => ui.elements.get(id);
  ui.requests[0].success(p);
  el("sendDialog").getBoundingClientRect = () => ({ left: 20, top: 20, right: 300, bottom: 500 });
  return { ui, el, click: ui.click, event: (name, e) => el("sendDialog").listeners.get(name)(e) };
}

test("確認を開くだけでは未送信。キャンセル、背景、Esc、日付変更、0店舗の注意を検証", () => {
  const f = fixture(), p = f.recalc("2026-12-01");
  const { ui, el, click, event } = uiFor(p);
  for (const cancel of [() => click("sendCancel"), () => event("cancel", {preventDefault(){}}),
    () => event("click", { target: el("sendDialog"), clientX: 2, clientY: 10 })]) {
    click("sendButton");
    assert.equal(el("sendDialog").open, true);
    assert.equal(el("sendText").textContent, p.report);
    assert.match(el("sendWarning").textContent, /0店舗/);
    event("click", { target: el("sendDialog"), clientX: 80, clientY: 110 });
    assert.equal(el("sendDialog").open, true);
    cancel(); click("sendConfirm");
    assert.equal(el("sendDialog").open, false);
    assert.equal(ui.requests.length, 1);
  }
  ui.changeDate("2026-12-02");
  assert.equal(el("sendButton").disabled, true);
  click("sendButton"); click("sendConfirm");
  assert.equal(ui.requests.length, 1);
  assert.equal(f.calls.length, 0);
  assert.equal(f.send().status, "送信済み");
});

test("長文・改行・記法・HTMLを文字列で提示。連打と送信中の閉鎖を防ぎ、確認全文とPOSTを照合", async () => {
  const f = fixture(), p = f.recalc();
  const body = p.report + "\n[To:123] [info] <b>注意</b> &\n" + "折り返し".repeat(2000);
  f.preview.getRange("B8").setValue(body);
  const { ui, el, click, event } = uiFor(f.read());
  await click("copyButton"); assert.deepEqual(ui.copied, [body]);
  click("sendButton"); click("sendButton");
  assert.match(el("sendWarning").textContent, /メンション/);
  assert.equal(el("sendText").textContent, body);
  click("sendConfirm"); click("sendConfirm"); click("sendCancel");
  event("cancel", {preventDefault(){}});
  assert.equal(el("sendDialog").open, true);
  assert.equal(el("sendStatus").textContent, "送信中");
  assert.equal(ui.requests.length, 2);
  const send = ui.requests[1];
  assert.deepEqual(Object.keys(send.request).sort(), ["businessDate","confirmation","snapshot"]);
  send.success(f.send(send.request));
  assert.equal(f.sent[0], body);
  assert.equal(el("sendDialog").open, false);
  ui.requests[2].success(f.read());
  assert.match(el("sendStatus").textContent, /送信済み/);
  assert.equal(el("sendButton").disabled, true);
  assert.equal(el("copyButton").disabled, false);
});

test("確認後の更新を拒否し、古い応答や成功後の応答消失から再送しない", () => {
  const f = fixture(), p = f.recalc();
  const { ui, click, el } = uiFor(p);
  click("sendButton"); click("sendConfirm");
  const next = f.recalc();
  ui.requests[1].success(f.send(ui.requests[1].request));
  assert.match(el("sendStatus").textContent, /再確認/);
  assert.equal(f.sent.length, 0);
  click("reloadButton"); ui.requests[2].success(next);
  click("sendButton"); click("sendConfirm");
  const send = ui.requests[3], result = f.send(send.request);
  ui.timeout(65000);
  assert.equal(el("sendStatus").textContent, "送信結果要確認");
  send.success(result);
  assert.equal(el("sendButton").disabled, true);
  click("reloadButton"); ui.requests[4].success(f.read());
  click("sendButton"); click("sendConfirm");
  assert.equal(f.sent.length, 1);
  assert.equal(ui.requests.length, 5);
});

test("模擬画面の5状態と訂正後の実集計・確認文・送信履歴が一致する", () => {
  const e = deliveryDemo(Date.parse("2026-12-18T14:30:00+09:00")), c = e.context;
  const current = () => c.getHeadquartersPreview();
  const day = d => c.recalculateHeadquartersReport({businessDate:"2026-12-"+d, snapshot:current().snapshot});
  assert.equal(current().chatwork.status, "未送信");
  assert.match(day("16").chatwork.status, /送信済み/);
  assert.equal(day("14").chatwork.status, "送信結果要確認");
  assert.match(day("03").report, /提出店舗数：0／12店舗/);
  const correction = day("15"), { ui, el, click } = uiFor(correction);
  assert.equal(el("sendStatus").textContent, "送信後に内容変更あり");
  click("sendButton");
  assert.match(el("sendPrevious").textContent,/前回送信済み.*訂正版/);
  assert.equal(el("sendText").textContent, "【訂正版】\n" + correction.report);
  click("sendConfirm");
  const result = c.sendChatworkReport(ui.requests[1].request);
  assert.equal(result.status, "送信済み");
  const rows = c.salonDailyTarget_().ss.getSheetByName("Chatwork送信履歴").getDataRange().getValues();
  assert.equal(rows.at(-1)[6], el("sendText").textContent);
  assert.equal(current().chatwork.canSend, false);
});

test("既知の拒否は失敗として復元。以前の確認値では再試行せず、再確認した手動操作だけを許可", () => {
  const f = fixture(), req = f.request(f.recalc());
  f.mock.post = () => ({ code: 429 });
  assert.equal(f.send(req).status, "送信失敗");
  assert.equal(f.read().chatwork.status, "送信失敗");
  delete f.mock.post;
  assert.equal(f.send(req).status, "再確認が必要");
  assert.equal(f.sent.length, 1);
  assert.equal(f.send().status, "送信済み");
  assert.equal(f.rows()[0][8], "送信失敗");
  assert.equal(f.rows()[1][8], "送信済み");
  assert.equal(f.sent.length, 2);
});

test("確認ダイアログの本文や日付が変わった場合は確定不可。狭幅・スクロールの指定と秘密情報の分離", () => {
  const f = fixture(), p = f.recalc();
  for (const id of ["sendText", "sendDate", "reportText"]) {
    const {click, el, ui} = uiFor(p);
    click("sendButton");
    el(id).textContent += "変更";
    click("sendConfirm");
    assert.equal(ui.requests.length, 1);
    assert.equal(el("sendButton").disabled, true);
  }
  const page = f.c.doGet().content;
  assert.doesNotMatch(page, /CHATWORK_API_TOKEN|CHATWORK_ROOM_ID|x-chatworktoken|api\.chatwork\.com|sendChatworkTest_/i);
  assert.match(page, /id="copyButton"[^]*?id="sendButton"[^]*?<svg/);
  assert.match(page, /#sendDialog \.send-details \{[^}]*overflow-y: auto/);
  assert.match(page, /@media \(max-width: 600px\)[^]*?\.report-heading \{ grid-template-columns: minmax\(0, 1fr\);/);
  assert.match(page, /\.report-buttons \{[^}]*flex-wrap: wrap/);
});
