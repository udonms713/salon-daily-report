"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { fixture } = require("./helpers/delivery");
const { createFakeGoogle } = require("./helpers/fake-google");

const key = "salon.chatworkHistorySheetId";
const name = "Chatwork送信履歴";
const date = "2026-12-10";
function morning(f) {
  f.props.setProperty("salon.chatworkAuto", "ON");
  return f.c.runDailyReports_();
}
function copyRows(sheet) { return JSON.stringify(sheet.getDataRange().getValues()); }
function change(f) {
  f.e.responseSheet().getRange(3,4).setValue(99999);
  return f.recalc();
}

test("初回許可は新規ブックだけ。読取では作成せず、初送信で台帳IDに切り替える", () => {
  const f = fixture();
  assert.equal(f.props.getProperty(key), "NEW");
  const p = f.recalc();
  assert.equal(f.ledger(), null);
  assert.equal(f.send().status, "送信済み");
  assert.equal(f.props.getProperty(key), String(f.ledger().getSheetId()));
  assert.equal(f.rows()[0].length, 12);
  assert.equal(morning(f), p.report);
  assert.deepEqual(f.sent, [p.report]);
  const again = createFakeGoogle({ persisted: f.e.exportPersistentState() });
  again.context.setupTestEnvironment();
  assert.equal(again.properties.getProperty(key), f.props.getProperty(key));
});

test("既存のID未登録・履歴消失では再設定後も新規扱いにせず集計とCSVを維持", () => {
  const f = fixture();
  f.props.deleteProperty(key);
  const again = createFakeGoogle({ persisted: f.e.exportPersistentState() });
  again.context.setupTestEnvironment();
  assert.equal(again.properties.getProperty(key), null);
  const g = fixture(again.exportPersistentState());
  const p = g.recalc();
  assert.equal(p.canCopy, true);
  assert.match(p.chatwork.status, /送信履歴要確認/);
  assert.equal(p.chatwork.canSend, false);
  assert.equal(morning(g), p.report);
  assert.equal(g.calls.length, 0);
  assert.equal(g.ledger(), null);
  assert.ok(g.c.exportHistoryCsv({start:date, end:date, storeId:"", format:"日別集計"}).csv);
});

for (const unknown of [false, true]) test("旧12列を管理者がIDで引き継ぐ。初回の結果は" + (unknown ? "不明" : "成功"), () => {
  const f = fixture();
  const p = f.recalc();
  if (unknown) f.mock.post = () => { throw Error("PRIVATE_RESPONSE"); };
  f.send();
  const original = copyRows(f.ledger());
  const id = String(f.ledger().getSheetId());
  f.props.deleteProperty(key);
  const g = fixture(f.e.exportPersistentState());
  assert.equal(g.read().chatwork.canSend, false);
  assert.match(g.read().chatwork.status, /ID/);
  morning(g);
  assert.equal(g.calls.length, 0);
  assert.equal(g.props.getProperty(key), null);
  g.props.setProperty(key, id); // 旧環境での事前登録
  const h = fixture(g.e.exportPersistentState());
  assert.equal(morning(h), p.report);
  assert.match(h.read().chatwork.status, unknown ? /送信結果要確認/ : /送信済み/);
  assert.equal(h.read().chatwork.canSend, false);
  h.send();
  const updated = change(h);
  morning(h);
  assert.equal(h.calls.length, 0);
  assert.equal(copyRows(h.ledger()), original);
  assert.equal(updated.chatwork.canSend, !unknown);
  h.send();
  assert.deepEqual(h.sent, unknown ? [] : ["【訂正版】\n" + updated.report]);
  assert.equal(h.rows()[0][6], p.report);
});

const faults = {
  "改名": (f,s) => { s.setName("退避"); return () => s.setName(name); },
  "削除": (f,s) => {
    f.ss.sheets = f.ss.sheets.filter(x => x !== s);
    return () => f.ss.sheets.push(s);
  },
  "同名別シート": (f,s) => {
    s.setName("退避");
    const other = f.ss.insertSheet(name);
    other.getRange(1,1,2,12).setValues(s.getDataRange().getValues());
    other.getRange(2,2).setValue("2026-01-01");
    const copy = copyRows(other);
    return () => { assert.equal(copyRows(other), copy); other.setName("別物"); s.setName(name); };
  },
  "ヘッダー破損": (f,s) => {
    s.getRange("A1").setValue("変更");
    return () => s.getRange("A1").setValue("送信管理ID");
  },
  "取得失敗": (f,s) => {
    const old = s.getDataRange;
    s.getDataRange = () => { throw Error("PRIVATE_RESPONSE"); };
    return () => { s.getDataRange = old; };
  },
  "ID異常": (f,s) => {
    f.props.setProperty(key, "not-a-sheet");
    return () => f.props.setProperty(key, String(s.getSheetId()));
  }
};
for (const [label, breakSheet] of Object.entries(faults)) test("台帳" + label + "で通常・訂正版・自動を停止、原本復旧後に再判定", () => {
  const f = fixture();
  const p = f.recalc();
  f.send();
  const s = f.ledger(), original = copyRows(s);
  const corrected = change(f);
  assert.equal(corrected.chatwork.correction, true);
  const correction = f.request(corrected);
  const normal = f.request(f.recalc("2026-12-09"));
  f.calls.length = 0;
  const undo = breakSheet(f,s), count = f.ss.sheets.length;
  const manual = f.c.sendChatworkReport(normal);
  f.recalc();
  const revised = f.c.sendChatworkReport(correction);
  assert.equal(morning(f), corrected.report);
  const blocked = f.read();
  assert.equal(f.calls.length, 0);
  assert.equal(f.ss.sheets.length, count);
  assert.match(manual.message, /送信履歴要確認/);
  assert.match(revised.message, /送信履歴要確認/);
  assert.match(f.c.getChatworkSettings().last, /送信履歴要確認/);
  assert.equal(blocked.chatwork.canSend, false);
  assert.equal(blocked.canCopy, true);
  assert.ok(!JSON.stringify([blocked, manual, revised, f.e.state.logs]).includes("PRIVATE_RESPONSE"));
  assert.throws(() => f.c.getChatworkHistory(), /履歴/);
  undo();
  assert.equal(copyRows(s), original);
  assert.equal(f.read().chatwork.correction, true);
  morning(f);
  assert.equal(f.calls.length, 0);
  f.send();
  assert.deepEqual(f.sent, [p.report, "【訂正版】\n" + corrected.report]);
});

for (const unknown of [false, true]) test("同じ本文の再送を改名後も禁止、復旧時も" + (unknown ? "結果不明" : "成功") + "を維持", () => {
  const f = fixture();
  f.recalc();
  if (unknown) f.mock.post = () => { throw Error("PRIVATE_RESPONSE"); };
  f.send();
  const s = f.ledger(), before = copyRows(s);
  s.setName("旧履歴");
  morning(f);
  assert.equal(f.calls.length, 2);
  assert.equal(f.ledger(), null);
  s.setName(name);
  morning(f);
  assert.equal(f.calls.length, 2);
  assert.equal(copyRows(s), before);
});

test("本人照合中の履歴改名ではPOSTせず、原本の送信中を保持", () => {
  const f = fixture();
  f.mock.me = () => { f.ledger().setName("改名"); return {room_id:322}; };
  morning(f);
  assert.equal(f.calls.length, 1);
  assert.equal(f.sent.length, 0);
  assert.equal(f.ss.getSheetByName("改名").getRange("I2").getValue(), "送信中");
});

test("ID登録に失敗した初回は外部通信せず再実行でも別台帳を作らない", () => {
  const f = fixture(), set = f.props.setProperty;
  f.props.setProperty = (k,v) => { if (k === key) throw Error("PRIVATE_RESPONSE"); return set(k,v); };
  morning(f);
  const sheet = f.ledger();
  morning(f);
  assert.equal(f.calls.length, 0);
  assert.equal(f.ledger(), sheet);
  assert.equal(f.read().chatwork.canSend, false);
});

test("既存台帳ID 0 でも成功履歴を保護する", () => {
  const f = fixture();
  morning(f);
  f.ledger().id = 0;
  f.props.setProperty(key,"0");
  morning(f);
  assert.match(f.read().chatwork.status,/送信済み/);
  assert.equal(f.sent.length,1);
});

test("朝、Web、C7の日報を維持し、本文・売上・連絡・認証情報をログから分離", () => {
  const f = fixture(), marker = "連絡_非公開@example.test";
  f.e.responseSheet().getRange(3,7).setValue(marker);
  const p = f.recalc();
  assert.match(p.report, /122,000円/);
  assert.ok(p.report.includes(marker));
  const check = f.preview.getRange("C7").setValue(true);
  assert.equal(f.c.onDailyReportEdit_({source:f.ss, range:check, value:"TRUE"}), p.report);
  assert.equal(morning(f), p.report);
  assert.deepEqual(f.sent, [p.report]);
  assert.equal(f.read().report, p.report);
  assert.equal(f.rows()[0][6], p.report);
  const logs = f.e.state.logs.join("\n");
  for (const value of [p.report, marker, "122,000", "122000", f.props.getProperty("CHATWORK_API_TOKEN")])
    assert.ok(!logs.includes(value));
  assert.match(logs, /自動集計/);
  assert.match(logs, /手動再集計/);
  assert.ok(logs.includes(date));
});

test("集計中の生例外をログ・再送判定・失敗表示に残さない", () => {
  const f = fixture();
  f.c.SalonDailyReport.formatReport = () => { throw Error("PRIVATE_RESPONSE"); };
  assert.throws(() => morning(f), e => !e.message.includes("PRIVATE_RESPONSE"));
  assert.equal(f.calls.length, 0);
  assert.ok(!JSON.stringify([f.e.state.logs,f.preview.getRange("B8").getValue(),f.c.getChatworkSettings()]).includes("PRIVATE_RESPONSE"));
});

// 模擬シートも実際の設定行数を上限にし、範囲外書込や既存行への書式指定を検出する。
function bounded(max, last) {
  const f = fixture(), sheet = f.e.savedSheet();
  f.e.accountsSheet().getRange(2,3).setValue("staff@example.test");
  if (last > 1) sheet.getRange(last,1).setValue("既存の回答");
  const range = sheet.getRange.bind(sheet), expanded = [], formatted = [];
  sheet.getMaxRows = () => max;
  sheet.insertRowsAfter = (row,n) => {
    assert.equal(f.e.state.locks,1);
    assert.equal(row,max);
    assert.ok(n>0);
    expanded.push(row);
    max += n;
  };
  sheet.getRange = (row,col,height,width) => {
    if (typeof row === "number" && row+(height||1)-1 > max) throw Error("範囲外");
    const r = range(row,col,height,width);
    r.setNumberFormat = () => { formatted.push([row,col]); return r; };
    return r;
  };
  const submit = (id,email="staff@example.test",salesYen=0) => f.c.onSalonFormSubmit_(f.e.makeEvent(
    {businessDate:date, salesYen, visitors:0, sameDayCancellations:0, notes:"連絡"},email,undefined,id));
  return {f, sheet, expanded, formatted, submit};
}

for (const size of [7,1000,1200]) test("日報保存の最終行前後と拡張後の連続受付・重複防止 上限"+size, () => {
  const {f,sheet,expanded,formatted,submit} = bounded(size,size-2);
  const raw = copyRows(f.e.responseSheet());
  const before = sheet.getRange(1,1,size-2,12).getValues();
  submit("a"); submit("b",undefined,800);
  assert.equal(sheet.getLastRow(),size);
  assert.equal(sheet.getRange(size-1,9).getValue(),0);
  assert.equal(sheet.getRange(size,9).getValue(),800);
  submit("b");
  assert.deepEqual(expanded,[]);
  submit("c","other@example.test");
  submit("d");
  assert.equal(sheet.getLastRow(),size+2);
  assert.equal(sheet.getRange(size+1,6).getValue(),"要確認");
  assert.equal(sheet.getRange(size+2,6).getValue(),"照合済み");
  assert.deepEqual(expanded,[size]);
  assert.deepEqual(formatted, [size-1,size,size+1,size+2].map(n=>[n,2]));
  assert.deepEqual(sheet.getRange(1,1,size-2,12).getValues(),before);
  assert.equal(copyRows(f.e.responseSheet()),raw);
});

test("行追加失敗は成功扱いせず、再処理でも上書き・重複なし", () => {
  const {f,sheet,submit} = bounded(5,5), expand = sheet.insertRowsAfter, original = copyRows(sheet);
  sheet.insertRowsAfter = () => { throw Error("PRIVATE_RESPONSE"); };
  assert.throws(() => submit("x"), e => /行追加/.test(e.message) && !e.message.includes("PRIVATE_RESPONSE"));
  assert.equal(copyRows(sheet),original);
  assert.equal(f.e.state.locks,0);
  sheet.insertRowsAfter = expand;
  submit("x"); submit("x");
  assert.equal(sheet.getLastRow(),6);
});

test("回答の同時到着はロック取得後にのみ行を決め、別IDの上書きなし", () => {
  const {f,sheet,submit} = bounded(2,2), expand = sheet.insertRowsAfter;
  let blocked = false;
  sheet.insertRowsAfter = (n,k) => {
    assert.throws(()=>submit("second"),/Nested lock/);
    blocked = true;
    expand(n,k);
  };
  submit("first"); submit("second"); submit("first");
  assert.ok(blocked);
  assert.equal(sheet.getLastRow(),4);
  assert.match(sheet.getRange(3,1).getValue(),/:first$/);
  assert.match(sheet.getRange(4,1).getValue(),/:second$/);
  assert.equal(f.e.state.locks,0);
});

test("移行済みの翌朝は前日分を1回だけ送信し実績のある旧行と設定を保つ", () => {
  const f = fixture();
  f.recalc("2026-12-09");
  f.send();
  const old = f.rows()[0];
  f.props.deleteProperty(key);
  f.props.setProperty("salon.chatworkAuto","ON");
  const id = String(f.ledger().getSheetId());
  f.props.setProperty(key,id);
  const g = fixture(f.e.exportPersistentState());
  const before = g.e.state.triggers.length;
  const report = g.c.runDailyReports_();
  g.c.runDailyReports_();
  assert.equal(g.props.getProperty(key),id);
  assert.equal(g.props.getProperty("salon.chatworkAuto"),"ON");
  assert.equal(g.e.state.triggers.length,before);
  assert.equal(g.rows().length,2);
  assert.deepEqual(g.rows()[0],old);
  assert.equal(g.rows()[1][1],date);
  assert.equal(g.rows()[1][4],"自動");
  assert.deepEqual(g.sent,[report]);
  assert.equal(report,g.read().report);
});

test("ID取得エラー時の訂正版は有効な確認値でも送信せず、営業日訂正の確認と計算は維持", () => {
  const f = fixture();
  f.recalc(); f.send();
  const corrected = change(f), req = f.request(corrected);
  assert.equal(corrected.chatwork.canSend,true);
  assert.equal(corrected.chatwork.correction,true);
  const get = f.props.getProperty;
  f.props.getProperty = k => { if (k === key) throw Error("PRIVATE_RESPONSE"); return get(k); };
  assert.match(f.c.sendChatworkReport(req).message,/送信履歴要確認/);
  const d = f.c.getResponseHistory({storeId:"salon-01",date});
  const plan = f.c.previewBusinessDateChange({date,storeId:d.storeId,id:d.records[0].id,
    snapshot:d.snapshot, reason:"", undo:false, to:"2026-12-09"});
  assert.match(plan.before[0].status,/送信履歴要確認/);
  assert.equal(plan.before[0].submitted,12);
  assert.equal(f.calls.length,2);
  assert.ok(!JSON.stringify([plan,f.e.state.logs]).includes("PRIVATE_RESPONSE"));
});

test("フォーム読取・書込の例外に回答者情報が含まれても実行例外に出さない", () => {
  const {f,sheet} = bounded(10,1);
  const event = f.e.makeEvent({businessDate:date},"person@example.test");
  const fail = () => { throw Error("PRIVATE_RESPONSE person@example.test"); };
  const safe = e => /日報保存/.test(e.message) && !/PRIVATE_RESPONSE|@/.test(e.message);
  const get = event.response.getItemResponses;
  event.response.getItemResponses = fail;
  assert.throws(()=> f.c.onSalonFormSubmit_(event), safe);
  event.response.getItemResponses = get;
  sheet.getRange = fail;
  assert.throws(()=> f.c.onSalonFormSubmit_(event), safe);
  assert.equal(sheet.getLastRow(),1);
  assert.ok(!f.e.state.logs.join("").includes("person@example.test"));
});

test("集計失敗のステータス書込も失敗しても例外に本文を含めない", () => {
  const f = fixture();
  const range = f.preview.getRange.bind(f.preview);
  f.preview.getRange = (...args) => {
    const r = range(...args);
    if (args[0] === "B8") r.setValue = () => { throw Error("PRIVATE_RESPONSE"); };
    return r;
  };
  assert.throws(()=>morning(f), e => /集計/.test(e.message) && !e.message.includes("PRIVATE_RESPONSE"));
  assert.equal(f.calls.length,0);
});
