"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const { setup, fixture } = require("./helpers/delivery");
const { browser } = require("./helpers/web-browser"); // Node VMでHTML内のスクリプトだけを評価
const { deliveryDemo } = require("../scripts/local-preview");

const settings = f => f.c.getChatworkSettings();
const enable = (f, enabled = true) => f.c.saveChatworkSettings({ enabled, snapshot: settings(f).snapshot });
const morning = f => f.c.runDailyReports_();
function page(f) {
  const ui = browser();
  ui.requests[0].success(f.recalc());
  const el = id => ui.elements.get(id);
  return { ...ui, el, fire: (id, name, event) => el(id).listeners.get(name)(event) };
}

test("未設定・異常・設定取得失敗では送らず、集計は完了する", () => {
  const f = fixture();
  assert.equal(settings(f).enabled, false);
  morning(f);
  f.props.setProperty("salon.chatworkAuto", "true");
  assert.equal(settings(f).enabled, false);
  morning(f);
  const get = f.props.getProperty;
  f.props.getProperty = key => {
    if (key === "salon.chatworkAuto") throw Error("secret");
    return get(key);
  };
  assert.throws(() => settings(f), /設定を取得/);
  morning(f);
  f.props.getProperty = get;
  assert.match(settings(f).last, /設定取得失敗/);
  assert.equal(f.read().canCopy, true);
  assert.equal(f.calls.length, 0);
  assert.equal(f.ledger(), null);
});

test("設定変更は即時送信せず1キーだけ更新。再起動、競合、余分な引数、OFFと手動送信", () => {
  const f = fixture(), original = settings(f), before = new Map(f.e.state.properties);
  assert.equal(enable(f).enabled, true);
  before.set("salon.chatworkAuto", "ON");
  assert.ok([...before].every(([k,v]) => f.props.getProperty(k) === v));
  assert.equal(f.e.state.properties.size, before.size);
  assert.equal(f.e.state.triggers.length, 3);
  assert.equal(f.calls.length, 0);
  assert.throws(() => f.c.saveChatworkSettings({enabled:false, snapshot:original.snapshot}));
  assert.throws(() => f.c.saveChatworkSettings({enabled:true,snapshot:settings(f).snapshot,room:42}));
  assert.throws(() => f.c.saveChatworkSettings({enabled:"ON",snapshot:settings(f).snapshot}));
  const g = fixture(f.e.exportPersistentState());
  assert.equal(settings(g).enabled, true);
  assert.match(settings(g).timing,/8時台/);
  enable(g, false);
  assert.equal(settings(g).enabled, false);
  morning(g);
  assert.equal(g.calls.length, 0);
  assert.equal(g.send().status, "送信済み");
});

for (const number of [1,2,4]) test("朝は過去日を使わず日本時間の前日を送信し重複禁止 ケース" + number, () => {
  const f = fixture(setup(number));
  enable(f);
  f.recalc("2026-12-01");
  assert.equal(f.calls.length,0);
  const text = morning(f);
  assert.equal(f.read().businessDate, "2026-12-10");
  assert.equal(text, f.read().report);
  assert.match(text,number === 2 ? /11／12店舗/ : /12／12店舗/);
  assert.deepEqual(f.sent,[text]);
  assert.equal(f.calls.length,2);
  assert.ok(f.calls.every(x => x.locked && x.pending === "送信中" && x.secure));
  assert.equal(f.rows()[0][4],"自動");
  assert.equal(f.rows()[0][5],"初回");
  assert.match(settings(f).last,/送信済み/);
  assert.equal(f.read().chatwork.canSend,false);
  f.send();
  morning(f);
  assert.match(settings(f).last,/見送り.*送信済み/);
  assert.equal(f.calls.length,2);
  assert.equal(f.rows().length,1);
  assert.equal(f.e.state.locks,0);
});

test("提出0店舗は自動見送り。履歴行を作らず手動の警告と送信は維持", () => {
  const f = fixture();
  enable(f);
  f.e.state.now += 86400000;
  assert.match(morning(f), /0／12店舗/);
  assert.match(settings(f).last,/見送り.*提出0店舗/);
  assert.equal(f.ledger(), null);
  assert.equal(f.calls.length,0);
  const ui = browser();
  ui.requests[0].success(f.read());
  ui.click("sendButton");
  assert.match(ui.elements.get("sendWarning").textContent,/0店舗/);
  assert.equal(f.send().status, "送信済み");
});

test("旧12列の手動送信成功後は生成日時だけで再送せず、本文変更は手動の訂正版だけ", () => {
  const f=fixture(), p=f.recalc();
  f.send();
  const old=JSON.stringify(f.ledger().getDataRange().getValues());
  enable(f);
  f.e.state.now += 60000;
  morning(f);
  assert.notEqual(f.read().generatedAt,p.generatedAt);
  assert.equal(f.read().chatwork.canSend,false);
  f.e.responseSheet().getRange(3,4).setValue(99999);
  morning(f);
  assert.notEqual(f.read().report,p.report);
  assert.equal(f.read().chatwork.correction,true);
  assert.equal(f.sent.length,1);
  assert.equal(JSON.stringify(f.ledger().getDataRange().getValues()),old);
  assert.equal(f.send().status,"送信済み");
  const list=f.c.getChatworkHistory();
  assert.equal(list[0].edition,"訂正版");
  assert.equal(f.c.getChatworkHistory({id:list[1].id}).body,p.report);
  assert.equal(f.c.getChatworkHistory({id:list[0].id}).body,"【訂正版】\n"+f.read().report);
});

test("集計失敗・競合・日付不一致の出力は自動送信しない", () => {
  const f=fixture(), p=f.recalc();
  enable(f);
  const target=f.c.salonDailyTarget_();
  f.c.salonMorningDelivery_(target,{cancelled:true});
  f.c.salonMorningDelivery_(target,{result:{targetDate:"2026-12-02",submittedCount:1},message:p.report});
  assert.match(settings(f).last,/日付不一致/);
  f.c.salonMorningDelivery_(target,{result:{targetDate:p.businessDate,submittedCount:1},message:p.report});
  assert.match(settings(f).last,/日報更新/);
  f.e.responseSheet().getRange(2,4).setValue("");
  assert.throws(()=>morning(f));
  assert.match(settings(f).last,/集計失敗/);
  assert.equal(f.read().canCopy,false);
  assert.equal(f.calls.length,0);
});

test("本人不一致と本人照合中の日報・設定の変更を検出してPOSTを中止", () => {
  for (const key of ["room","report","enabled","midnight"]) {
    const f=fixture(); enable(f);
    f.mock.me=()=>{
      if (key==="report") f.preview.getRange("B8").setValue("変更");
      if (key==="enabled") f.props.setProperty("salon.chatworkAuto","OFF");
      if (key==="midnight") f.e.state.now+=86400000;
      return {room_id:key==="room" ? 3 : 322};
    };
    morning(f);
    assert.equal(f.calls.length,1);
    assert.equal(f.sent.length,0);
    assert.equal(f.rows()[0][8],"送信失敗");
  }
});

for (const cause of ["拒否","通信結果不明","履歴確定失敗"]) test(cause+"でも集計結果維持、再起動後も自動再送しない", () => {
  const f=fixture(); enable(f);
  f.mock.post = secret => {
    if (cause==="拒否") return {code:429};
    if (cause==="通信結果不明") throw Error(secret);
    const sheet=f.ledger(), range=sheet.getRange.bind(sheet);
    sheet.getRange=(...args)=>{if(args[1]===9) throw Error(secret); return range(...args);};
    return {message_id:"900"};
  };
  const text=morning(f);
  assert.equal(f.read().report,text);
  assert.equal(f.read().status,"生成済み（自動集計）");
  const list=f.c.getChatworkHistory();
  assert.equal(list[0].status,cause==="拒否"?"送信失敗":cause==="通信結果不明"?"送信結果要確認":"送信中");
  assert.ok(!JSON.stringify([settings(f),list,f.rows(),f.e.state.logs]).includes(f.props.getProperty("CHATWORK_API_TOKEN")));
  const g=fixture(f.e.exportPersistentState());
  morning(g);
  assert.equal(g.calls.length,0);
  if(cause!=="拒否") assert.equal(g.read().chatwork.canSend,false);
  assert.equal(g.rows().length,1);
});

test("手動・自動を相互に割り込ませてもロックは1回でPOSTは1件", () => {
  for(const automatic of [true,false]){
    const f=fixture(); enable(f);
    const request=f.request(f.recalc());
    let blocked=false;
    f.mock.post=()=>{
      if(automatic) blocked=f.c.sendChatworkReport(request).status==="送信結果要確認";
      else try {morning(f);} catch {blocked=true;}
      return {message_id:"55"};
    };
    if(automatic) morning(f); else f.send(request);
    assert.equal(blocked,true);
    morning(f);
    assert.equal(f.sent.length,1);
    assert.equal(f.rows().length,1);
    assert.equal(f.e.state.locks,0);
  }
});

test("カレンダーの連続確定をまとめ、処理中は最新日だけを次の保存に使用。遅延応答無効", () => {
  const f=fixture(); enable(f);
  const ui=page(f);
  ui.changeDate("2026-12-10");
  assert.equal(ui.timers.size,0);
  ui.changeDate("2026-12-02");
  ui.changeDate("2026-12-03");
  ui.timeout(250);
  const first=ui.requests[1];
  assert.equal(first.request.businessDate,"2026-12-03");
  assert.equal(ui.el("statusText").textContent,"集計中");
  assert.equal(ui.el("businessDateInput").disabled,false);
  assert.equal(ui.el("copyButton").disabled,true);
  assert.equal(ui.el("sendButton").disabled,true);
  ui.changeDate("2026-12-04");
  ui.changeDate("2026-12-05");
  ui.click("recalculateButton");
  ui.click("sendButton");
  assert.equal(ui.requests.length,2);
  const a=f.c.recalculateHeadquartersReport(first.request);
  first.success(a);
  assert.equal(ui.el("reportText").textContent,"");
  const final=ui.requests[2];
  assert.equal(final.request.snapshot,a.snapshot);
  assert.equal(final.request.businessDate,"2026-12-05");
  const b=f.c.recalculateHeadquartersReport(final.request);
  final.success(b);
  first.success(a);
  first.failure();
  assert.equal(ui.el("reportText").textContent,b.report);
  assert.equal(ui.el("businessDateInput").value,b.businessDate);
  assert.equal(f.read().businessDate,b.businessDate);
  assert.equal(f.read().snapshot,b.snapshot);
  assert.throws(()=>f.c.recalculateHeadquartersReport(first.request));
  assert.equal(f.read().businessDate,b.businessDate);
  assert.equal(f.calls.length,0);
});

test("キーボードはEnter・フォーカス移動で確定。無効日・入力中は集計せずボタンも維持", () => {
  for(const end of ["Enter","blur"]) {
    const f=fixture(); enable(f);
    const ui=page(f), id="businessDateInput";
    ui.changeDate("2026-02-30");
    assert.equal(ui.timers.size,0);
    ui.fire(id,"keydown",{key:"1"});
    ui.el(id).value="0001-01-01";
    ui.fire(id,"input");
    ui.fire(id,"change");
    assert.equal(ui.timers.size,0);
    ui.changeDate("2026-11-01");
    assert.equal(ui.timers.size,0);
    if(end==="Enter") ui.fire(id,"keydown",{key:end}); else ui.fire(id,"blur");
    ui.timeout(250);
    const req=ui.requests[1];
    req.success(f.c.recalculateHeadquartersReport(req.request));
    assert.equal(f.read().businessDate,"2026-11-01");
    ui.click("recalculateButton");
    const r=ui.requests[2];
    assert.equal(r.kind,"recalculate");
    r.success(f.c.recalculateHeadquartersReport(r.request));
    assert.equal(f.calls.length,0);
  }
});

test("入力中に旧要求が完了しても本文は表示せず、集計失敗後は別日の送信不可", () => {
  const f=fixture(), ui=page(f);
  ui.changeDate("2026-12-08"); ui.timeout(250);
  const r=ui.requests[1];
  ui.el("businessDateInput").value="";
  ui.fire("businessDateInput","input");
  r.success(f.c.recalculateHeadquartersReport(r.request));
  assert.equal(ui.el("reportText").textContent,"");
  ui.changeDate("2026-12-07"); ui.timeout(250);
  ui.requests[2].failure();
  ui.changeDate("2026-12-10");
  ui.click("sendButton");
  assert.equal(ui.el("sendButton").disabled,true);
  assert.equal(ui.el("copyButton").disabled,true);
  assert.equal(ui.requests.length,3);
  assert.equal(f.calls.length,0);
});

test("設定タブのONは確認必須。キャンセル、保存連打、OFF、取得失敗を確認", () => {
  const f=fixture(), ui=page(f);
  ui.click("chatworkTab");
  assert.deepEqual(ui.requests.map(r=>r.kind),["read","settings","ledger"]);
  ui.requests[1].success(settings(f)); ui.requests[2].success([]);
  const toggle=ui.el("cwEnabled");
  const switchTo=enabled=>{
    toggle.checked=enabled;
    ui.fire("cwEnabled","change");
    ui.click("cwSave");
  };
  switchTo(true);
  assert.equal(ui.el("cwConfirm").open,true);
  ui.click("cwCancel");
  assert.equal(toggle.checked,false);
  assert.equal(ui.requests.length,3);
  switchTo(true);
  ui.click("cwAccept"); ui.click("cwAccept");
  assert.equal(ui.requests.length,4);
  const save=()=>{
    const r=ui.requests.at(-1);
    assert.equal(r.kind,"settingsSave");
    r.success(f.c.saveChatworkSettings(r.request));
  };
  save();
  assert.equal(ui.el("cwMode").textContent,"ON");
  switchTo(false);
  assert.equal(ui.el("cwConfirm").open,false);
  save();
  assert.equal(settings(f).enabled,false);
  assert.equal(f.calls.length,0);
  ui.click("cwReload");
  ui.requests.at(-2).failure();
  assert.equal(toggle.disabled,true);
  assert.equal(toggle.checked,false);
  assert.equal(ui.el("cwSave").disabled,true);
});

test("旧履歴の12列と原文をそのまま読み、エラーは許可した分類だけ返す", () => {
  const f=fixture();
  const sheet=f.ss.insertSheet("Chatwork送信履歴");
  const body="保存時の全文\n <b>原文</b>  \n";
  const headers=["送信管理ID","営業日","開始日時（日本時間）","ルームID","送信種別","版","送信本文","原文SHA-256","送信状態","確定日時（日本時間）","メッセージID","エラー"];
  const old=["old","2026-12-15","2026-12-18 16:40:37","322","手動","初回",body,f.c.salonDigest_(body),"送信済み","2026-12-18 16:40:38","123",""];
  const failure=["fail","2026-12-16","2026-12-18 16:41:00","322","自動","初回","失敗時", "hash","送信失敗","","","認証失敗 PRIVATE_RESPONSE"];
  sheet.getRange(1,1,3,12).setValues([headers,old,failure]);
  // 旧台帳の内容には手を加えず、移行時の管理者による原本IDの登録だけを再現する。
  f.props.setProperty("salon.chatworkHistorySheetId", String(sheet.getSheetId()));
  const before=JSON.stringify(sheet.getDataRange().getValues());
  const list=f.c.getChatworkHistory();
  assert.equal(list[0].id,"fail");
  assert.equal(list[1].time,old[9]);
  assert.ok(!("body" in list[1]));
  assert.equal(f.c.getChatworkHistory({id:"old"}).body,body);
  assert.equal(f.c.getChatworkHistory({id:"fail"}).error,"認証失敗");
  assert.throws(()=>f.c.getChatworkHistory({id:"old",range:"A1"}));
  assert.equal(JSON.stringify(sheet.getDataRange().getValues()),before);
  assert.equal(f.calls.length,0);
});

test("模擬一覧の3条件絞り込み・訂正版の全文・詳細の背景/Esc/ボタン・過去応答を検証", () => {
  const c=deliveryDemo(Date.parse("2026-12-18T14:30:00+09:00")).context;
  const ui=browser(), el=id=>ui.elements.get(id);
  ui.requests[0].success(c.getHeadquartersPreview());
  ui.click("chatworkTab");
  ui.requests[1].success(c.getChatworkSettings());
  const rows=c.getChatworkHistory();
  ui.requests[2].success(rows);
  assert.match(el("cwLast").textContent,/見送り/);
  assert.ok(rows.some(r=>r.mode==="自動" && r.status==="送信済み"));
  assert.ok(rows.some(r=>r.status==="送信失敗"));
  assert.ok(rows.some(r=>r.status==="送信結果要確認"));
  assert.equal(el("cwRows").children.length,rows.length);
  const filter=(id,v)=>{el(id).value=v;el(id).listeners.get("change")();};
  filter("cwType","自動");
  assert.equal(el("cwRows").children.length,1);
  filter("cwStatus","送信失敗");
  assert.equal(el("cwRows").children.length,0);
  filter("cwType","手動");
  assert.equal(el("cwRows").children.length,1);
  filter("cwStatus","送信済み");
  filter("cwDay","2026-12-12");
  assert.equal(el("cwRows").children.length,2);
  const dialog=el("cwDetail");
  const open=i=>{
    el("cwRows").children[i].listeners.get("click")();
    assert.ok(dialog.open);
    return ui.requests.at(-1);
  };
  const stale=open(1);
  ui.click("cwClose"); assert.ok(!dialog.open);
  const req=open(0), r=c.getChatworkHistory(req.request);
  req.success(r); stale.success(c.getChatworkHistory(stale.request));
  assert.match(r.body,/^【訂正版】\n/);
  assert.equal(el("cwBody").textContent,r.body);
  dialog.listeners.get("cancel")({preventDefault(){}});
  assert.ok(!dialog.open);
  open(0);
  dialog.getBoundingClientRect=()=>({left:5,right:50,top:5,bottom:50});
  dialog.listeners.get("click")({target:dialog,clientX:1,clientY:10});
  assert.ok(!dialog.open);
});

test("ONでもC4編集・C7・再読み込みは送信しない。同じ日付の手動送信後、履歴が変形したら停止", () => {
  const f=fixture();
  enable(f);
  const date=f.preview.getRange("C4"), check=f.preview.getRange("C7");
  date.setValue("2026-12-10");
  f.c.onDailyReportEdit_({source:f.ss,range:date});
  check.setValue(true);
  f.c.onDailyReportEdit_({source:f.ss,range:check,value:"TRUE"});
  assert.equal(check.getValue(),false);
  assert.equal(f.read().canCopy,true);
  assert.equal(f.calls.length,0);
  assert.equal(f.send().status,"送信済み");
  f.ledger().getRange("A1").setValue("変更あり");
  const old=JSON.stringify(f.ledger().getDataRange().getValues());
  morning(f);
  assert.match(settings(f).last,/送信履歴要確認/);
  assert.equal(f.sent.length,1);
  assert.equal(JSON.stringify(f.ledger().getDataRange().getValues()),old);
  assert.throws(()=>f.c.getChatworkHistory());
});

test("日付確定後の自動再集計は本文が同じなら送信済みを維持し、訂正時だけ手動送信可能", () => {
  const f=fixture(); enable(f); morning(f);
  const ui=page(f);
  const select=date=>{
    ui.changeDate(date); ui.timeout(250);
    const req=ui.requests.at(-1);
    req.success(f.c.recalculateHeadquartersReport(req.request));
  };
  select("2026-12-09");
  f.e.state.now+=60000;
  select("2026-12-10");
  assert.match(ui.el("sendStatus").textContent,/送信済み/);
  assert.equal(ui.el("sendButton").disabled,true);
  select("2026-12-09");
  f.e.responseSheet().getRange(3,4).setValue(77777);
  select("2026-12-10");
  assert.equal(ui.el("sendButton").disabled,false);
  ui.click("sendButton");
  assert.equal(ui.el("sendText").textContent,"【訂正版】\n"+f.read().report);
  assert.equal(f.sent.length,1);
});

test("朝の送信開始前の履歴保存失敗は外部通信なし。結果記録障害時も成功履歴で二重送信を防ぐ", () => {
  const f=fixture(); enable(f);
  f.c.SpreadsheetApp.flush=()=>{ throw Error("flush"); };
  morning(f);
  assert.equal(f.calls.length,0);
  assert.equal(f.read().canCopy,true);
  const g=fixture(); enable(g);
  const set=g.props.setProperty;
  g.props.setProperty=(key,value)=>{
    if(key==="salon.chatworkAutoResult") throw Error("設定保存失敗");
    return set(key,value);
  };
  morning(g); morning(g);
  assert.equal(g.sent.length,1);
  assert.equal(g.read().canCopy,true);
  assert.equal(g.rows()[0][8],"送信済み");
});

test("模擬の朝操作を運用・保守の両生成物に含めず、設定・履歴の表示要素とスマホ表示を確認", () => {
  const fs=require("node:fs");
  for(const dir of ["apps-script","apps-script-maintenance"]){
    const html=fs.readFileSync(dir+"/Headquarters.html","utf8");
    const gas=fs.readFileSync(dir+"/Code.gs","utf8");
    assert.doesNotMatch(html+gas,/simulateMorning|朝の集計を模擬実行|local-mock/);
    assert.match(html,/id="chatworkTab"/);
    assert.match(html,/@media \(max-width: 850px\)[^]*button\.cw-row \{ grid-template-columns: 1fr 1fr/);
    for(const status of ["送信済み","送信中","送信失敗","送信結果要確認"])
      assert.ok(html.includes('[data-status="'+status+'"]'));
    const ids=[...html.matchAll(/\bid="([^"]+)"/g)].map(x=>x[1]);
    assert.equal(new Set(ids).size,ids.length);
  }
});
