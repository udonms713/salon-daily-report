"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const { createFakeGoogle } = require("./helpers/fake-google");
const { browser } = require("./helpers/web-browser");
const master = require("../config/stores.json");
const plain = data => JSON.parse(JSON.stringify(data));
const A = "aoba+one@example.test", B = "sakura@example.test", C = "second@example.test";
function fixture(maintenance = false) {
  const setup = createFakeGoogle();
  setup.setupReady();
  setup.context.setupDailyReports();
  setup.accountsSheet().getRange("C2").setValue("  Aoba+One@Example.test ");
  setup.accountsSheet().getRange("C3").setValue(B);
  const env = createFakeGoogle({ maintenance, persisted: setup.exportPersistentState() });
  env.state.now = Date.parse("2026-12-11T08:40:00+09:00");
  return env;
}
const list = env => plain(env.context.getStoreAccounts());
const change = (env, action, i, previousEmail, email) => {
  const { id, snapshot } = list(env)[i];
  return { action, storeId: id, snapshot, previousEmail, email };
};
const save = (env, req) => plain(env.context.saveStoreAccount(req));
function perform(env, ...args) {
  assert.deepEqual(save(env, change(env, ...args)), { saved: true });
  assert.equal(env.state.locks, 0);
}
function rejected(env, req, pattern) {
  const initial = env.exportPersistentState(), writes = env.state.writes.length;
  const result = save(env, req);
  assert.equal(result.saved, false);
  assert.match(result.message, pattern);
  assert.deepEqual(env.exportPersistentState(), initial);
  assert.equal(env.state.writes.length, writes);
}
for (const maintenance of [false, true]) {
  const profile = maintenance ? "保守" : "運用";
  test(profile + "版の一覧はマスター順12店、登録・未登録と複数担当を読み取り専用で返す", () => {
    const env = fixture(maintenance);
    env.accountsSheet().getRange("A14").setValue(master[0].id);
    env.accountsSheet().getRange("C14").setValue(C);
    const before = env.exportPersistentState(), data = list(env);
    assert.deepEqual(data.map(({ id, name }) => ({ id, name })), master);
    assert.deepEqual(data.map(s => s.emails), [[A, C], [B], ...Array.from({length:10}, () => [])]);
    assert.equal(new Set(data.map(s => s.snapshot)).size, 12);
    assert.deepEqual(env.exportPersistentState(), before);
  });
  test(profile + "版の登録・追加・編集・解除は対象セルだけを書き、既存行・書式・数式を保持し空き枠を再使用", () => {
    const env = fixture(maintenance), sheet = env.accountsSheet();
    const formula = sheet.getRange("B2").getFormula();
    sheet.getRange("F2").setValue("他のデータ");
    const sentinel = { getCriteriaType: () => "TEXT", getCriteriaValues: () => [] };
    sheet.getRange("C4").setDataValidation(sentinel);
    env.state.writes.length = 0;
    perform(env, "add", 2, "", "  New.Name+Tag@Example.Test  ");
    perform(env, "add", 0, "", C);
    assert.deepEqual(list(env)[0].emails, [A, C]);
    perform(env, "edit", 0, C, "updated@example.test");
    perform(env, "remove", 0, "updated@example.test", "");
    assert.equal(sheet.getRange("A14").getValue(), master[0].id);
    assert.equal(sheet.getRange("C14").getValue(), "");
    perform(env, "add", 0, "", C);
    perform(env, "remove", 2, "new.name+tag@example.test", "");
    assert.deepEqual(list(env)[2].emails, []);
    assert.deepEqual(env.state.writes.map(w=>[w.row,w.column]), [[4,3],[14,1],[14,3],[14,3],[14,3],[14,3],[4,3]]);
    assert.equal(sheet.getRange("C4").getDataValidation(), sentinel);
    assert.equal(sheet.getRange("B2").getFormula(), formula);
    assert.equal(sheet.getRange("F2").getValue(), "他のデータ");
    assert.equal(sheet.getRange("C3").getValue(), B);
    assert.equal(sheet.getRange("C2").getValue(), "  Aoba+One@Example.test ");
  });
}
const invalidEmails = ["", "   ", "abc", "a@no", "a@@example.test", "a@-x.test", "a@b..test", "a..b@x.test", "a @b.test",
  " =cmd@x.test", "+a@x.test", "-a@x.test", "@a@x.test", "'=x@y.test", "a\nb@x.test", "a@b.test\r", "a".repeat(65)+"@example.test"];
test("GASは必須・形式・数式・制御文字・型・正規化後の同店/別店重複を独立に拒否", () => {
  const env = fixture(), add = change(env, "add", 0, "", C);
  for (const email of [...invalidEmails, 123, null, {}, [C]]) rejected(env, {...add,email}, /入力|形式|操作内容/);
  rejected(env, {...add,email:A.toUpperCase()}, /この店舗/);
  rejected(env, {...add,email:" "+B+" "}, /別の店舗/);
  rejected(env, change(env,"edit",0,A,B), /別の店舗/);
  rejected(env, change(env,"edit",0,A,A), /変更前/);
});
test("公開範囲の限定と店舗の取り違え防止。行・セル・範囲・関数指定や偽の変更前メールを拒否", () => {
  const env = fixture(), req = change(env, "add", 0, "", C);
  const endpoints = Object.keys(env.context).filter(k => typeof env.context[k]==="function" && !k.endsWith("_") && k!=="Date");
  assert.deepEqual(endpoints.sort(), ["doGet","getHeadquartersPreview","recalculateHeadquartersReport","getStoreAccounts","saveStoreAccount", "getResponseHistory", "setResponseCancellation", "sendChatworkReport", "getChatworkSettings", "saveChatworkSettings", "getChatworkHistory", "previewBusinessDateChange", "saveBusinessDateChange", "exportHistoryCsv", "saveStoreChange"].sort());
  const beforeCsv = env.exportPersistentState();
  assert.throws(() => env.context.exportHistoryCsv({...req, format:"店舗別明細", start:"2026-12-01", end:"2026-12-02"}), /出力条件/);
  assert.deepEqual(env.exportPersistentState(), beforeCsv);
  for (const override of [{row:2},{range:"A1"},{sheetId:0},{functionName:"setupTestEnvironment"},{action:"clear"},
    {action:"edit",previousEmail:B},{action:"remove",previousEmail:A},{storeId:"unknown"},{storeId:master[1].id},
    {snapshot:"0".repeat(64)},{storeId:null},{previousEmail:B}]) rejected(env,{...req,...override},/操作|更新|店舗|登録|解除/);
  for (const request of [null,{},[],42]) rejected(env,request,/操作/);
});
test("複数端末での追加・解除・同じ値への復帰後も古い要求とリプレイを拒否", () => {
  const env=fixture(), a=change(env,"add",0,"",C), b=change(env,"remove",0,A,"");
  assert.equal(save(env,a).saved,true);
  rejected(env,a,/更新/);
  rejected(env,b,/更新/);
  perform(env,"remove",0,C,"");
  rejected(env,b,/更新/);
  env.state.locks = 1;
  const before=env.exportPersistentState();
  assert.equal(save(env,a).saved,false);
  assert.deepEqual(env.exportPersistentState(),before);
});
test("書込み直前に他の登録が変わったときは保存を中止する", () => {
  const env=fixture(), req=change(env,"edit",0,A,C), sheet=env.accountsSheet();
  const last=sheet.getLastRow.bind(sheet);
  let calls=0;
  sheet.getLastRow=()=>{ if(++calls===2) sheet.getRange("C3").setValue("new@example.test"); return last(); };
  assert.equal(save(env,req).conflict,true);
  assert.equal(sheet.getRange("C3").getValue(),"new@example.test");
  assert.equal(list(env)[0].emails[0],A);
});
test("対象シートID・ヘッダー・数式・結合・不正な店舗に異常があれば書き込まない", () => {
  for (const damage of [(s,e)=>e.properties.setProperty("salon.accountsSheetId",""),s=>s.setName("別用途"),
    s=>s.getRange("A1").setValue("誤"),s=>s.getRange("B2").setFormula("=1"),s=>s.getRange("C4").setFormula('=""'),
    s=>s.getRange("C3:D3").merge(),s=>s.getRange("A2").setValue("unknown")]) {
    const env=fixture(), req=change(env,"add",2,"",C);
    damage(env.accountsSheet(),env);
    assert.throws(()=>list(env),/取得/);
    rejected(env,req,/確認/);
  }
});
test("登録変更前後の新回答だけ新所属で照合し、要確認・既存の訂正履歴・別店舗・過去報告文を維持", () => {
  const env=fixture();
  let index=0;
  const submit=(email,amount,date="2026-12-10")=>env.submitForm({businessDate:date,salesYen:amount,visitors:22,
    sameDayCancellations:0,notes:email+" 連絡"+amount},email,new Date(env.state.now+(++index)*1000));
  submit(A,10000); submit(A,12000); submit(B,7000); submit(C,9999);
  const history=env.savedSheet().getDataRange().getValues();
  const original=env.context.runDailyReports_();
  assert.match(original,/19,000円/);assert.match(original,/44人/);assert.match(original,/連絡12000/);
  assert.doesNotMatch(original,/連絡10000|連絡9999/);
  perform(env,"edit",0,A,C);
  submit(A,10,"2026-12-11"); submit(C,20,"2026-12-11");
  perform(env,"remove",0,C,"");
  submit(C,30,"2026-12-11");
  perform(env,"add",2,"",A);
  submit(A,40,"2026-12-11");
  const rows=env.savedSheet().getDataRange().getValues();
  assert.deepEqual(rows.slice(0,history.length),history);
  assert.deepEqual(rows.slice(-4).map(r=>[r[3],r[5]]),[["","要確認"],["salon-01","照合済み"],["","要確認"],["salon-03","照合済み"]]);
  assert.equal(env.context.runDailyReports_(),original);
  assert.equal(env.context.recalculateHeadquartersReport({businessDate:"2026-12-10",snapshot:env.context.getHeadquartersPreview().snapshot}).report,original);
  assert.equal(list(env)[1].emails[0],B);
});

function screen(storage) {
  const env=fixture(), ui=browser({storage}), el=id=>ui.elements.get(id), last=()=>ui.requests.at(-1);
  last().success(plain(env.context.getHeadquartersPreview()));
  ui.click("accountTab");
  assert.equal(last().kind,"list");
  last().success(plain(env.context.getStoreAccounts(true)));
  const row=i=>el("storeList").children[i];
  function start(i,action="add") {
    const button=action==="add"?row(i).children[2]:row(i).children[1].children[0].children[action==="edit"?1:2];
    button.listeners.get("click")();
  }
  function type(text) { el("accountEmail").value=text; ui.click("accountConfirm"); }
  return { env, ui, el, last, row, start, type };
}
test("生成HTMLに共通入力規則を組込み、タブ操作で12店を正しい順序で表示し、キャンセルで書込なし", () => {
  const {ui,el,row,start,type}=screen();
  const html=fs.readFileSync("apps-script/Headquarters.html","utf8");
  for(const src of ["src/account-input.js","web/accounts.js"]) assert.ok(html.includes(fs.readFileSync(src,"utf8").replace(/\r\n/g,"\n")));
  assert.doesNotMatch(html,/innerHTML|insertAdjacentHTML|document\.write\(/);
  assert.deepEqual(el("storeList").children.map(r=>r.children[0].textContent),master.map(s=>s.name));
  assert.equal(row(0).children[1].children[0].children[0].textContent,A);
  assert.equal(row(2).children[1].children[0].textContent,"未登録");
  start(0,"edit"); type(C);
  assert.equal(el("dialogStore").textContent,master[0].name);
  assert.equal(el("oldEmail").textContent,A); assert.equal(el("newEmail").textContent,C);
  ui.click("accountBack"); assert.equal(el("accountEmail").value,C);
  ui.click("reportTab"); ui.click("accountReload");
  assert.equal(el("reportPage").hidden,true);
  assert.equal(el("accountEmail").value,C);
  ui.click("accountCancel");
  start(0,"remove"); assert.equal(el("oldEmail").textContent,A);
  assert.equal(el("accountSave").textContent,"解除する");
  ui.click("accountCancel");
  assert.equal(ui.requests.length,2);
});
test("Webで形式不正・同店重複・他店重複を送信前に拒否し、入力を保持", () => {
  const {el,start,type,ui}=screen();
  start(0);
  for (const v of [...invalidEmails,A.toUpperCase()," "+B+" "]) {
    type(v);
    assert.equal(el("accountError").hidden,false);
    assert.equal(el("accountEmail").value,v);
    assert.equal(el("accountSave").hidden,true);
  }
  assert.equal(ui.requests.length,2);
});
test("登録確認・保存連打・キャンセル抑止・成功後の再取得を通してシートの最新値を表示", () => {
  const {env,el,start,type,ui,last,row}=screen();
  start(0);type("  SECOND@Example.Test ");
  assert.equal(el("newEmail").textContent,C);
  assert.equal(ui.requests.length,2);
  ui.click("accountSave");ui.click("accountSave");ui.click("accountCancel");ui.click("accountReload");ui.click("reportTab");
  assert.equal(ui.requests.length,3); assert.equal(last().kind,"save"); assert.equal(el("accountDialog").open,true);
  last().success(save(env,last().request));assert.equal(last().kind,"list");
  assert.equal(el("storeList").children.length,0);
  perform(env,"add",3,"","fourth@example.test");
  last().success(plain(env.context.getStoreAccounts(true)));
  assert.equal(row(0).children[1].children[1].children[0].textContent,C);
  assert.equal(row(3).children[1].children[0].children[0].textContent,"fourth@example.test");
  assert.equal(el("accountDialog").open,false);
});
test("保存済みで一覧取得だけ失敗。古い一覧を使わず、読み直しても書込みは一度だけ", () => {
  const {env,el,start,ui,last,row}=screen();
  start(0,"remove");ui.click("accountSave");last().success(save(env,last().request));last().failure();
  assert.match(el("accountNotice").textContent,/保存は完了/);assert.equal(el("storeList").children.length,0);
  ui.click("accountReload");last().success(plain(env.context.getStoreAccounts(true)));
  assert.equal(row(0).children[1].children[0].textContent,"未登録");
  assert.equal(ui.requests.filter(r=>r.kind==="save").length,1);
});
for (const kind of ["通信失敗","タイムアウト","競合","保存失敗"]) test(kind+"で入力を残し、遅延応答や連打による二重保存を防ぐ",()=>{
  const {env,el,start,type,ui,last}=screen();
  start(0,"edit");type(C);ui.click("accountSave");
  const original=last();
  if(kind==="通信失敗") original.failure();
  if(kind==="タイムアウト") ui.timeout(35000);
  if(kind==="競合"){perform(env,"add",2,"","third@example.test");original.success(save(env,original.request));}
  if(kind==="保存失敗") original.success({saved:false,message:"保存できませんでした。"});
  original.success({saved:true});
  assert.equal(el("accountDialog").open,true);
  assert.equal(el("accountEmail").value,C);
  assert.equal(el("accountError").hidden,false);
  assert.doesNotMatch(el("accountError").textContent,/保存しました/);
  if(kind!=="保存失敗") {
    ui.click("accountSave");
    assert.equal(el("accountRefresh").hidden,false);
    ui.click("accountRefresh");
    assert.equal(last().kind,"list");
    last().success(plain(env.context.getStoreAccounts(true)));
    if(kind==="競合") {
      assert.equal(el("accountDialog").open,false);
      assert.ok(el("accountNotice").textContent.includes(C));
    } else {
      assert.equal(el("accountEmail").value,C);
      assert.equal(el("accountSave").hidden,true);
    }
  } else {
    ui.click("accountBack");assert.equal(el("accountEmail").value,C);
  }
  assert.equal(ui.requests.filter(r=>r.kind==="save").length,1);
});
test("通信断で結果不明の操作を閉じた後に次の操作が保存可能で、未確認の再送はない", () => {
  const { env, el, start, type, ui, last } = screen();
  start(0,"edit"); type(C); ui.click("accountSave"); last().failure();
  assert.equal(el("accountSave").hidden,true);
  ui.click("accountCancel");
  start(2); type("new@example.test");
  assert.equal(el("accountSave").hidden,false);
  assert.equal(el("accountSave").disabled,false);
  ui.click("accountSave");
  assert.equal(last().request.storeId,"salon-03");
  last().success(save(env,last().request)); last().success(plain(env.context.getStoreAccounts(true)));
  assert.deepEqual(list(env)[0].emails,[A]);
  assert.deepEqual(list(env)[2].emails,["new@example.test"]);
});
test("サーバー保存後に通信断が起きても再取得で二重実行せず一覧で照合できる", () => {
  const { env, el, start, type, ui, last, row } = screen();
  start(0,"edit"); type(C); ui.click("accountSave");
  assert.equal(save(env,last().request).saved,true);
  last().failure(); ui.click("accountRefresh"); last().failure();
  ui.click("accountReload"); last().success(plain(env.context.getStoreAccounts(true)));
  assert.equal(el("accountDialog").open,false);
  assert.ok(el("accountNotice").textContent.includes(C));
  assert.equal(row(0).children[1].children[0].children[0].textContent,C);
  assert.equal(ui.requests.filter(r=>r.kind==="save").length,1);
});
test("ブラウザー再読み込みの離脱確認と同一タブ下書き復元。状態変更後は保存を再適用しない", () => {
  const storage=new Map();
  const a=screen(storage);a.start(0,"edit");a.el("accountEmail").value=C;
  let prevented=false;
  a.ui.windowListeners.get("beforeunload")({preventDefault(){prevented=true;}});
  assert.equal(prevented,true);
  a.ui.windowListeners.get("pagehide")();
  const b=screen(storage);
  assert.equal(b.el("accountEmail").value,C);
  assert.equal(b.el("accountSave").hidden,true);
  const key=[...storage.keys()][0];
  storage.set(key,JSON.stringify({...JSON.parse(storage.get(key)),snapshot:"f".repeat(64)}));
  const c=screen(storage);
  assert.match(c.el("accountNotice").textContent,/前回の入力/);
  assert.ok(!c.el("accountDialog").open);
  b.ui.click("accountCancel");assert.equal(storage.size,0);
});
