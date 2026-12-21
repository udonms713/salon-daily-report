"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const { createFakeGoogle } = require("./helpers/fake-google");
const { browser } = require("./helpers/web-browser"); // Node VM と模擬DOM
const { createSheetScenario } = require("../samples/sheet-scenarios");
const { dateDemo } = require("../scripts/local-preview");
const stores = require("../config/stores.json");
const A="2026-12-15", B="2026-12-16", C="2026-12-17", D="2026-12-18", id=stores[0].id;
const plain=v=>JSON.parse(JSON.stringify(v));
function fixture(persisted, maintenance=false) {
  if (!persisted) {
    const setup=createFakeGoogle();
    setup.setupReady(); setup.context.setupDailyReports();
    setup.accountsSheet().getRange("C2").setValue("one@example.test");
    setup.accountsSheet().getRange("C3").setValue("two@example.test");
    setup.accountsSheet().getRange(14,1,1,3).setValues([[id,stores[0].name,"sub@example.test"]]);
    setup.properties.setProperty("CHATWORK_API_TOKEN","mock").setProperty("CHATWORK_ROOM_ID","1234");
    persisted=setup.exportPersistentState();
  }
  const e=createFakeGoogle({maintenance,persisted}), c=e.context;
  e.state.now=Date.parse("2026-12-18T08:10:00+09:00");
  const calls=[];
  c.UrlFetchApp.fetch=(url,opt)=>{
    calls.push(opt.method);
    return {getResponseCode:()=>200,getContentText:()=>JSON.stringify(opt.method==="post"?{message_id:"44"}:{room_id:1234})};
  };
  const {ss,preview}=c.salonDailyTarget_();
  const history=()=>ss.getSheetByName("営業日訂正履歴");
  const add=(day,sales,minute,email="one@example.test")=>e.submitForm({businessDate:day,salesYen:sales,
    visitors:minute+1,sameDayCancellations:minute%3,notes:"連絡"+sales},email,new Date(e.state.now+minute*60000));
  const detail=(date,storeId=id)=>plain(c.getResponseHistory({storeId,date}));
  const day=date=>plain(c.getResponseHistory({end:date})).days[0];
  const selected=date=>detail(date).records.find(r=>r.selected);
  const get=()=>c.getHeadquartersPreview();
  const recalc=businessDate=>c.recalculateHeadquartersReport({businessDate,snapshot:get().snapshot});
  const send=day=>{
    const p=recalc(day);
    return c.sendChatworkReport({businessDate:day,snapshot:p.snapshot,confirmation:p.chatwork.confirmation});
  };
  function request(date,to,amount,undo=false,reason="") {
    const d=detail(date), r=d.records.find(x=>x.salesYen===amount);
    return {date,to,id:r.id,storeId:id,snapshot:d.snapshot,undo,reason};
  }
  function plan(q) {
    const p=plain(c.previewBusinessDateChange(q));
    const save=(choice="")=>plain(c.saveBusinessDateChange({...q,confirmation:p.confirmation,choice}));
    return {p,save};
  }
  function move(date,to,amount,winner,undo=false,reason=""){
    const q=request(date,to,amount,undo,reason), {p,save}=plan(q);
    const choice=winner==="existing"?selected(to).id:winner==="moving"?q.id:"";
    const res=save(choice);
    assert.equal(res.saved,true,res.message);
    assert.deepEqual(res.days,p.options.find(x=>x.choice===choice).after);
    for(const result of res.days){
      const actual=day(result.date);
      assert.deepEqual(actual.totals,result.totals);
      assert.equal(actual.submitted,result.submitted);
      assert.equal(selected(result.date)?.id,result.selected?.id);
    }
    return res;
  }
  function toggle(date,amount){
    const d=detail(date),r=d.records.find(v=>v.salesYen===amount);
    assert.equal(c.setResponseCancellation({date,storeId:id,id:r.id,snapshot:d.snapshot,cancel:!r.cancelledAt}).saved,true);
    assert.equal(selected(date)?.id,r.next?.id);
  }
  return {e,c,add,day,detail,selected,ss,preview,history,calls,request,plan,move,toggle,get,recalc,send};
}

test("確認は読取だけ。訂正元が未提出になり移動先は0円提出。原本・登録情報を変えず理由も文字列",()=>{
  const f=fixture(); f.add(A,0,2); f.recalc(A);
  const original=()=>[f.e.responseSheet(),f.e.savedSheet(),f.e.accountsSheet()].map(s=>s.getDataRange().getValues());
  const values=original(), state=f.e.exportPersistentState(), reason='=IMPORTXML("<x>")\n<img onerror="x">';
  const {p,save}=f.plan(f.request(A,C,0,false,reason));
  assert.deepEqual(f.e.exportPersistentState(),state);
  assert.equal(f.history(),null);
  assert.equal(p.options.length,1);
  assert.equal(p.options[0].after[0].submitted,0);
  const result=save();
  assert.equal(result.saved,true);
  assert.equal(f.day(A).cells[0].state,"missing");
  assert.equal(f.day(C).cells[0].sales,0);
  assert.equal(f.day(C).submitted,1);
  assert.equal(f.selected(C).dateLog[0].reason,reason);
  assert.equal(f.selected(C).originalDate,A);
  assert.equal(f.history().getRange(2,10).getFormula(),"");
  assert.equal(f.history().getRange(2,5).getValue(),"2026-12-18 08:12:00");
  assert.equal(f.history().getRange(2,9).getValue(),"2026-12-18T08:10:00+09:00");
  assert.equal(f.get().businessDate,A);
  assert.match(f.get().report,/提出店舗数：0／12店舗/);
  assert.deepEqual(original(),values);
  assert.equal(f.calls.length,0);
});

test("最新回答を移動すると元日の旧回答が復帰し、別店舗・両日の合計・連絡事項も正しい",()=>{
  const f=fixture();
  f.add(A,100000,1); f.add(A,150000,2,"sub@example.test"); f.add(A,70000,3,"two@example.test");
  f.recalc(C);
  const res=f.move(A,C,150000);
  assert.equal(f.selected(A).salesYen,100000);
  assert.equal(f.day(A).submitted,2);
  assert.deepEqual(res.days[0].totals,{salesYen:170000,visitors:6,sameDayCancellations:1});
  assert.deepEqual(f.day(C).totals,{salesYen:150000,visitors:3,sameDayCancellations:2});
  assert.equal(f.get().businessDate,C);
  assert.match(f.get().report,/連絡150000/);
  assert.doesNotMatch(f.get().report,/連絡100000/);
  assert.match(f.recalc(A).report,/連絡100000/);
  assert.doesNotMatch(f.get().report,/連絡150000/);
  assert.equal(f.day(C).notes[id],"連絡150000");
});

for (const winner of ["existing","moving"]) test("比較で回答時刻より明示選択を優先、複数の旧回答と再起動・翌朝・C7 "+winner,()=>{
  const f=fixture();
  f.add(C,80000,1); f.add(C,100000,winner==="existing"?2:4); f.add(B,150000,3,"sub@example.test");
  const q=f.request(B,C,150000), {p,save}=f.plan(q);
  assert.equal(p.records.length,2);
  assert.equal(p.options.length,2);
  for (const bad of ["", "wrong", p.records[1].id]) assert.equal(save(bad).saved,false);
  assert.equal(f.history(),null);
  const result=f.move(B,C,150000,winner), amount=winner==="existing"?100000:150000;
  assert.equal(result.days[1].totals.salesYen,amount);
  assert.equal(f.detail(C).records.length,3);
  assert.equal(f.detail(C).records.filter(x=>!x.selected && x.compared && !x.cancelledAt).length,2);
  const g=fixture(f.e.exportPersistentState(),true);
  assert.equal(g.selected(C).salesYen,amount);
  const message=g.c.runDailyReports_();
  assert.equal(g.get().businessDate,C);
  assert.equal(g.recalc(C).report,message);
  assert.ok(message.includes("連絡"+amount));
  assert.equal(g.day(C).submitted,1);
  const range=g.preview.getRange("C7");range.setValue(true);
  g.c.onDailyReportEdit_({source:g.ss,range,value:"TRUE"});
  assert.equal(g.get().report,message);
  assert.equal(range.getValue(),false);
  assert.equal(g.calls.length,0);
});

test("新しい再提出は選択を更新。選択対象・新規回答の除外と復元後にも二重計上なし",()=>{
  const f=fixture();
  f.add(C,100,1); f.add(B,200,2); f.move(B,C,200,"existing");
  f.toggle(C,100); assert.equal(f.selected(C).salesYen,200);
  f.toggle(C,100); assert.equal(f.selected(C).salesYen,100);
  f.add(C,300,3,"sub@example.test");
  assert.equal(f.selected(C).salesYen,300);assert.equal(f.day(C).totals.salesYen,300);
  f.toggle(C,300); assert.equal(f.selected(C).salesYen,100);
  f.toggle(C,300); assert.equal(f.day(C).totals.salesYen,300);
});

test("非採用の移動と採用回答の移動は別。採用者不在時は残りの最新有効回答を計上",()=>{
  const f=fixture();
  f.add(A,111,1); f.add(C,222,2); f.add(C,333,3); f.move(A,C,111,"moving");
  f.move(C,B,333);
  assert.equal(f.selected(C).salesYen,111);
  f.move(C,A,111);
  assert.equal(f.selected(C).salesYen,222);
  assert.equal(f.selected(B).salesYen,333);
});

test("複数回の営業日訂正を逆順で取り消す。取り消しも追記し操作の二重適用を防ぐ",()=>{
  let f=fixture(); f.add(A,55,1);
  f.move(A,B,55); f.move(B,C,55);
  f=fixture(f.e.exportPersistentState());
  f.move(C,B,55,null,true);
  assert.equal(f.selected(B).dateStack.length,1);
  f.move(B,A,55,null,true);
  assert.equal(f.selected(A).dateStack.length,0);
  assert.equal(f.selected(A).dateLog.length,4);
  assert.ok(!f.day(A).cells[0].dateAdjusted);
  assert.equal(f.history().getLastRow(),5);
  assert.throws(()=>f.plan(f.request(A,B,55,true)));
  f.move(A,C,55);
  assert.equal(f.selected(C).dateLog.length,5);
});

test("取り消し先に新規回答があれば比較必須。後からの除外記録を取り消さない",()=>{
  const f=fixture();
  f.add(A,123,1);f.move(A,B,123);
  f.add(A,222,2); f.add(A,333,3); f.toggle(A,333);
  const {p,save}=f.plan(f.request(B,A,123,true));
  assert.equal(p.options.length,2);
  assert.equal(save().saved,false);
  f.move(B,A,123,"moving",true);
  assert.equal(f.selected(A).salesYen,123);
  assert.ok(f.detail(A).records.find(r=>r.salesYen===333).cancelledAt);
  assert.equal(f.detail(A).records.length,3);
});

test("除外中の回答を訂正・取り消ししても除外継続。訂正済み回答の除外復帰も原本キーが一致",()=>{
  const f=fixture(); f.add(A,100,2); f.add(C,200,1);
  f.toggle(A,100); f.move(A,C,100);
  assert.equal(f.selected(C).salesYen,200);
  assert.ok(f.detail(C).records[0].cancelledAt);
  f.move(C,A,100,null,true);
  assert.equal(f.day(A).cells[0].state,"cancelled");
  f.toggle(A,100);f.move(A,B,100); f.toggle(B,100);
  assert.equal(f.day(B).submitted,0);
  f.toggle(B,100);assert.equal(f.selected(B).salesYen,100);
  assert.equal(f.history().getLastRow(),4);
});

test("回答日と有効営業日のJST差で警告・詳細・全期間件数を更新し、未来日の警告も表示",()=>{
  const f=fixture();f.add(A,100,1);
  const alerts=()=>f.c.getResponseHistory({end:C}).alerts.length;
  assert.equal(alerts(),1);assert.match(f.selected(A).warningReason,/3日前/);
  f.move(A,C,100);
  assert.equal(alerts(),0);assert.equal(f.selected(C).warning,false);
  assert.equal(f.day(C).cells[0].warning,false);
  const future="2026-12-19";
  const {p}=f.plan(f.request(C,future,100));
  assert.equal(p.future,true);assert.match(p.warning,/未来/);
  f.move(C,future,100);
  assert.equal(alerts(),1);assert.match(f.selected(future).warningReason,/未来/);
  assert.equal(f.day(future).totals.salesYen,100);
});

test("未入力・同日・不正日・理由の型・架空ID・店舗偽装・余計な引数・任意の取り消し先を拒否",()=>{
  const f=fixture();f.add(A,5,1);
  const q=f.request(A,B,5), before=f.e.exportPersistentState();
  for(const patch of [{to:""},{to:"2026-02-30"},{to:"0000-01-01"},{to:A},{to:123},{to:"26-12-16"},{reason:{}},
    {reason:"\u0000"},{id:"foreign"},{storeId:"salon-02"},{salesYen:1},{undo:true},{date:B}]){
    assert.throws(()=>f.plan({...q,...patch}));
  }
  assert.deepEqual(f.e.exportPersistentState(),before);
  f.move(A,B,5);
  assert.throws(()=>f.plan(f.request(B,C,5,true)));
});

test("二重確定・古い詳細と確認後の新規回答、除外復帰、訂正、送信、再集計を拒否",()=>{
  for (const change of ["form","cancel","restore","move","chat","preview","another","double","reason"]) {
    const f=fixture(); f.add(A,100,1); f.add(C,200,2); f.recalc(A);
    const q=f.request(A,C,100), {p,save}=f.plan(q);
    const choice=p.options[0].choice;
    if(change==="form") f.add(C,300,3);
    if(change==="cancel"||change==="restore") f.toggle(C,200);
    if(change==="restore") f.toggle(C,200);
    if(change==="move") f.move(C,B,200);
    if(change==="chat") f.send(A);
    if(change==="preview") f.recalc(C);
    if(change==="another") f.move(A,B,100);
    if(change==="double") assert.equal(save(choice).saved,true);
    const before=f.e.exportPersistentState();
    const res=change==="reason"?f.c.saveBusinessDateChange({...q,reason:"改変",confirmation:p.confirmation,choice}):save(choice);
    assert.equal(res.saved,false,change);
    assert.deepEqual(f.e.exportPersistentState(),before,change);
    if(change==="another"||change==="double")assert.throws(()=>f.plan(q));
  }
});

test("両日送信済み、ONのまま訂正しても送信せず、変更両日を訂正版候補にする",()=>{
  const f=fixture(); f.add(A,120,1);f.add(B,240,2);
  assert.equal(f.send(A).status,"送信済み");assert.equal(f.send(B).status,"送信済み");
  const calls=f.calls.slice(), history=()=>f.ss.getSheetByName("Chatwork送信履歴").getDataRange().getValues();
  const old=history();
  f.e.properties.setProperty("salon.chatworkAuto","ON");
  const {p}=f.plan(f.request(A,B,120));
  assert.deepEqual(p.options[0].after.map(d=>d.changed),[true,false]);
  assert.deepEqual(p.options[1].after.map(d=>d.changed),[true,true]);
  const res=f.move(A,B,120,"moving");
  assert.ok(res.days.every(d=>d.sent && d.status==="送信後に内容変更あり"));
  assert.deepEqual(f.calls,calls); assert.deepEqual(history(),old);
  assert.equal(f.get().chatwork.correction,true);
  assert.equal(f.recalc(A).chatwork.correction,true);
  assert.equal(f.send(B).status,"送信済み");
  assert.equal(history().at(-1)[5],"訂正版");
  assert.equal(history().at(-1)[6],"【訂正版】\n"+f.get().report);
});

test("両日送信済みでも採用内容が同じ日は送信済み。影響しないC4の保存枠を一切書き換えない",()=>{
  const f=fixture(); f.add(A,50,1); f.add(B,70,2); f.add(C,300,3);
  f.send(A); f.send(B); f.recalc(C);
  const before=plain(f.get()),history=f.c.getChatworkHistory().length;
  const result=f.move(A,B,50,"existing");
  assert.deepEqual(result.days.map(d=>d.changed),[true,false]);
  assert.deepEqual(plain(f.get()),before);
  assert.equal(f.recalc(B).chatwork.canSend,false);
  assert.equal(f.c.getChatworkHistory().length,history);
});

test("送信結果不明行が残っている日は訂正しても再送不可",()=>{
  const f=fixture(); f.add(A,70,1);
  f.c.UrlFetchApp.fetch=(_,opt)=>({getResponseCode:()=>200,getContentText:()=>opt.method==="post"?"{}":'{"room_id":1234}'});
  assert.equal(f.send(A).status,"送信結果要確認");
  f.move(A,B,70);
  assert.equal(f.get().chatwork.canSend,false);
  assert.equal(f.get().chatwork.status,"送信結果要確認");
});

test("訂正確定後に再集計障害が出ても成立・重複禁止・古い本文の無効化を維持",()=>{
  const f=fixture(); f.add(A,99,2);f.recalc(A);
  const {save}=f.plan(f.request(A,B,99));
  const format=f.c.SalonDailyReport.formatReport;
  f.c.SalonDailyReport.formatReport=()=>{throw Error("集計停止");};
  const result=save();
  assert.equal(result.saved,true);
  assert.match(result.message,/再集計を確認できません/);
  assert.equal(f.get().canCopy,false);
  assert.equal(f.get().report,"");
  f.c.SalonDailyReport.formatReport=format;
  assert.equal(save().saved,false);
  assert.equal(f.history().getLastRow(),2);
  assert.equal(f.selected(B).salesYen,99);
  assert.match(f.recalc(B).report,/連絡99/);
});

test("旧店舗名回答の営業日移動と既存除外履歴の共存、旧行の内容変化で取り違え停止",()=>{
  const f=fixture(),old=f.ss.insertSheet("旧回答"), samples=createSheetScenario(1), date="2026-12-10";
  old.getRange(1,1,samples.length,samples[0].length).setValues(samples);
  f.e.properties.setProperty("salon.legacyResponseSheetId",String(old.getSheetId()));
  f.add(A,77,2); f.toggle(A,77);
  f.move(date,A,10000);
  assert.equal(f.day(date).submitted,11);
  assert.equal(f.selected(A).salesYen,10000);
  assert.deepEqual(old.getDataRange().getValues(),samples);
  old.getRange(2,4).setValue(12345);
  assert.throws(()=>f.day(A));
});

test("管理外の同名シート、改ざん、重複ID、別用途のシートを上書きしない",()=>{
  const f=fixture();f.add(A,88,1);
  const {save}=f.plan(f.request(A,B,88));
  const other=f.ss.insertSheet("営業日訂正履歴");other.getRange("A1").setValue("別用途");
  assert.equal(save().saved,false);
  assert.equal(other.getRange("A1").getValue(),"別用途");
  const g=fixture();g.add(A,88,1);g.move(A,B,88);
  const row=g.history().getDataRange().getValues()[1];
  g.history().getRange(3,1,1,row.length).setValues([row]);
  assert.throws(()=>g.detail(B),/管理ID/);
});

test("既存ロック内の割り込み停止・C7待機中の確定禁止。営業日未確定の回答は訂正不可",()=>{
  const f=fixture(); f.add(A,55,1); f.add(B,66,2,"unknown@example.test");f.recalc(A);
  const {save}=f.plan(f.request(A,B,55));
  f.e.state.locks=1;
  assert.throws(()=>save());
  f.e.state.locks=0;
  f.preview.getRange("C7").setValue(true);
  assert.equal(save().saved,false);
  assert.equal(f.history(),null);
  const d=f.detail(B,"");
  assert.throws(()=>f.plan({date:B,to:A,id:d.records[0].id,storeId:"",snapshot:d.snapshot,undo:false,reason:""}));
});

test("集計・回答履歴・設定から独立した内部関数、両版のビルド、幅に応じた比較欄",()=>{
  for (const dir of ["apps-script","apps-script-maintenance"]) {
    const code=fs.readFileSync(dir+"/Code.gs","utf8"), html=fs.readFileSync(dir+"/Headquarters.html","utf8");
    assert.ok(code.includes(fs.readFileSync("gas/business-date.js","utf8").trim()));
    assert.match(html,/date-compare \{[^}]*repeat\(2,minmax\(0,1fr\)\)/);
    assert.match(html,/date-compare > \* \{[^}]*overflow-wrap: anywhere/);
    assert.match(html,/◆ 営業日訂正済み/);
    assert.doesNotMatch(code+html,/dateDemo|simulateMorning/);
  }
});

const flatten=node=>[node,...node.children.flatMap(flatten)];
function screen(f) {
  const ui=browser(), el=k=>ui.elements.get(k), body=el("historyBody"), last=()=>ui.requests.at(-1);
  function execute(q=last()){
    const fn={read:"getHeadquartersPreview",history:"getResponseHistory",datePlan:"previewBusinessDateChange",dateSave:"saveBusinessDateChange"}[q.kind];
    const res=f.c[fn](q.request);
    q.success(JSON.parse(JSON.stringify(res,(_,v)=>v===null?undefined:v)));
    return res;
  }
  execute();ui.click("historyTab");execute();
  const cell=(i=0,d=0)=>el("historyTable").children[1].children[i].children[d+1];
  const press=node=>node.listeners.get("click")();
  const open=(i=0,d=0)=>{press(cell(i,d).children[0]);execute();};
  const action=(label,i=0)=>press(body.children[i].children.find(child=>child.textContent===label));
  const text=()=>flatten(body).map(x=>x.textContent).join("\n");
  const type=name=>flatten(body).filter(n=>n.type===name);
  const input=(day,reason="")=>{
    type("date")[0].value=day;
    body.children.filter(n=>n.textContent==="理由（任意）")[0].children[0].value=reason;
    ui.click("historySave");
  };
  return {ui,el,body,last,execute,cell,open,action,text,type,input};
}

test("模擬DOMで入力・戻る・キャンセルと未来日注意、無効日拒否、任意理由の安全な文字表示",()=>{
  const f=fixture();f.add(C,300,1);f.recalc(C);
  const v=screen(f);v.open();
  v.action("営業日を訂正");
  const n=v.ui.requests.length;
  for(const day of ["","0000-01-01","2026-02-30",C]){
    v.input(day);assert.equal(v.ui.requests.length,n);
    assert.match(v.el("historyError").textContent,/実在/);
  }
  v.input("2026-12-20","=<img>");
  v.execute();
  assert.match(v.text(),/本日（日本時間）より未来/);assert.match(v.text(),/=<img>/);
  assert.equal(v.el("historySave").textContent,"訂正する");
  const count=v.ui.requests.length;
  v.el("historySave").listeners.get("click")({detail:2});
  assert.equal(v.ui.requests.length,count);
  assert.equal(f.history(),null);
  v.ui.click("historyBack");
  assert.equal(v.type("date")[0].value,"2026-12-20");
  v.ui.click("dateCancel");
  assert.equal(v.el("historyDialog").open,true);
  assert.equal(f.history(),null);
  assert.match(v.text(),/集計から除外/);
});

test("比較の初期値は未選択。比較列・以前の履歴・影響・保存連打・移動後の自動同期と取り消し",()=>{
  const f=fixture();
  f.add(B,50,1); f.add(B,70,2); f.add(C,120,3,"sub@example.test");
  f.send(B); f.send(C);
  const v=screen(f);v.open();v.action("営業日を訂正");v.input(B,"営業日を修正");
  const plan=v.execute(),radios=v.type("radio");
  assert.equal(radios.length,2);
  assert.ok(radios.every(r=>!r.checked));
  assert.equal(v.el("historySave").disabled,true);
  assert.equal(flatten(v.body).filter(n=>n.className==="different").length,6);
  for(const word of ["既存回答を採用","訂正する回答を採用","sub@example.test","one@example.test","連絡50","連絡70","連絡120","当日キャンセル"])
    assert.ok(v.text().includes(word),word);
  const n=v.ui.requests.length;
  v.ui.click("historySave");assert.equal(v.ui.requests.length,n);
  radios[0].checked=true;radios[0].listeners.get("change")();
  assert.match(v.text(),/集計対象は変更なし/);
  radios[0].checked=false;
  radios[1].checked=true;radios[1].listeners.get("change")();
  assert.match(v.text(),/未提出（集計対象なし）/);
  assert.equal((v.text().match(/送信済みの日報に影響/g)||[]).length,2);
  assert.equal(v.el("historySave").disabled,false);
  v.ui.click("historySave");v.ui.click("historySave");
  assert.equal(v.ui.requests.length,n+1);
  assert.equal(v.last().request.choice,plan.options[1].choice);
  const result=v.execute();
  assert.equal(result.saved,true);
  assert.equal(v.el("reportText").textContent,"");
  v.execute(v.ui.requests[n+1]);v.execute();v.execute();
  assert.equal(v.el("businessDate").textContent,C);
  assert.match(v.el("reportText").textContent,/提出店舗数：0／12店舗/);
  assert.equal(v.el("sendStatus").textContent,"送信後に内容変更あり");
  assert.equal(v.cell().className,"missing");
  assert.equal(v.cell(0,1).children[0].attributes["data-adjusted"],"");
  assert.equal(v.cell(0,1).attributes["data-has-note"],"");
  assert.match(v.cell(0,1).children[0].textContent,/⚠ 120 ↺/);
  assert.match(v.text(),/元の営業日 2026-12-17/);
  assert.match(v.text(),/営業日訂正履歴/);
  assert.match(v.text(),/比較で非採用/);
  assert.match(v.text(),/営業日を修正/);
  v.action("営業日訂正を取り消す");
  assert.equal(v.type("date")[0].disabled,true);
  assert.equal(v.type("date")[0].value,C);
  v.ui.click("historySave");v.execute();
  assert.equal(v.el("historySave").textContent,"訂正を取り消す");
  assert.equal(f.history().getLastRow(),2);
  v.ui.click("historySave"); v.execute();
  assert.equal(f.selected(C).salesYen,120);
  assert.equal(f.selected(B).salesYen,70);
  assert.equal(f.history().getLastRow(),3);
});

test("6つの確認用ケースを同一環境で順次実行しても対象店舗ごとの結果が一致",()=>{
  const e=dateDemo(Date.parse("2026-12-18T12:00:00+09:00")),c=e.context;
  const detail=(i,date)=>c.getResponseHistory({storeId:stores[i].id,date});
  const date=n=>"2026-12-"+n;
  const initial=plain(c.getChatworkHistory());
  const apply=(i,a,b,winner="",undo=false)=>{
    const d=detail(i,date(a)),r=d.records.find(v=>v.selected);
    const q={storeId:d.storeId,id:r.id,date:d.date,snapshot:d.snapshot,to:date(b),reason:"確認",undo};
    const p=c.previewBusinessDateChange(q);
    const result=c.saveBusinessDateChange({...q,choice:winner==="existing"?p.records.find(v=>v.selected).id:winner==="moving"?r.id:"",confirmation:p.confirmation});
    assert.equal(result.saved,true);
    assert.deepEqual(plain(result.days),plain(p.options[winner==="moving"?1:0].after));
    return result.days;
  };
  const first=apply(2,16,17);
  assert.equal(first[0].selected,null); assert.equal(first[1].selected.sales,24680);
  assert.equal(apply(6,13,14,"existing")[1].selected.sales,61000);
  assert.equal(apply(0,17,14)[0].selected.sales,78000);
  assert.equal(detail(5,C).records[0].warning,true);
  apply(5,17,16);
  assert.equal(detail(5,B).records[0].warning,false);
  const sent=apply(11,11,12,"moving");
  assert.ok(sent.every(d=>d.sent && d.changed));
  assert.equal(sent[1].selected.sales,111060);
  apply(7,15,14,"",true);apply(7,14,15);
  assert.equal(detail(7,A).records[0].dateLog.length,3);
  assert.deepEqual(plain(c.getChatworkHistory()),initial);
});

test("訂正行の確定を照合できない場合は成功表示も自動再試行も行わない",()=>{
  const f=fixture();f.add(A,12,1);f.move(A,B,12);
  const {save}=f.plan(f.request(B,C,12));
  const sheet=f.history();
  f.c.SpreadsheetApp.flush=()=>{
    // 模擬ストレージが新規行を確定できず、書き込みが取り消された場合
    for(let k=1;k<=14;k++)sheet.cells.delete("3,"+k);
    throw Error("保存結果不明");
  };
  assert.throws(save,/保存結果/);
  assert.equal(f.selected(B).salesYen,12);
  assert.equal(sheet.getLastRow(),2);
});

test("取り消し先の比較でも未選択は保存不可。通常の再提出と違う選択を同時刻でも保持",()=>{
  const f=fixture();f.add(A,101,1); f.move(A,B,101); f.add(A,202,1,"sub@example.test");
  const {p,save}=f.plan(f.request(B,A,101,true));
  assert.equal(save().saved,false);
  assert.equal(p.options.length,2);
  f.move(B,A,101,"moving",true);
  assert.equal(f.selected(A).salesYen,101);
  f.add(A,303,1);
  assert.equal(f.selected(A).salesYen,303);
});

const uiText=node=>flatten(node).map(n=>n.textContent).join("");
const dateTables=v=>flatten(v.body).filter(n=>n.className==="date-table");
const actionIds=v=>["historyClose","dateCancel","historyBack","historySave"].filter(k=>!v.el(k).hidden);
function pick(v,index) {
  const radios=v.type("radio");
  radios.forEach((r,i)=>r.checked=i===index);
  radios[index].listeners.get("change")();
}
function finishCorrection(v){
  const n=v.ui.requests.length;
  v.ui.click("historySave");
  assert.equal(v.last().kind,"dateSave");
  const result=v.execute();
  assert.ok(result.saved);
  v.execute(v.ui.requests[n+1]);v.execute();v.execute();
  const box=v.el("historyResult");
  assert.equal(box.hidden,false);
  assert.deepEqual(actionIds(v),["historyClose"]);
  const table=box.children[1];
  assert.equal(table.className,"date-result");
  assert.deepEqual(table.children[0].children[0].children.map(uiText),["区分","営業日","集計対象","Chatwork"]);
  return table.children[1].children.map(row=>row.children.map(uiText));
}

test("訂正操作のボタン構成と戻る・キャンセル。任意の理由と日付を維持し保存しない",()=>{
  const f=fixture(); f.add(C,24680,1); f.recalc(C);
  const before=f.detail(C),preview=f.get(),v=screen(f);
  v.open();assert.deepEqual(actionIds(v),["historyClose"]);
  v.action("営業日を訂正");
  assert.deepEqual(actionIds(v),["dateCancel","historySave"]);
  assert.equal(v.el("historySave").textContent,"訂正内容を確認");
  const reason="入力を確認 <訂正>\n二行目";
  v.input(B,reason);v.execute();
  assert.deepEqual(actionIds(v),["dateCancel","historyBack","historySave"]);
  assert.equal(v.body.children[0].children[0].textContent,stores[0].name);
  assert.match(v.text(),/2026\/12\/17 → 2026\/12\/16/);
  assert.ok(uiText(v.body).includes("訂正理由　"+reason));
  assert.match(v.text(),/元の回答は削除されません。Chatworkへの送信は行いません/);
  v.ui.click("historyBack");
  assert.equal(v.type("date")[0].value,B);
  assert.equal(v.body.children.find(n=>n.textContent==="理由（任意）").children[0].value,reason);
  v.ui.click("historySave");v.execute();v.ui.click("dateCancel");
  assert.deepEqual(actionIds(v),["historyClose"]);
  assert.match(v.text(),/24,680円/);
  assert.equal(v.ui.requests.some(q=>q.kind==="dateSave"),false);
  assert.deepEqual(f.detail(C),before);assert.deepEqual(f.get(),preview);assert.equal(f.history(),null);
});

test("比較は3列7項目で最下段が採用欄。選択したIDと列・数値差・対象日ごとの影響が一致",()=>{
  const f=fixture();f.add(B,61000,1);f.add(C,67870,2,"sub@example.test");f.send(B);f.recalc(C);
  const v=screen(f);v.open();v.action("営業日を訂正");v.input(B);const plan=v.execute();
  const [table]=dateTables(v),rows=table.children[2].children;
  assert.equal(dateTables(v).length,1);
  assert.deepEqual(table.children[1].children[0].children.map(uiText),["項目","既存回答（集計対象）","訂正する回答"]);
  assert.ok(rows.every(row=>row.children.length===3 && row.children[0].scope==="row"));
  assert.deepEqual(rows.map(row=>row.children[0].textContent),["回答日時","売上金額","来店客数","当日キャンセル","回答アカウント","連絡事項","採用する回答"]);
  assert.deepEqual(rows[1].children.map(uiText),["売上金額","61,000円","67,870円"]);
  assert.match(uiText(rows[0]),/2026-12-18 .*2026-12-18 /);
  assert.equal(table.attributes["data-selected"],undefined);
  assert.ok(v.el("historySave").disabled);
  const count=v.ui.requests.length;
  for(const i of [0,1]){
    const radio=rows[6].children[i+1].children[0].children[0];
    assert.equal(radio,v.type("radio")[i]);
    assert.equal(radio.value,plan.options[i].choice);
    assert.equal(radio.checked,false);
    pick(v,i);
    assert.equal(table.attributes["data-selected"],i?"moving":"existing");
    assert.equal(rows[1].children[i+1].className,"different");
    assert.equal(dateTables(v).length,2);
    const impact=dateTables(v)[1];
    assert.deepEqual(impact.children[1].children[0].children.map(uiText),["項目","訂正元 12/17","訂正先 12/16"]);
    const changes=impact.children[2].children;
    assert.equal(uiText(changes[1].children[1]),"1/12店舗 → 0/12店舗");
    assert.equal(uiText(changes[2].children[1]),"67,870円 → 0円");
    assert.equal(uiText(changes[2].children[2]),i?"61,000円 → 67,870円":"61,000円");
    assert.equal(uiText(changes[3].children[2]),i?"2人 → 3人":"2人");
    assert.equal(uiText(changes[4].children[2]),i?"1件 → 2件":"1件");
    assert.equal(flatten(changes[2].children[2]).some(n=>n.className==="date-after"),!!i);
    assert.equal(changes[5].children[2].children.at(i?1:0).attributes["data-status"],i?"送信後に内容変更あり":"送信済み");
    assert.equal(v.ui.requests.length,count);
  }
  pick(v,0);
  const done=finishCorrection(v);
  assert.equal(done[1][2],"61,000円");
  assert.match(done[1][3],/^送信済み /);
  assert.equal(f.selected(B).salesYen,61000);
});

test("完了表示は0円と未提出を区別。取り消し確認に戻る・閉じるはなく両日が逆転する",()=>{
  const f=fixture();f.add(C,0,1);f.recalc(C);
  const v=screen(f);v.open();v.action("営業日を訂正");v.input(B);v.execute();
  assert.doesNotMatch(v.text(),/訂正理由/);
  const row=dateTables(v)[0].children[2].children[0];
  assert.match(uiText(row.children[1]),/^0円 → 未提出/);
  assert.match(uiText(row.children[2]),/^未提出.* → 0円/);
  const from=["訂正元","12/17","未提出","未送信"],to=["訂正先","12/16","0円","未送信"];
  assert.deepEqual(finishCorrection(v),[from,to]);
  assert.equal(v.el("historyResult").children[0].textContent,"営業日を訂正しました（青葉店）");
  assert.equal(v.el("historyNotice").textContent,"青葉店の営業日を訂正しました。12/17 → 12/16");
  v.action("営業日訂正を取り消す");v.ui.click("historySave");v.execute();
  assert.deepEqual(actionIds(v),["dateCancel","historySave"]);
  assert.equal(v.el("historySave").textContent,"訂正を取り消す");
  v.ui.click("dateCancel");assert.equal(f.history().getLastRow(),2);
  v.action("営業日訂正を取り消す");v.ui.click("historySave");v.execute();
  assert.deepEqual(finishCorrection(v),[["訂正元","12/16","未提出","未送信"],["訂正先","12/17","0円","未送信"]]);
  assert.equal(v.el("historyResult").children[0].textContent,"営業日の訂正を取り消しました（青葉店）");
  assert.equal(f.selected(C).salesYen,0);assert.equal(f.selected(B),undefined);
});

test("訂正元の旧回答再採用と送信結果要確認を保存後の表・一覧に正しく反映",()=>{
  const f=fixture();f.add(C,78000,1);f.add(C,85000,2);f.add(B,500,1,"two@example.test");
  f.c.UrlFetchApp.fetch=(_,opt)=>({getResponseCode:()=>200,getContentText:()=>opt.method==="post"?"{}":'{"room_id":1234}'});
  assert.equal(f.send(B).status,"送信結果要確認");f.recalc(C);
  const v=screen(f);v.open();v.action("営業日を訂正");v.input(B);v.execute();
  assert.match(uiText(v.body),/85,000円 → 78,000円以前の回答を再採用/);
  assert.match(uiText(v.body),/500円 → 85,500円/);
  assert.deepEqual(finishCorrection(v),[["訂正元","12/17","78,000円","未送信"],["訂正先","12/16","85,000円","送信結果要確認"]]);
  assert.equal(f.day(B).totals.salesYen,85500);
  assert.equal(f.day(C).totals.salesYen,78000);
  assert.match(v.el("historyNotice").textContent,/⚠ 12\/16 送信結果要確認/);
  assert.doesNotMatch(v.el("historyNotice").textContent,/円/);
});

test("長い回答アカウント・改行・特殊文字を比較欄で省略せず文字列として表示",()=>{
  const f=fixture(),email="a".repeat(58)+"@example.test",notes="<script> & \"引用\"\n"+"長い連絡事項".repeat(80);
  f.add(B,100,1);
  f.e.accountsSheet().getRange("C2").setValue(email);
  f.e.submitForm({businessDate:C,salesYen:120,visitors:2,sameDayCancellations:1,notes},email,new Date(f.e.state.now+120000));
  f.recalc(C);
  const v=screen(f);v.open();v.action("営業日を訂正");v.input(B);v.execute();
  const rows=dateTables(v)[0].children[2].children;
  assert.equal(rows[4].children[2].textContent,email);
  assert.equal(rows[5].children[2].textContent,notes);
  assert.equal(rows[5].children[2].children.length,0);
  assert.equal(flatten(v.body).filter(n=>n.className==="different").length,2);
});

test("両生成版で回答比較はPCの固定列幅と狭幅の2列を使い分け、見出しと操作欄を固定",()=>{
  for(const dir of ["apps-script","apps-script-maintenance"]){
    const html=fs.readFileSync(dir+"/Headquarters.html","utf8");
    assert.match(html,/\.date-table, \.date-result \{[^}]*table-layout: fixed/);
    assert.match(html,/@media \(max-width: 620px\)[\s\S]*?\.date-compare \{[^}]*repeat\(2,minmax\(0,1fr\)\)/);
    assert.match(html,/\.date-table tbody th \{ grid-column: 1 \/ -1/);
    assert.match(html,/#historyTitle, #historyDialog \.dialog-actions \{ position: sticky/);
    assert.match(html,/#historyDialog \{[^}]*overflow-y: auto; overscroll-behavior: contain/);
    for(const side of ["existing","moving"])assert.ok(html.includes('data-selected="'+side+'"'));
  }
});
