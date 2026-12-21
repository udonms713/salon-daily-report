"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const { createFakeGoogle } = require("./helpers/fake-google");
const { browser } = require("./helpers/web-browser"); // Node vm と模擬要素だけを使用
const { createSheetScenario } = require("../samples/sheet-scenarios");
const stores = require("../config/stores.json");
const plain = value => JSON.parse(JSON.stringify(value));
const date = "2026-12-15", id = stores[0].id, email = "a@example.test";
function fixture(maintenance = false) {
  const initial = createFakeGoogle();
  initial.setupReady();
  initial.context.setupDailyReports();
  initial.accountsSheet().getRange("C2").setValue(email);
  initial.accountsSheet().getRange("C3").setValue("b@example.test");
  initial.accountsSheet().getRange(14,1,1,3).setValues([[id,stores[0].name,"sub@example.test"]]);
  const env = createFakeGoogle({ maintenance, persisted: initial.exportPersistentState() });
  env.state.now = Date.parse("2026-12-16T08:15:00+09:00");
  return env;
}
function send(e, amount = 10000, time = "2026-12-16T06:00:00+09:00", day = date, address = email) {
  return e.submitForm({ businessDate: day, salesYen: amount, visitors: amount ? 20 : 0,
    sameDayCancellations: amount ? 1 : 0, notes: "連絡" + amount }, address, new Date(time));
}
function pair(e) {
  send(e);
  send(e,12000,"2026-12-16T07:00:00+09:00",date,"sub@example.test");
}
const week = (e,end = "") => plain(e.context.getResponseHistory({end}));
const detail = (e,storeId = id,day = date) => plain(e.context.getResponseHistory({storeId,date:day}));
const request = (d,i = 0) => ({storeId:d.storeId,date:d.date,snapshot:d.snapshot,id:d.records[i].id,cancel:!d.records[i].cancelledAt});
function toggle(e,i = 0,d = detail(e)) {
  const result = e.context.setResponseCancellation(request(d,i));
  assert.equal(result.saved,true);
  return result;
}
const preview = e => e.context.getHeadquartersPreview();
const ss = e => e.state.spreadsheets.get(e.properties.getProperty("salon.spreadsheetId"));
const sales = e => week(e).days[0].cells[0].sales;

test("初回12店×7日、日本時間の前日、空の一覧に副作用なし",()=>{
  const e=fixture(),before=e.exportPersistentState(), w=week(e);
  assert.deepEqual(w.stores,stores); assert.equal(w.days.length,7);
  assert.equal(w.days[0].date,date);assert.equal(w.days[6].date,"2026-12-09");
  assert.ok(w.days.every(d=>d.cells.length===12&&d.submitted===0&&d.cells.every(c=>c.sales===null)));
  assert.deepEqual(detail(e).records,[]);assert.deepEqual(e.exportPersistentState(),before);
});
for (const [end,start] of [["2027-01-03","2026-12-28"],["2024-03-05","2024-02-28"],["2026-03-03","2026-02-25"]]) {
  test("期間境界 "+end,()=>{
    const w=week(fixture(),end);
    assert.equal(w.days.at(-1).date,start);
    for(let i=0;i<7;i++) assert.equal(Date.parse(end)-Date.parse(w.days[i].date),i*86400000);
  });
}
test("0円と未提出・別日・店別合計と日報の一致",()=>{
  const e=fixture();send(e,0);send(e,45000,undefined,date,"b@example.test");send(e,3200,undefined,"2026-12-14");
  const [d,y]=week(e).days;assert.deepEqual(d.totals,{salesYen:45000,visitors:20,sameDayCancellations:1});
  assert.equal(d.submitted,2);assert.equal(d.cells[0].sales,0);assert.equal(d.cells[2].sales,null);
  assert.equal(y.submitted,1);assert.equal(y.totals.salesYen,3200);
  e.context.runDailyReports_();assert.match(preview(e).report,/2／12店舗[\s\S]*45,000円[\s\S]*20人[\s\S]*1件/);
});
test("別担当者の訂正、新しい順、取消後の対象予測・保存・復元",()=>{
  const e=fixture();pair(e);e.context.runDailyReports_();
  const d=detail(e), before=[e.responseSheet(),e.savedSheet(),e.accountsSheet()].map(s=>s.getDataRange().getValues());
  assert.deepEqual(d.records.map(r=>[r.selected,r.email,r.warning]),[[true,"sub@example.test",false],[false,email,false]]);
  assert.equal(d.records[0].next.sales,10000);assert.equal(d.records[1].next.sales,12000);
  toggle(e);assert.equal(sales(e),10000);assert.match(preview(e).report,/連絡10000/);assert.doesNotMatch(preview(e).report,/連絡12000/);
  assert.equal(detail(e).records[0].cancelledAt,"2026-12-16 08:15:00");
  toggle(e);assert.equal(sales(e),12000);assert.match(preview(e).report,/連絡12000/);
  assert.deepEqual([e.responseSheet(),e.savedSheet(),e.accountsSheet()].map(s=>s.getDataRange().getValues()),before);
});
test("訂正前の取消と古い回答の復元は最新を上書きしない",()=>{
  const e=fixture();pair(e);toggle(e,1);assert.equal(sales(e),12000);
  assert.equal(detail(e).records[1].next.sales,12000);toggle(e,1);assert.equal(sales(e),12000);
});
test("全取消で未提出。別VMでも状態を引き継ぎ、復元後に集計",()=>{
  const e=fixture();pair(e);toggle(e);assert.equal(detail(e).records[1].next,null);toggle(e,1);
  const x=createFakeGoogle({maintenance:false,persisted:e.exportPersistentState()});x.state.now=e.state.now;
  const d=week(x).days[0];assert.equal(d.submitted,0);assert.equal(d.cells[0].count,2);assert.equal(d.cells[0].sales,null);
  x.context.runDailyReports_();assert.match(preview(x).report,/0／12店舗/);toggle(x,1);assert.equal(sales(x),10000);
});
test("取消後の再回答、0円・0人・0件で訂正",()=>{
  const e=fixture();send(e);toggle(e);send(e,0,"2026-12-16T07:58:00+09:00");
  const d=week(e).days[0];assert.equal(d.submitted,1);assert.deepEqual(d.totals,{salesYen:0,visitors:0,sameDayCancellations:0});
  toggle(e,1);assert.equal(sales(e),0);
});
test("同時刻の後着優先も共通処理に従う",()=>{
  const e=fixture();send(e);send(e,5);assert.equal(sales(e),5);assert.equal(detail(e).records[0].salesYen,5);
  toggle(e);assert.equal(sales(e),10000);
});
test("営業日誤入力の取消と正しい日での再回答、正当な過去日を除外しない",()=>{
  const e=fixture();send(e,9000,undefined,"2026-12-14");let d=week(e).days[1];
  assert.equal(d.cells[0].warning,true);assert.equal(d.totals.salesYen,9000);
  toggle(e,0,detail(e,id,d.date));send(e,12000);d=week(e);
  assert.equal(d.days[1].submitted,0);assert.equal(d.days[0].cells[0].warning,false);assert.equal(d.alerts.length,0);
});
test("遠い未来・過去の回答を回答日時から発見、閲覧日で変えない",()=>{
  const e=fixture();send(e,1,undefined,"2023-12-31");send(e,2,"2026-12-16T07:00:00+09:00","2038-04-01");
  e.state.now+=60*86400000;
  assert.deepEqual(week(e).alerts.map(a=>[a.date,a.time]),[["2038-04-01","2026-12-16 07:00:00"],["2023-12-31","2026-12-16 06:00:00"]]);
  assert.equal(week(e,"2038-04-01").days[0].submitted,1);
});
test("日本時間0時の直前・直後の注意判定、複合状態",()=>{
  const e=fixture();send(e,120,"2026-12-15T14:59:59Z");send(e,150,"2026-12-15T15:00:00Z");
  // 日付変更前は当日、変更後は前日。警告と正常が混在する条件も別の送信時刻で維持。
  assert.deepEqual(detail(e).records.map(r=>r.warning),[false,false]);
  assert.equal(week(e).alerts.length,0);
  send(e,90,"2026-12-14T14:59:59Z");
  assert.deepEqual(detail(e).records.map(r=>r.warning),[false,false,true]);
  assert.deepEqual(week(e).days[0].cells[0],{state:"submitted",sales:150,count:3,warning:true});
  toggle(e,2);assert.equal(week(e).days[0].cells[0].warning,false);
});
test("要確認は店舗を推定せず、登録・取消・復元後も集計対象外",()=>{
  const e=fixture();send(e,150,undefined,date,"missing@example.test");e.accountsSheet().getRange("C2").setValue("missing@example.test");
  const w=week(e);assert.equal(w.alerts[0].review,true);assert.equal(w.days[0].submitted,0);
  assert.equal(detail(e,"").records[0].review,true);toggle(e,0,detail(e,""));toggle(e,0,detail(e,""));
  assert.equal(sales(e),null);assert.equal(week(e).alerts[0].review,true);
});
test("アカウント変更でも照合済みの履歴、所属は不変",()=>{
  const e=fixture();send(e);const d=detail(e);const a=e.context.getStoreAccounts()[0];
  assert.ok(e.context.saveStoreAccount({action:"edit",storeId:id,previousEmail:email,email:"after@example.test",snapshot:a.snapshot}).saved);
  assert.deepEqual(detail(e),d);assert.equal(sales(e),10000);
});
test("競合、別店舗・別日・別回答・任意セル指定、二重送信と元状態への復帰後の再送を拒否",()=>{
  const e=fixture();pair(e);const req=request(detail(e));
  for(const change of [{storeId:stores[1].id},{date:"2026-12-14"},{id:"bad"},{cancel:false},{snapshot:"bad"}])
    assert.equal(e.context.setResponseCancellation({...req,...change}).saved,false);
  assert.throws(()=>e.context.setResponseCancellation({...req,row:1}));
  toggle(e);assert.equal(e.context.setResponseCancellation(req).saved,false);toggle(e);
  assert.equal(e.context.setResponseCancellation(req).saved,false);
  const stale=request(detail(e));send(e,3000);assert.equal(e.context.setResponseCancellation(stale).saved,false);
  assert.equal(e.state.locks,0);
});
test("旧形式と新形式を併用、旧行の内容が変化した場合は取り違えを防止",()=>{
  const e=fixture(),sheet=ss(e).insertSheet("旧回答"),rows=createSheetScenario(1);
  sheet.getRange(1,1,rows.length,rows[0].length).setValues(rows);
  e.properties.setProperty("salon.legacyResponseSheetId",String(sheet.id));
  const old="2026-12-10";send(e,18000,undefined,old);
  const d=detail(e,id,old);assert.equal(d.records.length,2);assert.match(d.records[1].id,/^sheet:/);
  toggle(e,0,d);assert.equal(week(e,old).days[0].submitted,12);toggle(e,1,detail(e,id,old));
  assert.equal(week(e,old).days[0].submitted,11);assert.deepEqual(sheet.getDataRange().getValues(),rows);
  sheet.getRange(2,rows[0].indexOf("税込売上金額")+1).setValue(888);
  assert.throws(()=>week(e),/一致しません/);
});
test("同名の未管理シートは利用せず、既存内容を守る",()=>{
  const e=fixture();send(e);const d=detail(e),sheet=ss(e).insertSheet("回答取消履歴");
  sheet.getRange("A1").setValue("別用途");assert.throws(()=>toggle(e,0,d));assert.equal(sheet.getRange("A1").getValue(),"別用途");
});
test("再集計失敗で変更済みを区別し旧本文のコピーを禁止",()=>{
  const e=fixture();send(e);e.context.runDailyReports_();const old=e.context.SalonDailyReport.formatReport;
  e.context.SalonDailyReport.formatReport=()=>{throw Error("模擬障害");};
  assert.match(toggle(e).message,/集計から除外しました。日報を再集計できません/);assert.equal(preview(e).canCopy,false);assert.equal(preview(e).report,"");
  e.context.SalonDailyReport.formatReport=old;e.context.runDailyReports_();assert.match(preview(e).report,/0／12店舗/);
});

function screen(e, transfer = plain) {
  const ui=browser(), el=k=>ui.elements.get(k), last=()=>ui.requests.at(-1);
  const execute=(q=last())=>{
    const method={read:"getHeadquartersPreview",history:"getResponseHistory",cancel:"setResponseCancellation",list:"getStoreAccounts"}[q.kind];
    q.success(transfer(e.context[method](q.request)));
  };
  execute(); ui.click("historyTab"); execute();
  const table=()=>el("historyTable").children;
  const cell=(i=0,j=0)=>table()[1].children[i].children[j+1].children[0];
  const change=(key,value)=>{el(key).value=value;el(key).listeners.get("change")();};
  const press=node=>node.listeners.get("click")();
  const open=(i=0,j=0)=>{press(cell(i,j));execute();};
  const act=()=>press(el("historyBody").children[0].children.at(-1));
  return {ui,el,last,execute,table,cell,change,press,open,act};
}
test("模擬DOMのタブ順、曜日・7日移動、年越しと直近復帰",()=>{
  const e=fixture(),{ui,el,execute,table,last,change}=screen(e);
  assert.match(fs.readFileSync("apps-script/Headquarters.html","utf8"),/id="reportTab"[\s\S]*id="historyTab"[\s\S]*id="accountTab"/);
  assert.equal(table()[1].children.length,12);assert.equal(table()[0].children[0].children[1].textContent,"12/15(火)");
  assert.equal(el("period").textContent,"2026-12-09 〜 2026-12-15");
  ui.click("previousWeek");assert.equal(last().request.end,"2026-12-08");execute();
  ui.click("nextWeek");execute();assert.equal(el("historyEnd").value,date);
  change("historyEnd","2024-03-01");execute();assert.equal(table()[0].children[0].children[2].textContent,"2/29(木)");
  change("historyEnd","2027-01-02");execute();assert.match(el("period").textContent,/2026-12-27 〜 2027-01-02/);
  ui.click("recentWeek");execute();assert.equal(el("historyEnd").value,date);
});
test("絞り込み時の再通信なし、全店合計・0・訂正・未提出・未提出詳細",()=>{
  const e=fixture();pair(e);send(e,0,undefined,date,"b@example.test");
  const {ui,el,cell,table,change,open}=screen(e);
  assert.equal(cell().textContent,"12,000 ↺");assert.equal(cell(1).textContent,"0");assert.equal(cell(2).textContent,"未提出");
  change("historyStore",stores[1].id);assert.equal(table()[1].children.length,1);assert.equal(cell().textContent,"0");
  assert.equal(table()[2].children[0].children[1].textContent,"2/12");assert.equal(table()[2].children[1].children[1].textContent,"12,000");
  assert.match(el("historyScope").textContent,/絞り込み中.*全12店舗/);
  change("historyFilter","warning");assert.equal(table()[1].children.length,0);change("historyFilter","missing");
  assert.equal(table()[1].children.length,1);assert.equal(ui.requests.length,2);
  el("historyScroll").scrollLeft=55;open(0,1);assert.match(el("historyBody").children[0].textContent,/回答はありません/);
  ui.click("historyClose");assert.equal(el("historyScroll").scrollLeft,55);assert.equal(el("historyStore").value,stores[1].id);
});
test("確認画面、キャンセル、連打、セル・詳細・合計更新と古い本文の無効化",()=>{
  const e=fixture();pair(e);e.context.runDailyReports_();
  const {ui,el,cell,table,open,act,last,execute}=screen(e);
  open();act();assert.match(el("historyBody").children[2].textContent,/10,000円/);
  ui.click("historyBack");assert.equal(ui.requests.length,3);act();
  ui.click("historySave");ui.click("historySave");ui.click("historyClose");
  assert.equal(el("copyButton").disabled,true);assert.equal(el("reportText").textContent,"");
  assert.equal(ui.requests.length,4);assert.equal(last().kind,"cancel");assert.equal(el("historyDialog").open,true);
  execute();assert.equal(el("copyButton").disabled,true);assert.equal(el("reportText").textContent,"");
  execute(ui.requests[4]);execute();execute();
  assert.match(el("reportText").textContent,/10,000円/);assert.equal(cell().textContent,"10,000 ↺");
  assert.equal(table()[2].children[1].children[1].textContent,"10,000");
  assert.match(el("historyBody").children[0].children[0].textContent,/除外済み/);
  act();assert.equal(el("historySave").textContent,"集計に戻す");assert.match(el("historyBody").children[2].textContent,/12,000円/);
});
test("通信不明・遅延成功・二重送信を防ぎ再読込可能",()=>{
  const e=fixture();send(e);e.context.runDailyReports_();
  const {ui,el,open,act,last,execute}=screen(e);open();act();assert.match(el("historyBody").children[2].textContent,/未提出/);
  ui.click("historySave");const q=last();ui.timeout(35000);q.success({saved:true});ui.click("historySave");
  assert.equal(ui.requests.filter(r=>r.kind==="cancel").length,1);assert.match(el("historyError").textContent,/再送せず/);
  assert.equal(el("historyTable").children.length,0);assert.equal(el("copyButton").disabled,true);
  ui.click("historyClose");ui.click("historyReload");execute();assert.equal(el("historyTable").children.length,3);
});
test("期間外の導線、回答日絞り込み、店舗未確定表示と注意店舗抽出",()=>{
  const e=fixture();send(e,20,undefined,"2040-02-10");send(e,5,undefined,date,"other@example.test");send(e,100,undefined,"2026-12-14");
  const {ui,el,table,cell,change,press,last,execute}=screen(e);change("historyFilter","warning");
  assert.equal(table()[1].children.length,1);assert.equal(cell(0,1).textContent,"⚠ 100");
  ui.click("showAlerts");assert.equal(el("historyBody").children.length,3);
  change("alertDate","2026-12-16");const children=el("historyBody").children;
  assert.ok(children.some(x=>x.textContent.includes("店舗未確定（集計対象外）")));
  press(children.find(x=>x.textContent.includes("2040-02-10")));assert.equal(last().request.date,"2040-02-10");execute();
  assert.match(el("historyTitle").textContent,/2040-02-10/);ui.click("historyBack");assert.equal(el("alertDate").value,"2026-12-16");
});
test("異常日付を拒否し、変更後に日次・C7・Webの日報全文が一致",()=>{
  const e=fixture();pair(e);assert.throws(()=>week(e,"2026-02-30"));toggle(e);
  e.context.runDailyReports_();const first=preview(e),sheet=ss(e).getSheetByName("本部報告プレビュー"),range=sheet.getRange("C7");
  range.setValue(true);e.context.onDailyReportEdit_({source:ss(e),range,value:"TRUE"});
  assert.equal(preview(e).report,first.report);assert.equal(range.getValue(),false);
  assert.equal(e.context.recalculateHeadquartersReport({businessDate:date,snapshot:preview(e).snapshot}).report,first.report);
});
test("架空の14日間、比較用の全状態、取消と復元、長文、金額桁数",()=>{
  const e=require("../scripts/local-preview").demo(Date.parse("2026-12-16T12:00:00+09:00"));
  const w=week(e),d=w.days[0];assert.equal(d.cells[0].sales,85000);assert.equal(d.cells[0].count,2);
  assert.equal(d.cells[2].count,0);assert.equal(d.cells[3].sales,0);
  assert.equal(d.cells[4].sales,null);assert.equal(d.cells[4].count,1);
  assert.equal(d.cells[0].warning,false);assert.equal(d.cells[1].warning,false);
  assert.equal(detail(e,stores[1].id).records[0].time,"2026-12-15 22:00:00");
  assert.equal(w.days[2].cells[8].warning,true);
  assert.match(detail(e,stores[8].id,"2026-12-13").records[0].warningReason,/3日前/);
  assert.match(detail(e,stores[5].id).records[0].warningReason,/未来/);
  assert.equal(d.cells[5].warning,true);assert.equal(d.cells[7].sales,12345678);
  assert.ok(detail(e,stores[1].id).records[0].notes.length>200);
  assert.ok([...w.days,...week(e,"2026-12-08").days].every(d=>d.submitted>0));
  toggle(e,0,detail(e,stores[4].id));assert.equal(week(e).days[0].cells[4].sales,82000);
});

// 経過時間と暦日差が異なる例を含め、回答日の境界で全経路を照合する。
for (const [label, submitted, business, sent, days] of [
  ["当日", "2026-12-16T08:00:00+09:00", "2026-12-16", "2026-12-16", 0],
  ["前日", "2026-12-16T23:59:59+09:00", "2026-12-15", "2026-12-16", 1],
  ["2日前", "2026-12-15T15:00:00Z", "2026-12-14", "2026-12-16", 2],
  ["3日前", "2026-12-16T01:00:00-05:00", "2026-12-13", "2026-12-16", 3],
  ["未来", "2026-12-16T00:00:00+09:00", "2026-12-17", "2026-12-16", -1],
  ["日本時間の月末最終ミリ秒", "2027-04-30T14:59:59.999Z", "2027-04-29", "2027-04-30", 1],
  ["月初0時", "2027-04-30T15:00:00Z", "2027-04-29", "2027-05-01", 2],
  ["年明けの前日", "2026-12-31T15:00:00Z", "2026-12-31", "2027-01-01", 1],
  ["年明けの2日前", "2026-12-31T15:00:00Z", "2026-12-30", "2027-01-01", 2],
  ["うるう日の前日", "2028-02-28T15:00:00Z", "2028-02-28", "2028-02-29", 1],
  ["うるう日を挟む2日前", "2028-02-29T15:00:00Z", "2028-02-28", "2028-03-01", 2]
]) {
  test("JST暦日と理由・件数・売上の一致 " + label, () => {
    const e = fixture();
    send(e, 12345, submitted, business);
    const warn = days < 0 || days > 1;
    const expected = !warn ? "" : "回答日は" + sent.replaceAll("-", "/") + "ですが、営業日は" +
      business.replaceAll("-", "/") + "です。" + (days < 0 ? "未来の営業日が指定されています。" :
        "回答日の" + days + "日前が指定されています。");
    const response = detail(e, id, business).records[0];
    assert.equal(response.time.slice(0, 10), sent);
    assert.equal(response.warning, warn);
    assert.equal(response.warningReason, expected);
    assert.equal(response.selected, true);
    const w = week(e, business);
    assert.equal(w.days[0].cells[0].warning, warn);
    assert.equal(w.days[0].totals.salesYen, 12345);
    assert.equal(w.days[0].submitted, 1);
    assert.equal(w.alerts.length, Number(warn));
    if (warn) assert.equal(w.alerts[0].warning, true);
    e.state.now += 180 * 86400000;
    assert.deepEqual(week(e, "2030-05-06").alerts, w.alerts);
    assert.equal(detail(e, id, business).records[0].warningReason, expected);
  });
}

test("画面の注意理由、絞り込み、全期間件数。未確定回答の件数は営業日の注意と区別", () => {
  const e = fixture();
  send(e, 100, "2026-12-15T23:59:59+09:00");
  send(e, 200, undefined, "2026-12-13", "b@example.test");
  send(e, 300, "2026-12-14T23:59:59+09:00", date, "b@example.test");
  send(e, 400, undefined, date, "unknown@example.test");
  const {ui, el, open, change, table, cell} = screen(e);
  const body = () => el("historyBody").children[0].children.map(n => n.textContent).join("\n");
  assert.equal(el("showAlerts").textContent, "全期間の要確認 3件（営業日 2件）");
  open();
  assert.doesNotMatch(body(), /⚠|営業日要確認|指定されています/);
  ui.click("historyClose");
  change("historyFilter", "warning");
  assert.equal(table()[1].children.length, 1);
  assert.equal(table()[1].children[0].children[0].textContent, "桜台店");
  assert.equal(cell(0,2).textContent, "⚠ 200");
  open(0,2);
  assert.match(body(), /回答日は2026\/12\/16ですが、営業日は2026\/12\/13です。回答日の3日前が指定されています。/);
  assert.match(body(), /回答日時（日本時間） 2026-12-16 06:00:00/);
  ui.click("historyClose"); open();
  assert.match(body(), /未来の営業日が指定されています。/);
});

test("除外・再採用の前後で日報と警告・全期間件数が同期する", () => {
  const e = fixture(true);
  send(e, 34000, "2026-12-17T00:00:00+09:00");
  e.context.runDailyReports_();
  assert.match(preview(e).report, /34,000円/);
  const w = week(e);
  assert.equal(w.alerts.length, 1);
  toggle(e);
  assert.equal(week(e).alerts.length, 0);
  assert.equal(week(e).days[0].cells[0].warning, false);
  assert.match(preview(e).report, /0／12店舗/);
  toggle(e);
  assert.deepEqual(week(e), w);
  assert.match(preview(e).report, /34,000円/);
});

test("全操作の確認文と保存後の採用回答・金額・完了表示を照合し、原本と内部形式を保全", () => {
  const e = fixture();
  pair(e);
  e.context.runDailyReports_();
  const source = () => [e.responseSheet(),e.savedSheet()].map(s => s.getDataRange().getValues());
  const initial = source(), original = preview(e).report;
  const {ui, el, open, press, execute, cell} = screen(e);
  open();
  function operate(i, before, after, explanation) {
    const d = detail(e), target = d.records[i], action = target.cancelledAt ? "集計に戻す" : "集計から除外";
    const control = el("historyBody").children[i].children.at(-1);
    assert.equal(control.textContent, action);
    press(control);
    assert.equal(el("historySave").textContent, action);
    const text = el("historyBody").children.map(n => n.textContent).join("\n");
    assert.match(text, /青葉店　営業日 2026-12-15/);
    assert.ok(text.includes("回答日時（日本時間） " + target.time));
    assert.ok(text.includes("対象回答の売上 " + target.salesYen.toLocaleString("ja-JP") + "円"));
    assert.ok(text.includes("操作前の集計対象\n" + before + "\n\n操作後の集計対象\n" + after));
    assert.ok(text.includes(explanation));
    assert.match(text, /元のGoogleフォーム回答は削除されません/);
    assert.deepEqual(source(), initial);
    const index = ui.requests.length;
    ui.click("historySave");
    execute(); execute(ui.requests[index + 1]); execute(); execute();
    const selected = detail(e).records.find(r => r.selected);
    assert.equal(selected?.id, target.next?.id);
    assert.equal(sales(e), selected?.salesYen ?? null);
    assert.equal(selected ? "回答日時 " + selected.time + "\n" + selected.email + "　売上 " +
      selected.salesYen.toLocaleString("ja-JP") + "円" : none, after);
    assert.equal(el("historyResult").textContent, target.cancelledAt ? "集計に戻しました。" : "集計から除外しました。");
    assert.deepEqual(source(), initial);
  }
  const first = "回答日時 2026-12-16 06:00:00\na@example.test　売上 10,000円";
  const second = "回答日時 2026-12-16 07:00:00\nsub@example.test　売上 12,000円";
  const none = "未提出（集計対象なし）";
  operate(1, second, second, "集計結果は変わりません");
  operate(1, second, second, "集計結果は変わりません");
  operate(0, second, first, "直前の有効な回答が集計対象");
  operate(1, first, none, "未提出扱いになります");
  assert.equal(cell().textContent, "除外済み");
  assert.match(preview(e).report, /0／12店舗/);
  operate(1, none, first, "元の回答日時");
  operate(0, first, second, "元の回答日時");
  assert.equal(preview(e).report, original);
  const log = ss(e).getSheetByName("回答取消履歴").getDataRange().getValues();
  assert.deepEqual(log.slice(1).map(r => r[2]), ["取消","復元","取消","取消","復元","復元"]);
});

test("同額の訂正でも別回答へ切り替わることを明示。0円も未提出とは区別", () => {
  const e = fixture();
  send(e, 0); send(e, 0, "2026-12-16T07:30:00+09:00", date, "sub@example.test");
  const {el,open,act} = screen(e);
  open();act();
  const text = el("historyBody").children[2].textContent;
  assert.match(text,/07:30:00[\s\S]*売上 0円[\s\S]*06:00:00[\s\S]*売上 0円[\s\S]*直前の有効な回答/);
  assert.doesNotMatch(text,/未提出|変わりません/);
});

test("両版の画面から旧操作名を除き、既存の記録名は保持する", () => {
  for (const dir of ["apps-script","apps-script-maintenance"]) {
    const page = fs.readFileSync(dir + "/Headquarters.html","utf8");
    assert.match(page, /class="cancelled">除外済み/);
    assert.doesNotMatch(page.split("\n").filter(line => !line.trim().startsWith("//")).join("\n"), /取消|復元/);
    assert.match(fs.readFileSync(dir + "/Code.gs","utf8"), /"回答取消履歴"/);
  }
});


// google.script.run の応答でオブジェクトの null 項目が省略される場合も、
// 生成された運用版のサーバーから HTML 内の成功ハンドラーまで通す。
const omitNull = value => JSON.parse(JSON.stringify(value, (key, v) => v === null ? undefined : v));
function checkHistoryCell(view, i, j, label, style) {
  const td = view.table()[1].children[i].children[j + 1];
  assert.equal(td.children[0].textContent, label);
  assert.equal(td.className, style);
  assert.doesNotMatch(td.children[0].attributes["aria-label"], /undefined|null/);
}
function checkHistoryTotals(view, expected) {
  assert.deepEqual(view.table()[2].children.map(tr => tr.children[1].textContent), expected);
}

test("運用版通信：回答0件で84セルが薄赤の未提出。絞り込み・詳細・集計も一致", () => {
  const e = fixture(), v = screen(e, omitNull);
  for (let i = 0; i < 12; i++) for (let j = 0; j < 7; j++) checkHistoryCell(v, i, j, "未提出", "missing");
  const html = fs.readFileSync("apps-script/Headquarters.html", "utf8");
  assert.match(html, /\.missing[^{]*\{ background: #ffefed;/);
  assert.match(html, /\.submitted \{ background: #e6f5eb;/);
  checkHistoryTotals(v, ["0/12", "0", "0", "0"]);
  v.change("historyFilter", "missing");
  assert.equal(v.table()[1].children.length, 12);
  v.open();
  assert.match(v.el("historyBody").children[0].textContent, /回答はありません/);
});

test("運用版通信：一部提出・訂正・未登録・回答なしの営業日で日別合計と表示が一致", () => {
  const e = fixture();
  for (const [address, salesYen, visitors, sameDayCancellations, minute] of [
    [email,85000,18,2,0],["b@example.test",120000,25,1,1],["b@example.test",130000,28,0,2],["unknown@example.test",500,1,1,3]
  ]) e.submitForm({businessDate:date,salesYen,visitors,sameDayCancellations,notes:""}, address,
    new Date("2026-12-16T05:0" + minute + ":00+09:00"));
  assert.equal(week(e).alerts.filter(a => a.review).length, 1);
  e.context.runDailyReports_();
  assert.match(preview(e).report, /2／12店舗[\s\S]*215,000円[\s\S]*46人[\s\S]*2件/);
  for (const transfer of [omitNull, plain]) {
    const v = screen(e, transfer);
    checkHistoryTotals(v, ["2/12","215,000","46","2"]);
    checkHistoryCell(v, 0, 0, "85,000", "submitted");
    checkHistoryCell(v, 1, 0, "130,000 ↺", "submitted");
    for (let i = 2; i < 12; i++) checkHistoryCell(v, i, 0, "未提出", "missing");
    checkHistoryCell(v, 0, 1, "未提出", "missing");
    v.open(1);
    assert.equal(v.el("historyBody").children[0].children[0].textContent, "集計対象");
  }
});

test("運用版通信：0円提出と営業日要確認は採用。全件除外・再採用と未提出を区別", () => {
  const e = fixture();
  send(e, 0);
  send(e, 580, "2026-12-17T00:00:00+09:00", date, "b@example.test");
  let v = screen(e, omitNull);
  checkHistoryCell(v, 0, 0, "0", "submitted");
  checkHistoryCell(v, 1, 0, "⚠ 580", "flagged");
  checkHistoryTotals(v, ["2/12","580","20","1"]);
  v.open();
  v.act();
  assert.match(v.el("historyBody").children[2].textContent, /未提出扱い/);
  toggle(e);
  v = screen(e, omitNull);
  checkHistoryCell(v, 0, 0, "除外済み", "cancelled");
  checkHistoryCell(v, 2, 0, "未提出", "missing");
  checkHistoryTotals(v, ["1/12","580","20","1"]);
  toggle(e);
  v = screen(e, omitNull);
  checkHistoryCell(v, 0, 0, "0", "submitted");
  checkHistoryTotals(v, ["2/12","580","20","1"]);
});

test("運用版通信：全店提出と7日間の未提出絞り込み。全件除外は未提出扱い", () => {
  const e = fixture();
  stores.forEach((s,i) => {
    const address = "team" + i + "@example.test";
    e.accountsSheet().getRange(i+2,3).setValue(address);
    send(e,10000,undefined,date,address);
  });
  for (let i=9; i<=14; i++) {
    const day = "2026-12-" + String(i).padStart(2,"0");
    // 管理者確認（12/10 19時）後に前日分を送信する。
    send(e,0,"2026-12-"+(i+1)+"T20:00:00+09:00",day,"team0@example.test");
  }
  assert.ok(week(e).days.every(d => d.cells[0].count === 1));
  let v = screen(e, omitNull);
  checkHistoryTotals(v, ["12/12","120,000","240","12"]);
  for (let i=0;i<12;i++) checkHistoryCell(v,i,0,"10,000","submitted");
  v.change("historyFilter","missing");
  assert.equal(v.table()[1].children.length,11);
  toggle(e);
  v = screen(e, omitNull);
  v.change("historyFilter","missing");
  assert.equal(v.table()[1].children.length,12);
  checkHistoryCell(v,0,0,"除外済み","cancelled");
  checkHistoryTotals(v, ["11/12","110,000","220","11"]);
});

test("運用版通信：提出額欠損・不正な型・状態矛盾を未提出や0円として表示しない", () => {
  const e = fixture(); send(e,100);
  const v = screen(e, value => {
    if (!value.days) return plain(value);
    const cells = plain(value).days[0].cells, valid = cells[0];
    const broken = [null, undefined, {}, ...[null,undefined,"","0",-1,1.5].map(sales=>({...valid,sales})),
      {...valid,count:0}, {...cells[1],sales:0}];
    broken.push({...valid}); delete broken.at(-1).sales;
    return {...plain(value), days:[{...value.days[0],cells:broken}, ...value.days.slice(1)]};
  });
  for (const td of v.table()[1].children.map(row=>row.children[1])) {
    assert.equal(td.className,"invalid");
    assert.equal(td.textContent,"データ異常");
    assert.equal(td.children.length,0);
  }
});

test("両版の回答履歴だけに表示領域の高さを割り当て、操作欄と凡例を表の外に置く", () => {
  const css = fs.readFileSync("web/history.css", "utf8").replace(/\r\n/g, "\n");
  assert.match(css, /main:has\(> #historyPage:not\(\[hidden\]\)\) \{[^}]*min-height: 100dvh/);
  assert.match(css, /#historyPage \{[^}]*flex-direction: column;[^}]*flex: 1 0 auto;/);
  assert.match(css, /#historyScroll \{[^}]*flex: 1 0 auto;[^}]*overflow: auto;/);
  assert.doesNotMatch(css, /overflow(?:-y)?:\s*hidden|#historyScroll \{[^}]*max-height/);
  for (const dir of ["apps-script", "apps-script-maintenance"]) {
    const page = fs.readFileSync(dir + "/Headquarters.html", "utf8");
    assert.ok(page.includes("<style>\n" + css + "</style>"));
    const main = page.slice(page.indexOf("<main>"), page.indexOf("</main>"));
    assert.match(main, /id="historyTab"[\s\S]*id="historyPage"[^>]*hidden[\s\S]*id="period"[\s\S]*id="historyStore"[\s\S]*id="historyFilter"[\s\S]*class="history-key"[\s\S]*id="historyScroll"/);
    assert.match(main, /id="historyScroll"[^>]*tabindex="0"[^>]*>\s*<table id="historyTable"[^>]*><\/table>\s*<\/div>/);
  }
});

test("同じ表に日付、最終店舗、合計4行を描き、絞り込み後も全列を維持する", () => {
  const css = fs.readFileSync("web/history.css", "utf8");
  assert.match(css, /#historyTable thead th \{[^}]*position: sticky;[^}]*top: 0;[^}]*background:/);
  assert.match(css, /#historyTable tr > th:first-child \{[^}]*position: sticky;[^}]*left: 0;/);
  assert.match(css, /#historyTable tfoot \{[^}]*position: sticky;[^}]*bottom: 0;[^}]*background:/);
  const { table, change, el, ui } = screen(fixture());
  assert.equal(el("historyPage").hidden, false);
  assert.equal(table()[1].children.length, 12);
  assert.ok(stores[11].name.endsWith(table()[1].children[11].children[0].textContent));
  for (const id of ["", stores[11].id]) {
    change("historyStore", id);
    const [head, body, foot] = table();
    assert.equal(body.children.length, id ? 1 : 12);
    assert.deepEqual(foot.children.map(row => row.children[0].textContent),
      ["提出店舗数", "売上合計", "来店客数", "当日キャンセル"]);
    for (const group of [head, body, foot]) {
      for (const row of group.children) assert.equal(row.children.length, 8);
    }
  }
  ui.click("reportTab");
  assert.equal(el("historyPage").hidden, true);
});

// 生成済みの運用版 Code.gs と Headquarters.html を Node VM で接続する。
function noteAnswer(e, notes, minute = 0, amount = 1000, address = email) {
  e.submitForm({ businessDate:date, salesYen:amount, visitors:1, sameDayCancellations:0, notes },
    address, new Date(Date.parse("2026-12-16T06:00:00+09:00") + minute * 60000));
}
const noteCell = (v, i = 0, j = 0) => v.table()[1].children[i].children[j + 1];
function checkMark(v, expected, i = 0, j = 0) {
  const td = noteCell(v,i,j);
  assert.equal(Object.hasOwn(td.attributes,"data-has-note"), expected);
  assert.equal(td.listeners.has("pointerenter"), expected);
  assert.equal(v.cell(i,j).attributes["aria-label"].includes("連絡事項あり"), expected);
}
function hoverNote(v, i = 0, j = 0, rect = {left:100,top:120,bottom:154}) {
  const td = noteCell(v,i,j);
  td.getBoundingClientRect = () => rect;
  td.listeners.get("pointerenter")({pointerType:"mouse"});
  return v.el("historyNote");
}

test("連絡事項：空欄・空白・改行のみ、未提出、店舗未確定、全件除外は一覧に出さない", () => {
  const e = fixture();
  noteAnswer(e, "");
  noteAnswer(e, "　 \r\n\t \n", 1, 0, "b@example.test");
  noteAnswer(e, "未確定の本文", 2, 500, "unknown@example.test");
  let v = screen(e, omitNull);
  for (let i=0; i<12; i++) checkMark(v,false,i);
  assert.deepEqual(week(e).days[0].notes,{});
  assert.doesNotMatch(JSON.stringify(week(e)),/未確定の本文|@example/);
  noteAnswer(e, "除外した本文", 3);
  toggle(e); toggle(e,1);
  v = screen(e, omitNull);
  checkMark(v,false);
  checkHistoryCell(v,0,0,"除外済み","cancelled");
  assert.doesNotMatch(JSON.stringify(week(e)),/除外した本文/);
});

test("連絡事項：0円提出、訂正で追加・削除、同店別担当者の採用と日報本文に一致", () => {
  const e = fixture();
  for (const [n,notes] of ["", "  一行目\n二行目　", " \n ", "新しい連絡"].entries()) {
    noteAnswer(e,notes,n,0,n%2 ? "sub@example.test" : email);
    e.context.runDailyReports_();
    const selected = detail(e).records.find(r=>r.selected);
    const text = notes.trim();
    assert.equal(selected.notes.trim(),text);
    assert.deepEqual(week(e).days[0].notes,text ? {[id]:text} : {});
    const v = screen(e,omitNull);
    checkMark(v,!!text);
    assert.equal(v.cell().textContent,n ? "0 ↺" : "0");
    assert.ok(preview(e).report.endsWith(text ? stores[0].name+"："+text.replace("\n","\n  ") : "記入なし"));
    if (text) assert.equal(hoverNote(v).textContent,stores[0].name+"　営業日 "+date+"\n"+text);
    if (n >= 2) assert.doesNotMatch(JSON.stringify(week(e)),/一行目/);
  }
});

test("連絡事項：最新回答の除外で旧回答に戻り、再採用すると旧マークが消える", () => {
  const e = fixture();
  noteAnswer(e,"旧回答の連絡");
  noteAnswer(e,"",1,2000);
  e.context.runDailyReports_();
  const v = screen(e,omitNull);
  checkMark(v,false);
  v.open();
  for (const expected of [true,false]) {
    v.act();
    const index = v.ui.requests.length;
    v.ui.click("historySave");
    v.execute(); v.execute(v.ui.requests[index+1]); v.execute(); v.execute();
    checkMark(v,expected);
    assert.equal(detail(e).records.find(r=>r.selected).notes==="旧回答の連絡",expected);
    assert.equal(preview(e).report.includes("旧回答の連絡"),expected);
    assert.equal(v.cell().textContent, expected ? "1,000 ↺" : "2,000 ↺");
  }
});

test("連絡事項：営業日要確認と訂正履歴を同時に表示し、絞り込み後も店舗を取り違えない", () => {
  const e = fixture();
  noteAnswer(e,"別店舗");
  noteAnswer(e,"訂正前",0,1000,"b@example.test");
  noteAnswer(e,"再提出の連絡",1440,2000,"b@example.test");
  const v = screen(e,omitNull);
  v.change("historyFilter","warning");
  assert.equal(v.table()[1].children.length,1);
  checkMark(v,true);
  checkHistoryCell(v,0,0,"⚠ 2,000 ↺","flagged");
  assert.equal(hoverNote(v).textContent,stores[1].name+"　営業日 "+date+"\n再提出の連絡");
  v.change("historyFilter","");
  assert.equal(v.el("historyNote").hidden,true);
  assert.equal(hoverNote(v).textContent,stores[0].name+"　営業日 "+date+"\n別店舗");
});

test("連絡事項：長文・改行・特殊文字を文字列のまま表示し、端で上下左右を調整。追加通信なし", () => {
  const e = fixture(), notes = '<img src=x onerror="alert(1)"> & </script>\n' + "長い連絡".repeat(300);
  noteAnswer(e, notes);
  const v = screen(e), tip = v.el("historyNote"), calls = v.ui.requests.length;
  Object.assign(tip,{offsetWidth:400,offsetHeight:420,clientHeight:400,scrollHeight:1100});
  const td = noteCell(v);
  hoverNote(v,0,0,{left:940,top:680,bottom:714});
  assert.equal(tip.hidden,false);
  assert.equal(tip.textContent,stores[0].name+"　営業日 "+date+"\n"+notes);
  assert.equal(tip.children.length,0);
  assert.equal(tip.style.left,"616px");
  assert.equal(tip.style.top,"260px");
  assert.equal(tip.style.maxHeight,"672px");
  assert.equal(tip.style.pointerEvents,"auto");
  td.listeners.get("pointerleave")({relatedTarget:tip});
  assert.equal(tip.hidden,false);
  tip.listeners.get("pointerleave")();
  assert.equal(tip.hidden,true);
  hoverNote(v,0,0,{left:-15,top:16,bottom:50});
  assert.equal(tip.style.left,"8px"); assert.equal(tip.style.top,"50px");
  td.listeners.get("pointerleave")({relatedTarget:null});
  assert.equal(tip.hidden,true);
  for (const close of [v.el("historyScroll").listeners.get("scroll"), v.ui.windowListeners.get("scroll"),
    v.ui.windowListeners.get("resize"), () => v.ui.windowListeners.get("keydown")({key:"Escape"})]) {
    hoverNote(v); close();
    assert.equal(tip.hidden,true); assert.equal(tip.textContent,"");
  }
  assert.equal(v.ui.requests.length,calls);
  hoverNote(v); v.open();
  assert.equal(tip.hidden,true);
  assert.equal(v.ui.requests.length,calls+1);
  assert.equal(v.el("historyDialog").open,true);
});

test("連絡事項：タッチでは吹き出しを開かず1回の操作で既存詳細に全文を表示", () => {
  const e=fixture(); noteAnswer(e,"一行目\n二行目");
  const v=screen(e,omitNull), calls=v.ui.requests.length;
  noteCell(v).listeners.get("pointerenter")({pointerType:"touch"});
  assert.notEqual(v.el("historyNote").hidden,false);
  assert.equal(v.ui.requests.length,calls);
  v.open();
  assert.equal(v.ui.requests.length,calls+1);
  assert.ok(v.el("historyBody").children[0].children.some(n=>n.textContent==="連絡事項　一行目\n二行目"));
});

test("連絡事項：通信での項目省略・null・不正な値で誤表示しない", () => {
  const e=fixture(); noteAnswer(e,"本文");
  for (const notes of [undefined,null,{}, {[id]:null}, {[id]:" \n　"}, {[id]:{}}]) {
    const v=screen(e, value=>{
      if (!value.days) return plain(value);
      value.days[0].notes=notes;
      return omitNull(value);
    });
    checkMark(v,false);
    checkHistoryCell(v,0,0,"1,000","submitted");
    checkHistoryCell(v,1,0,"未提出","missing");
  }
});

test("連絡事項：両生成物で同じ三角形をセルと凡例に重ね、吹き出しを表外に置く", () => {
  for (const dir of ["apps-script","apps-script-maintenance"]) {
    const page = fs.readFileSync(dir+"/Headquarters.html","utf8");
    assert.match(page,/<span data-has-note>連絡事項あり<\/span>/);
    assert.match(page,/<\/table>\s*<\/div>\s*<div id="historyNote" role="tooltip" hidden>/);
    const marker=page.match(/\[data-has-note\]::after\s*{([^}]+)}/)[1];
    assert.match(marker,/position: absolute;[\s\S]*top: 0;[\s\S]*right: 0;/);
    assert.match(marker,/border-top: 9px solid #ce2525;[\s\S]*border-left: 9px solid transparent;/);
    assert.match(marker,/pointer-events: none/);
    assert.match(page,/#historyNote\s*{[^}]*position: fixed;[^}]*overflow: auto;[^}]*white-space: pre-wrap;[^}]*overflow-wrap: anywhere;/);
  }
});

test("連絡事項：確認用12店舗×7日を採用回答と照合し、右下の店舗まで表示する", () => {
  const e = require("../scripts/local-preview").demo(Date.parse("2026-12-17T12:00:00+09:00"));
  const v = screen(e,omitNull), w = week(e);
  for (const [j,day] of w.days.entries()) {
    for (const [i,s] of stores.entries()) {
      const selected = detail(e,s.id,day.date).records.find(r=>r.selected);
      const text = selected?.notes.trim() || "";
      assert.equal(day.notes[s.id] ?? "",text);
      checkMark(v,!!text,i,j);
      if (text) assert.equal(hoverNote(v,i,j).textContent,s.name+"　営業日 "+day.date+"\n"+text);
    }
  }
  assert.deepEqual(Object.keys(w.days[0].notes),[stores[0].id,stores[1].id,stores[3].id,stores[5].id]);
  checkMark(v,true,11,6);
  assert.equal(v.ui.requests.length,2);
});

// ブラウザを起動せず、生成済みHTML内のイベント処理に座標とイベント順を渡す。
function historyPointer(view, pointerType = "mouse") {
  const dialog = view.el("historyDialog");
  dialog.getBoundingClientRect = () => ({left:100,top:80,right:500,bottom:420});
  return (type, options = {}) => {
    const event = {
      type, pointerType, pointerId:1, isPrimary:true, button:0, target:dialog,
      clientX:40, clientY:150, defaultPrevented:false, stopped:false,
      preventDefault() { this.defaultPrevented = true; },
      stopPropagation() { this.stopped = true; },
      ...options
    };
    dialog.listeners.get(type)(event);
    return event;
  };
}
function clickBackground(emit) {
  emit("pointerdown");
  emit("pointerup");
  return emit("click");
}

test("回答詳細：背景クリックだけを消費し、期間・絞り込み・縦横スクロールと連絡事項を維持", () => {
  const e = fixture(); pair(e);
  const v = screen(e), emit = historyPointer(v);
  v.change("historyEnd","2026-12-16"); v.execute();
  v.change("historyStore",id); v.change("historyFilter","missing");
  const scroll = v.el("historyScroll"), cell = v.cell(0,1);
  scroll.scrollTop = 72; scroll.scrollLeft = 92;
  const rows = v.table()[1];
  checkMark(v,true,0,1);
  const tip = hoverNote(v,0,1);
  v.open(0,1);
  assert.equal(tip.hidden,true);
  const calls = v.ui.requests.length;
  emit("pointerdown"); emit("pointerup");
  assert.equal(v.el("historyDialog").open,true);
  const click = emit("click");
  assert.ok(click.defaultPrevented && click.stopped);
  assert.equal(v.el("historyDialog").open,false);
  assert.equal(v.ui.requests.length,calls);
  assert.equal(v.table()[1],rows);
  assert.equal(v.cell(0,1),cell);
  assert.deepEqual([scroll.scrollTop,scroll.scrollLeft],[72,92]);
  assert.deepEqual(["historyEnd","historyStore","historyFilter"].map(k=>v.el(k).value),
    ["2026-12-16",id,"missing"]);
  checkMark(v,true,0,1);
  assert.match(hoverNote(v,0,1).textContent,/連絡12000/);
  assert.equal(v.ui.requests.length,calls);
});

test("回答詳細：内部余白・本文選択・内部から外へのドラッグ・右クリックでは閉じない", () => {
  const e = fixture(); send(e);
  const v = screen(e), emit = historyPointer(v);
  v.open();
  const calls = v.ui.requests.length;
  for (const start of [{clientX:102}, {clientX:100,clientY:80},
    {target:v.el("historyBody"),clientX:230}, {button:2}, {isPrimary:false}]) {
    emit("pointerdown",start); emit("pointerup",start);
    assert.equal(emit("click",start).defaultPrevented,false);
    emit("pointerdown",start); emit("pointermove"); emit("pointerup"); emit("click");
    assert.equal(v.el("historyDialog").open,true);
  }
  // 境界からわずかにドラッグした場合も開始位置と終了位置の両方が必要。
  for (const [from,to] of [[102,98],[98,102]]) {
    emit("pointerdown",{clientX:from}); emit("pointerup",{clientX:to}); emit("click",{clientX:98});
    assert.equal(v.el("historyDialog").open,true);
  }
  assert.equal(v.ui.requests.length,calls);
  v.ui.click("historyClose");
  assert.equal(v.el("historyDialog").open,false);
});

test("回答詳細：タップは閉じ、スワイプ・スクロール・中断・複数指の操作は閉じない", () => {
  const v = screen(fixture()), emit = historyPointer(v,"touch");
  v.open();
  for (const action of ["pointermove","scroll","pointercancel"]) {
    emit("pointerdown"); emit(action,{clientY:300}); emit("pointerup"); emit("click");
    assert.equal(v.el("historyDialog").open,true);
  }
  for (const end of [{clientY:300},{pointerId:2}]) {
    emit("pointerdown"); emit("pointerup",end); emit("click");
    assert.equal(v.el("historyDialog").open,true);
  }
  emit("pointerdown"); emit("pointerup",{clientY:153});
  assert.equal(emit("click",{clientY:153}).stopped,true);
  assert.equal(v.el("historyDialog").open,false);
});

test("回答詳細：除外・再採用の確認中と保存中は背景で閉じず、保存は明示操作の1回だけ", () => {
  const e = fixture(); send(e);
  const v = screen(e), emit = historyPointer(v);
  v.open();
  for (const action of ["集計から除外","集計に戻す"]) {
    v.act();
    const index = v.ui.requests.length;
    clickBackground(emit);
    assert.equal(v.el("historySave").textContent,action);
    assert.equal(v.el("historyDialog").open,true);
    assert.equal(v.ui.requests.length,index);
    v.ui.click("historySave");
    clickBackground(emit); v.ui.click("historyClose");
    assert.equal(v.el("historyDialog").open,true);
    assert.equal(v.ui.requests.length,index+1);
    assert.equal(v.last().kind,"cancel");
    v.execute(); v.execute(v.ui.requests[index+1]); v.execute(); v.execute();
    checkMark(v,action==="集計に戻す");
  }
  assert.equal(v.ui.requests.filter(r=>r.kind==="cancel").length,2);
  clickBackground(emit);
  assert.equal(v.el("historyDialog").open,false);
});

test("回答詳細：取得中と全期間の要確認は対象外。開閉の繰り返しでもリスナーと通信が増えない", () => {
  const e = fixture(); send(e);
  const v = screen(e), emit = historyPointer(v);
  const initial = v.ui.requests.length;
  for (let i=0;i<4;i++) {
    v.press(v.cell());
    clickBackground(emit);
    assert.equal(v.el("historyDialog").open,true);
    v.execute();
    if (i%2) v.ui.click("historyClose"); else clickBackground(emit);
    assert.equal(v.el("historyDialog").open,false);
  }
  assert.equal(v.ui.requests.length,initial+4);
  v.ui.click("showAlerts"); clickBackground(emit);
  assert.equal(v.el("historyDialog").open,true);
  v.ui.click("historyClose");
  for (const name of ["pointerdown","pointermove","pointerup","pointercancel","scroll","click"]) {
    assert.equal(v.ui.registrations.get("historyDialog:"+name),1);
    assert.equal(v.ui.registrations.has("accountDialog:"+name),false);
  }
  assert.equal(v.ui.registrations.get("historyClose:click"),1);
});
