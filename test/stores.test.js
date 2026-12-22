"use strict";
const test=require("node:test");
const assert=require("node:assert/strict");
const {createFakeGoogle}=require("./helpers/fake-google");
const {fixture}=require("./helpers/delivery");
const {browser}=require("./helpers/web-browser");
const demo=require("../config/stores.json");
const day="2026-12-21", start="2026-12-01", stamp="2026-11-30T14:00:00Z";
function fresh(){
  const e=createFakeGoogle();
  e.setupReady(false);
  e.context.setupDailyReports();
  e.state.now=Date.parse("2026-12-22T08:00:00+09:00");
  return e;
}
const view=c=>c.getStoreAccounts(true);
const change=(c,action,id,name,date,version=view(c).version)=>c.saveStoreChange({action,id,name,date,version});
function save(c,action,id,name,date) {
  const result=change(c,action,id,name,date);
  assert.equal(result.saved,true,result.message);
  return result.id;
}
const register=(c,name,date=start)=>save(c,"add","",name,date);
function link(c,id,email="branch@example.test"){
  const store=c.getStoreAccounts().find(s=>s.id===id);
  return c.saveStoreAccount({storeId:id,email,action:"add",previousEmail:"",snapshot:store.snapshot}).saved;
}
function submit(e,businessDate=day,salesYen=123){
  e.submitForm({businessDate,salesYen,visitors:2,sameDayCancellations:0,notes:"確認事項"},"branch@example.test",new Date(++e.state.now));
}
const csv=(c,format,start=day,end=start,storeId="")=>c.exportHistoryCsv({format,start,end,storeId});
const lines=file=>file.csv ? file.csv.trim().split("\r\n").slice(1) : [];
const sampleRows=n=>Array.from({length:n},(_,i)=>["branch-"+i,"支店"+i,"add",start,stamp]);
for(const n of [0,1,3,5,11,12,13,20,50,100]) test("運用時の店舗数 "+n+" 件で画面、朝の日報、提出判定、履歴、CSV全形式を照合",()=>{
  const e=fresh(),c=e.context;
  if(n>1) c.salonWithLock_(()=>c.salonWriteChanges_(c.salonMaster_(),sampleRows(n-1)));
  if(n){
    const id=register(c,"最終支店");
    assert.equal(link(c,id),true);
    submit(e);
  }
  const ui=browser(), el=id=>ui.elements.get(id);
  ui.click("accountTab");
  ui.requests.at(-1).success(structuredClone(view(c)));
  assert.equal(el("storeList").children.length,n);
  assert.ok(el("storeCount").textContent.includes("有効 "+n+"店舗"));
  const count=n ? 1 : 0;
  c.runDailyReports_();
  const p=c.getHeadquartersPreview();
  if(n) {
    assert.ok(p.report.includes("提出店舗数：1／"+n+"店舗"));
    assert.match(p.report,/123円/);
    if(n>1) assert.ok(p.report.includes("支店"+(n-2)));
  } else {
    assert.equal(p.canCopy,false);
    assert.match(p.message,/店舗管理/);
    assert.match(c.previewReport(day),/0／0店舗[\s\S]*集計対象店舗なし/);
  }
  const d=c.getResponseHistory({end:day}).days[0];
  assert.equal(d.total,n);
  assert.equal(d.submitted,count);
  assert.equal(d.cells.filter(x=>x.state==="missing").length,n-count);
  assert.equal(d.totals.salesYen,count*123);
  for (const format of ["店舗別明細","月別集計","連絡事項一覧"]) {
    const result=csv(c,format);
    assert.equal(lines(result).length,format==="連絡事項一覧"?count:n);
    if(!n) assert.ok(result.message);
    else assert.ok(result.csv.includes("最終支店"));
  }
  assert.deepEqual(lines(csv(c,"日別集計"))[0].split(",").slice(0,5),[day,n,count,n-count,count*123].map(String));
  assert.equal(e.state.apiCalls.length,0);
});
test("月中の追加・停止・改名と年越しの再開で各日と訂正先を判定",()=>{
  const e=fresh(),c=e.context;
  const a=register(c,"一号店"),b=register(c,"二号店");
  register(c,"三号店");
  register(c,"四号店","2026-12-10");
  assert.ok(link(c,a));
  assert.equal(link(c,b),false);
  submit(e,"2026-12-14",0);
  assert.equal(change(c,"stop",a,"一号店","2026-12-14").saved,false);
  save(c,"stop",a,"一号店","2026-12-15");
  submit(e,"2026-12-15");
  assert.equal(e.savedSheet().getDataRange().getValues().at(-1)[5],"要確認");
  save(c,"rename",b,"新二号店","2026-12-20");
  save(c,"rename",b,"東支店","2026-12-31");
  save(c,"resume",a,"一号店","2026-12-31");
  save(c,"stop",a,"一号店","2027-01-01");
  save(c,"resume",a,"一号店","2027-01-03");
  for(const [date,n] of [["2026-11-30",0],[start,3],["2026-12-09",3],["2026-12-10",4],["2026-12-14",4],["2026-12-15",3],[day,3],["2026-12-31",4],["2027-01-02",3],["2027-01-03",4]]){
    assert.equal(c.getResponseHistory({end:date}).days[0].total,n);
    assert.ok(c.previewReport(date).includes("／"+n+"店舗"));
  }
  const history=c.getResponseHistory({end:"2026-12-20"});
  assert.equal(history.days[0].cells[0].state,"outside");
  assert.equal(history.days[6].cells[0].sales,0);
  assert.equal(history.days[6].cells[1].name,"二号店");
  assert.equal(history.stores[1].name,"新二号店");
  assert.doesNotMatch(c.previewReport("2026-12-19"),/新二号店|東支店/);
  assert.match(c.previewReport(day),/新二号店/);
  assert.equal(lines(csv(c,"店舗別明細",start,day)).length,9*3+5*4+7*3);
  assert.equal(lines(csv(c,"月別集計",start,"2027-01-02")).length,7);
  const detail=c.getResponseHistory({storeId:a,date:"2026-12-14"});
  const req={storeId:a,date:detail.date,id:detail.records[0].id,snapshot:detail.snapshot,to:day,reason:"営業日再確認",undo:false};
  assert.throws(()=>c.previewBusinessDateChange(req));
  req.to="2026-12-09";
  const plan=c.previewBusinessDateChange(req);
  assert.equal(c.saveBusinessDateChange({...req,choice:"",confirmation:plan.confirmation}).saved,true);
  assert.equal(c.getResponseHistory({end:req.to}).days[0].submitted,1);
});
test("不正入力、重複、期間矛盾、版の競合と通信失敗後の再操作",()=>{
  const c=fresh().context,version=view(c).version;
  const id=register(c,"ABC 1");
  for(const name of [""," "," 店舗","ABC１","abc1","=SUM(1)","＋式","-1","@式","店\n舗","<script>","\u200b=1"]){
    assert.equal(change(c,"add","",name,day).saved,false);
  }
  for(const date of ["2026-02-29","2026-11-31","","0000-12-01","12/01"]) assert.equal(change(c,"add","","不正",date).saved,false);
  assert.equal(change(c,"add","","別店舗",day,version).saved,false);
  assert.equal(change(c,"add","","ABC 1",start,version).saved,false);
  assert.equal(change(c,"resume",id,"ABC 1",day).saved,false);
  assert.equal(change(c,"stop",id,"ABC 1",start).saved,false);
  assert.equal(change(c,"rename",id,"新店舗","2026-11-30").saved,false);
  assert.equal(view(c).stores.length,1);
});
test("店舗管理の確認、二重クリック、応答喪失後の一覧更新と停止絞り込み",()=>{
  const c=fresh().context,ui=browser(),el=id=>ui.elements.get(id),last=()=>ui.requests.at(-1);
  const refresh=()=>last().success(structuredClone(view(c)));
  ui.click("accountTab");refresh();ui.click("storeNew");
  el("masterName").value="=1";ui.click("masterConfirm");
  assert.equal(el("masterSave").hidden,true);
  el("masterName").value="北支店";el("masterDate").value=start;ui.click("masterConfirm");
  assert.match(el("masterDiff").textContent,/未登録[\s\S]*北支店/);
  ui.click("masterSave");const req=last();ui.click("masterSave");
  assert.equal(last(),req);assert.equal(req.kind,"master");
  assert.ok(c.saveStoreChange(req.request).saved);
  req.failure();ui.click("masterSave");assert.equal(last(),req);
  ui.click("masterRefresh");refresh();
  assert.equal(el("storeList").children.length,1);
  el("storeList").children[0].children[3].children[2].listeners.get("click")();
  ui.click("masterConfirm");ui.click("masterSave");last().success(c.saveStoreChange(last().request));refresh();
  for(const status of ["有効","停止"]){
    el("storeFilter").value=status;el("storeFilter").listeners.get("change")();
    assert.equal(el("storeList").children.length,Number(status==="停止"));
  }
});
test("店舗変更で送らず古い確認を拒否。過去の送信済み本文は保存し変更日は手動訂正",()=>{
  const f=fixture();f.recalc();
  const req=f.request();assert.equal(f.send().status,"送信済み");
  const before=f.rows()[0],calls=f.calls.length;
  save(f.c,"title","","飲食事業部","2026-12-11");
  assert.equal(f.calls.length,calls);
  f.send(req);assert.equal(f.calls.length,calls);
  f.recalc();assert.equal(f.read().chatwork.canSend,false);
  register(f.c,"追加店","2026-12-10");
  f.recalc();assert.equal(f.read().chatwork.correction,true);
  assert.equal(f.calls.length,calls);
  assert.equal(f.send().status,"送信済み");
  assert.deepEqual(f.rows()[0],before);
  f.recalc("2026-12-11");assert.match(f.read().report,/^飲食事業部 日報集計/);
});
test("破損・消失時には代替店舗での集計も送信もしない",()=>{
  for(const lost of [true,false]){
    const f=fixture();f.recalc();const req=f.request();
    if(lost) f.props.deleteProperty("salon.storeMaster");
    else f.ss.getSheetByName("店舗マスター").getRange("B2").setValue("破損");
    assert.throws(()=>view(f.c));assert.throws(()=>f.c.getResponseHistory({end:day}));
    assert.throws(()=>f.read());
    assert.notEqual(f.c.sendChatworkReport(req).status,"送信済み");
    assert.equal(f.calls.length,0);
  }
});


function legacy() {
  const initial=createFakeGoogle();
  // 移行元は旧既定名で実際に送信した記録を持つ。
  initial.context.SalonDemo.label="サロン12店舗";
  initial.setupReady();
  initial.properties.setProperty("salon.chatworkTestStatus","sent");
  initial.context.setupDailyReports();
  const f=fixture(initial.exportPersistentState());
  assert.equal(link(f.c,demo[0].id),true);
  submit(f.e,"2026-12-09");
  submit(f.e,"2026-12-10");
  const storeId=demo[0].id, date="2026-12-09";
  const detail=f.c.getResponseHistory({storeId,date});
  const move={storeId,date,id:detail.records[0].id,snapshot:detail.snapshot,to:"2026-12-08",reason:"営業日違い",undo:false};
  const plan=f.c.previewBusinessDateChange(move);
  assert.ok(f.c.saveBusinessDateChange({...move,choice:"",confirmation:plan.confirmation}).saved);
  const moved=f.c.getResponseHistory({storeId,date:move.to});
  assert.ok(f.c.setResponseCancellation({storeId,date:move.to,id:move.id,snapshot:moved.snapshot,cancel:true}).saved);
  f.recalc();assert.equal(f.send().status,"送信済み");
  const pairs=demo.map(s=>JSON.stringify(s.id)+","+JSON.stringify(s.name)).join(";");
  f.e.accountsSheet().getRange("B2").setFormula('=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{'+pairs+'},2,FALSE),"未登録の店舗ID")))');
  const state=f.e.exportPersistentState();
  state.spreadsheets[0].sheets=state.spreadsheets[0].sheets.filter(s=>s.name!=="店舗マスター");
  state.properties=state.properties.filter(([k])=>!["salon.previewMaster","salon.storeMaster"].includes(k));
  return createFakeGoogle({persisted:state});
}
for(const interrupted of [false,true]) test("移行の原本保持・再実行・送信済み判定　中断="+interrupted,()=>{
  const e=legacy(),c=e.context, before=e.exportPersistentState();
  e.state.now=Date.parse("2026-12-11T12:00:00+09:00");
  assert.throws(()=>view(c));
  if(interrupted){
    const account=e.accountsSheet(),get=account.getRange.bind(account);
    account.getRange=(...args)=>{
      const r=get(...args);
      if(args[0]==="B2") r.setFormula=()=>{throw Error("中断");};
      return r;
    };
    assert.throws(()=>c.migrateStoreMaster(),/中断/);
    assert.throws(()=>view(c));
    account.getRange=get;
  }
  assert.equal(c.migrateStoreMaster(),"移行完了");
  const after=e.exportPersistentState();
  assert.equal(c.migrateStoreMaster(),"移行済み");
  assert.deepEqual(e.exportPersistentState(),after);
  const compare=structuredClone(after);
  compare.properties=compare.properties.filter(([key])=>key!=="salon.storeMaster");
  const book=compare.spreadsheets[0];
  assert.equal(book.sheets.pop().name,"店舗マスター");
  book.sheets.find(s=>s.name==="店舗アカウント").formulas=before.spreadsheets[0].sheets.find(s=>s.name==="店舗アカウント").formulas;
  assert.deepEqual(compare,before);
  assert.deepEqual(structuredClone(view(c).stores).map(({id,name})=>({id,name})),demo);
  assert.match(c.previewReport("2026-12-11"),/^サロン 日報集計/);
  const f=fixture(after);
  assert.match(f.read().report,/^サロン12店舗 日報集計/);
  assert.equal(f.read().chatwork.canSend,false);
  f.recalc();
  assert.match(f.read().chatwork.status,/送信済み/);
  assert.equal(f.read().chatwork.canSend,false);
  assert.equal(f.calls.length,0);
});
test("空構成・提出なしは自動見送り、再起動後も改名・ID・アカウントを維持して朝に一度だけ送信",()=>{
  const e=fresh(),c=e.context;
  const empty=fixture(e.exportPersistentState());
  empty.props.setProperty("salon.chatworkAuto","ON");
  empty.c.runDailyReports_();
  assert.equal(empty.calls.length,0);
  const id=register(c,"西 店舗");
  assert.ok(link(c,id));
  save(c,"rename",id,"別 館","2026-12-10");
  const f=fixture(e.exportPersistentState());
  f.props.setProperty("salon.chatworkAuto","ON");
  f.c.runDailyReports_();
  assert.equal(f.calls.length,0);
  submit(f.e,"2026-12-09");
  submit(f.e,"2026-12-10",0);
  const rows=f.e.savedSheet().getDataRange().getValues();
  assert.deepEqual([rows[1][3],rows[1][4],rows[2][3],rows[2][4]],[id,"西 店舗",id,"別 館"]);
  f.c.runDailyReports_();f.c.runDailyReports_();
  assert.equal(f.sent.length,1);
  assert.match(f.sent[0],/1／1店舗[\s\S]*別 館/);
});
test("CLIは空構成と100番目の店舗、営業日時点の店名・対象を検査",t=>{
  const fs=require("node:fs"),path=require("node:path");
  const dir=fs.mkdtempSync(path.join(require("node:os").tmpdir(),"stores-"));
  const data=path.join(dir,"input.jsonl"),master=path.join(dir,"master.json");
  t.after(()=>{fs.unlinkSync(data);fs.unlinkSync(master);fs.rmdirSync(dir);});
  const run=(command,input="")=>require("node:child_process").spawnSync(process.execPath,
    ["src/cli.js",command,"--master",master,"--data",data,...(command==="report"?["--date",day]:[])],{encoding:"utf8",input});
  fs.writeFileSync(data,"");fs.writeFileSync(master,"[]");
  assert.match(run("report").stdout,/0／0店舗/);
  assert.notEqual(run("submit").status,0);
  fs.writeFileSync(master,JSON.stringify([...sampleRows(100),["branch-99","翌年の店名","rename","2027-01-01",stamp]]));
  const r=run("submit","101\n100\n2026-11-30\n"+day+"\n123\n1\n0\n自由記載\n");
  assert.equal(r.status,0,r.stderr);
  assert.match(r.stdout,/集計対象外[\s\S]*店舗：支店99/);
  assert.equal(JSON.parse(fs.readFileSync(data,"utf8")).storeId,"branch-99");
  assert.match(run("report").stdout,/1／100店舗[\s\S]*123円/);
});


test("ローカル空構成で1店から登録。対象期間前はコピー可能な0店の日報でも送信不可",()=>{
  const {emptyDemo}=require("../scripts/local-preview");
  const e=emptyDemo(Date.parse(day+"T05:00:00Z")),c=e.context;
  const initial=c.getHeadquartersPreview();
  assert.match(initial.message,/最初の店舗/);
  assert.equal(view(c).stores.length,0);
  const id=register(c,"開業予定",day);
  assert.ok(link(c,id));
  const p=c.recalculateHeadquartersReport({businessDate:initial.yesterday,snapshot:c.getHeadquartersPreview().snapshot});
  assert.match(p.report,/0／0店舗/);
  assert.equal(p.chatwork.canSend,false);
  assert.equal(c.getResponseHistory({end:p.businessDate}).days[0].cells[0].state,"outside");
  assert.equal(e.state.apiCalls.length,0);
});
test("改名前後の訂正比較、期限外の拒否、訂正取消と除外後の停止保護",()=>{
  const e=fresh(),c=e.context,storeId=register(c,"旧店");
  assert.ok(link(c,storeId));
  submit(e,"2026-12-09");
  register(c,"増設","2026-12-10");
  save(c,"rename",storeId,"新店","2026-12-10");
  function move(date,to,undo) {
    const d=c.getResponseHistory({date,storeId});
    const request={date,to,storeId,id:d.records[0].id,reason:"営業日訂正",snapshot:d.snapshot,undo};
    const plan=c.previewBusinessDateChange(request);
    const result=c.saveBusinessDateChange({...request,choice:"",confirmation:plan.confirmation});
    assert.ok(result.saved);
    return structuredClone(result.days).map(x=>[x.storeName,x.total,x.submitted]);
  }
  const before="2026-12-09";
  assert.throws(()=>move(before,"2026-11-30",false));
  assert.deepEqual(move(before,day,false),[["旧店",1,0],["新店",2,1]]);
  assert.deepEqual(move(day,before,true),[["新店",2,0],["旧店",1,1]]);
  const d=c.getResponseHistory({date:before,storeId});
  assert.ok(c.setResponseCancellation({date:before,storeId,id:d.records[0].id,snapshot:d.snapshot,cancel:true}).saved);
  assert.equal(change(c,"stop",storeId,"新店",day).saved,false);
});
test("一覧の版が変わった場合はアカウントの上書きと古い日報の初回送信を拒否",()=>{
  const f=fixture();
  f.recalc();
  const request=f.request(),s=view(f.c).stores[0];
  save(f.c,"rename",s.id,"新しい名称",start);
  assert.equal(f.c.saveStoreAccount({storeId:s.id,email:"add@example.test",action:"add",previousEmail:"",snapshot:s.snapshot}).saved,false);
  assert.equal(f.send(request).status,"再確認が必要");
  assert.equal(f.calls.length,0);
  assert.equal(f.rows().length,0);
});
test("店舗履歴の入力検査を画面とサーバーで共有し、同日改名、予約と繰り返し停止の状態を表示",()=>{
  const e=fresh(),c=e.context,id=register(c,"支店");
  save(c,"rename",id,"営業部",start);
  save(c,"rename",id,"代理店","2027-01-01");
  const ui=browser(), el=id=>ui.elements.get(id);
  ui.click("accountTab");ui.requests.at(-1).success(structuredClone(view(c)));
  assert.equal(el("storeList").children[0].children[0].textContent,"営業部");
  ui.click("storeNew");
  for(const [name,date] of [["代理店",day],["=sum",day],[" ",day],["支店",day],["別店","2026-02-29"]]){
    el("masterName").value=name;el("masterDate").value=date;ui.click("masterConfirm");
    assert.equal(el("masterSave").hidden,true);
    assert.ok(el("masterError").textContent);
    assert.equal(change(c,"add","",name,date).saved,false);
  }
  ui.click("masterCancel");ui.click("titleEdit");
  el("masterName").value="株式会社 店舗";ui.click("masterConfirm");ui.click("masterSave");
  const call=ui.requests.at(-1);
  call.success(c.saveStoreChange(call.request));
  ui.requests.at(-1).success(structuredClone(view(c)));
  assert.match(el("brand").textContent,/株式会社 店舗/);
});

