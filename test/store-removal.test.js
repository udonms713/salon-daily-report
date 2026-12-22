"use strict";
const test=require("node:test");
const assert=require("node:assert/strict");
const {createFakeGoogle}=require("./helpers/fake-google");
const {fixture}=require("./helpers/delivery");
const {browser}=require("./helpers/web-browser");
const day="2026-12-10",before="2026-12-01",later="2026-12-15",email="clerk@example.test";
function setup(sample=false,old=false) {
  const e=createFakeGoogle();
  if(old) e.context.SalonDemo.label="サロン12店舗";
  e.setupReady(sample);
  e.context.setupDailyReports();
  // 旧版から持ち越すのは永続データだけ。移行関数は新版の設定で読み込む。
  return old ? createFakeGoogle({persisted:e.exportPersistentState()}) : e;
}
const view=c=>c.getStoreAccounts(true);
const store=(c,id)=>view(c).stores.find(s=>s.id===id);
function save(c,action,id,name,date){
  const r=c.saveStoreChange({action,id,name,date,version:view(c).version});
  assert.equal(r.saved,true,r.message);
  return r.id;
}
const add=(c,name="西店",date=before)=>save(c,"add","",name,date);
function account(c,storeId,addr=email,remove=false) {
  const s=store(c,storeId);
  const result=c.saveStoreAccount({storeId,snapshot:s.snapshot,action:remove?"remove":"add",
    email:remove?"":addr,previousEmail:remove?addr:""});
  assert.equal(result.saved,true,result.message);
}
function submit(e,date=day,salesYen=0) {
  e.submitForm({businessDate:date,salesYen,visitors:1,sameDayCancellations:0,notes:"報告"},email,new Date(++e.state.now));
}
function prepare(c,id) {
  return {action:"prepareDelete",id,version:view(c).version,snapshot:store(c,id).snapshot};
}
function confirmed(c,id) {
  const request=prepare(c,id);
  const result=c.saveStoreChange(request);
  assert.ok(result.confirmation,result.message);
  return {...request,action:"delete",confirmation:result.confirmation};
}
function remove(c,id){
  const result=c.saveStoreChange(confirmed(c,id));
  assert.equal(result.saved,true,result.message);
}
function blocked(c,id) {
  assert.match(store(c,id).deleteReason,/履歴/);
  const req=prepare(c,id);
  assert.equal(c.saveStoreChange(req).saved,false);
  assert.equal(c.saveStoreChange({...req,action:"delete",confirmation:"0".repeat(64)}).saved,false);
  assert.ok(store(c,id));
}
function restart(e){
  return createFakeGoogle({persisted:e.exportPersistentState(),maintenance:false});
}
const csv=(c,format)=>c.exportHistoryCsv({format,start:day,end:day,storeId:""});
function screen(c) {
  const ui=browser(),el=id=>ui.elements.get(id),last=()=>ui.requests.at(-1);
  const sync=()=>{
    const r=last();
    r.success(structuredClone(r.kind==="list"?view(c):c.saveStoreChange(r.request)));
  };
  const filter=value=>{el("storeFilter").value=value;el("storeFilter").listeners.get("change")();};
  const list=()=>el("storeList").children;
  const button=(text,i=0)=>list()[i].children[3].children.find(n=>n.textContent===text);
  const press=text=>button(text).listeners.get("click")();
  ui.click("accountTab");sync();
  return {ui,el,last,sync,filter,list,button,press};
}

test("その場で最後の店を削除、再起動後も0件。IDの乱数部が衝突しても別IDで再登録",()=>{
  const e=setup(),c=e.context;
  c.Utilities.getUuid=()=>"fixed-id";
  const id=add(c,"西店",day);
  remove(c,id);
  assert.equal(view(c).rows.length,0);
  assert.match(c.getHeadquartersPreview().message,/最初の店舗/);
  const next=restart(e).context;
  next.Utilities.getUuid=()=>"fixed-id";
  assert.equal(view(next).stores.length,0);
  assert.notEqual(add(next,"西店",day),id);
});
for (const status of ["有効","停止","開始前"]) test(status+"店の全イベントと複数アカウントのみ解除。旧名と同じメールを再利用",()=>{
  const e=setup(),c=e.context,id=add(c,"元店舗",status==="開始前"?later:before);
  const other=add(c,"他店舗");
  account(c,id);account(c,other,"other@example.test");account(c,id,"sub@example.test");
  save(c,"rename",id,"新店舗",status==="開始前"?later:"2026-12-02");
  if(status==="停止"){
    save(c,"stop",id,"新店舗","2026-12-03");
    save(c,"resume",id,"新店舗","2026-12-04");
    save(c,"stop",id,"新店舗","2026-12-05");
  }
  const first=view(c), old=e.exportPersistentState(), formula=e.accountsSheet().getRange("B2").getFormula();
  const plan=c.saveStoreChange(prepare(c,id));
  assert.deepEqual([...plan.emails],[email,"sub@example.test"]);
  assert.equal(plan.affectsPast,status!=="開始前");
  assert.equal(store(c,id).status,status);
  remove(c,id);
  const latest=restart(e).context,after=view(latest);
  assert.deepEqual(structuredClone(after.rows),structuredClone(first.rows.filter(r=>r[0]!==id)));
  assert.deepEqual([...store(latest,other).emails],["other@example.test"]);
  assert.equal(e.accountsSheet().getRange("B2").getFormula(),formula);
  assert.equal(e.accountsSheet().getRange("A2").getValue(),"");
  assert.equal(e.accountsSheet().getRange("C2").getValue(),"");
  assert.equal(e.accountsSheet().getRange("A3").getValue(),other);
  assert.deepEqual(e.exportPersistentState().forms,old.forms);
  const replacement=add(latest,"元店舗");
  assert.notEqual(replacement,id);
  account(latest,replacement);add(latest,"新店舗");
});
test("過去の未提出店舗を除いた集計・4種CSVと送信済み原文、訂正版の二重送信防止",()=>{
  const e=setup(),c=e.context,id=add(c),other=add(c,"東店");
  account(c,other);submit(e);
  e.properties.setProperty("salon.chatworkTestStatus","sent");
  const f=fixture(e.exportPersistentState());
  f.recalc();
  assert.match(f.read().report,/1／2店舗[\s\S]*西店/);
  assert.equal(f.send().status,"送信済み");
  const old=structuredClone(f.rows()),calls=f.calls.length;
  remove(f.c,id);
  assert.equal(f.calls.length,calls);
  assert.equal(f.read().canCopy,false);
  assert.deepEqual(structuredClone(f.rows()),old);
  f.recalc();
  assert.match(f.read().report,/1／1店舗[\s\S]*未提出店舗：なし/);
  assert.equal(f.read().chatwork.status,"送信後に内容変更あり");
  for(const type of ["店舗別明細","日別集計","月別集計","連絡事項一覧"]){
    const text=csv(f.c,type).csv;
    assert.doesNotMatch(text,/西店/);
    assert.equal(text.trim().split("\r\n").length,2);
    if(type==="日別集計") assert.ok(text.includes(day+",1,1,0,"));
  }
  assert.equal(f.send().status,"送信済み");
  assert.match(f.sent[1],/訂正版/);
  assert.equal(f.read().chatwork.canSend,false);
  assert.deepEqual(structuredClone(f.rows()[0]),old[0]);
});
for(const mode of ["過去の0円","除外済み","復元","訂正前と再提出","営業日訂正済み","期間外の要確認"]) test(mode+"の回答は完全削除不可",()=>{
  const e=setup(),c=e.context,id=add(c);
  account(c,id);
  submit(e,mode==="期間外の要確認"?"2026-11-30":before);
  const detail=()=>c.getResponseHistory({storeId:id,date:before});
  if(mode==="除外済み" || mode==="復元"){
    for(const cancel of mode==="復元"?[true,false]:[true]){
      const d=detail();
      assert.ok(c.setResponseCancellation({storeId:id,date:before,id:d.records[0].id,snapshot:d.snapshot,cancel}).saved);
    }
  }
  if(mode==="訂正前と再提出") submit(e,before,100);
  if(mode==="営業日訂正済み"){
    const d=detail(),req={storeId:id,date:before,id:d.records[0].id,snapshot:d.snapshot,to:day,undo:false,reason:"修正"};
    const plan=c.previewBusinessDateChange(req);
    assert.ok(c.saveBusinessDateChange({...req,confirmation:plan.confirmation,choice:""}).saved);
  }
  account(c,id,email,true);
  blocked(c,id);
  save(c,"stop",id,"西店",later);
  assert.match(store(c,id).deleteReason,/集計停止/);
  const ui=screen(c);
  assert.equal(ui.button("店舗削除").disabled,true);
});
test("旧形式の回答も改名後の同一IDに対して削除を禁止",()=>{
  const f=fixture(),s=view(f.c).stores[0];
  save(f.c,"rename",s.id,"新しい店名",day);
  blocked(f.c,s.id);
});
test("確認後に追加されたフォーム回答・未処理の回答原本を再検査",()=>{
  for(const rawOnly of [true,false]){
    const e=setup(),c=e.context,id=add(c);
    account(c,id);
    const req=confirmed(c,id);
    if(rawOnly) e.responseSheet().getRange(2,1,1,3).setValues([[new Date(e.state.now),email,day]]);
    else submit(e);
    assert.equal(c.saveStoreChange(req).saved,false);
    blocked(c,id);
  }
});
test("確認値の欠落、取り違え、同時編集と二重実行は削除不可",()=>{
  const c=setup().context,id=add(c),other=add(c,"東店");
  const req=confirmed(c,id);
  for(const bad of [{...req,confirmation:""},{...req,id:other},{...req,extra:true},{...req,id:""},
    {...req,snapshot:null},{...req,version:"x"},{action:"delete",id}]){
    assert.equal(c.saveStoreChange(bad).saved,false);
  }
  account(c,id);
  assert.equal(c.saveStoreChange(req).saved,false);
  const stale=confirmed(c,id);
  add(c,"北店");
  assert.equal(c.saveStoreChange(stale).saved,false);
  const latest=confirmed(c,id);
  assert.equal(c.saveStoreChange(latest).saved,true);
  assert.equal(c.saveStoreChange(latest).saved,false);
  assert.equal(view(c).stores.length,2);
});
for(const stage of ["beforeBatch","afterBatch"]) test("一括反映の中断と再起動で片方だけ残さない "+stage,()=>{
  const e=setup(),c=e.context,id=add(c);
  account(c,id);
  const req=confirmed(c,id);
  e.state[stage]=requests=>{assert.equal(requests.length,3);throw Error("応答断");};
  assert.throws(()=>c.saveStoreChange(req),/応答断/);
  const restored=restart(e),n=restored.context,kept=stage==="beforeBatch";
  assert.equal(Boolean(store(n,id)),kept);
  assert.equal(restored.accountsSheet().getRange("C2").getValue(),kept?email:"");
  if(kept) remove(n,id);
  assert.equal(n.saveStoreChange(req).saved,false);
  assert.equal(view(n).stores.length,0);
  assert.equal(restored.state.apiCalls.length,0);
});
test("店舗削除の確認内容とキャンセル、再確認後の二重クリック、0件の案内",()=>{
  const c=setup().context,id=add(c);
  account(c,id);
  const {ui,press,sync,last,el,list}=screen(c);
  press("店舗削除");sync();
  assert.match(el("masterHint").textContent,/西店.*元に戻せません/);
  assert.match(el("masterDiff").textContent,/clerk@example.test[\s\S]*過去の日報[\s\S]*分母[\s\S]*未提出/);
  assert.equal(el("masterSave").textContent,"削除する");
  ui.click("masterCancel");
  assert.ok(store(c,id));
  press("店舗削除");sync();ui.click("masterSave");
  const original=last();ui.click("masterSave");assert.equal(last(),original);
  sync();sync();
  assert.equal(list().length,0);
  assert.match(el("storeCount").textContent,/最初の店舗/);
});


test("有効のみで開始し全4条件と再取得・アカウント保存後の選択を保持",()=>{
  const c=setup().context;
  add(c,"有効店");const stopped=add(c,"停止店");add(c,"未来店",later);
  save(c,"stop",stopped,"停止店",day);
  const {list,el,ui,sync,filter}=screen(c);
  assert.equal(el("storeFilter").value,"有効");
  assert.equal(list().length,1);
  assert.match(el("storeCount").textContent,/登録 3店舗 ／ 有効 1店舗/);
  for(const [status,count] of [["",3],["開始前",1],["有効",1],["停止",1]]){
    filter(status);ui.click("accountReload");sync();
    assert.equal(el("storeFilter").value,status);
    assert.equal(list().length,count);
  }
  list()[0].children[2].listeners.get("click")();
  el("accountEmail").value=email;
  ui.click("accountConfirm");ui.click("accountSave");
  const r=ui.requests.at(-1);
  r.success(c.saveStoreAccount(r.request));sync();
  assert.equal(el("storeFilter").value,"停止");
  assert.equal(store(c,stopped).emails[0],email);
});
test("停止日と再開日を迎えた店舗だけ切り替わる。対象なしの案内と条件を保存後も維持",()=>{
  const e=setup(),c=e.context;
  add(c,"本店");
  const {list,el,press,ui,sync,filter}=screen(c);
  const update=(label,date)=>{
    press(label);el("masterDate").value=date;
    if(label==="集計停止")assert.match(el("masterHint").textContent,/過去の回答.*保持.*再開/);
    ui.click("masterConfirm");ui.click("masterSave");sync();sync();
  };
  update("集計停止","2026-12-11");
  assert.equal(list().length,1);
  filter("停止");assert.match(el("storeEmpty").textContent,/停止中の店舗はありません/);
  filter("有効");e.state.now+=86400000;ui.click("accountReload");sync();
  assert.equal(list().length,0);assert.match(el("storeEmpty").textContent,/有効な店舗はありません/);
  assert.match(el("storeCount").textContent,/有効 0店舗/);
  filter("停止");update("再開","2026-12-12");
  assert.equal(el("storeFilter").value,"停止");assert.equal(list().length,1);
  e.state.now+=86400000;ui.click("accountReload");sync();
  assert.equal(list().length,0);
  filter("有効");assert.equal(list().length,1);
  update("集計停止","2026-12-13");
  assert.equal(list().length,1);
});
test("有効表示中に登録した開始前の店舗を案内。開始前削除時に過去への影響なしと明示",()=>{
  const c=setup().context;
  const {list,ui,el,sync,filter,press}=screen(c);
  ui.click("storeNew");el("masterName").value="新規店";el("masterDate").value=later;
  ui.click("masterConfirm");ui.click("masterSave");sync();sync();
  assert.match(el("accountNotice").textContent,/登録しました.*開始前/);
  assert.equal(list().length,0);assert.equal(el("storeFilter").value,"有効");
  filter("開始前");assert.equal(list().length,1);
  press("店舗削除");sync();
  assert.match(el("masterDiff").textContent,/過去の日報への影響はありません/);
  ui.click("masterSave");sync();sync();
  assert.equal(el("storeFilter").value,"開始前");
  assert.match(el("storeCount").textContent,/最初の店舗/);
});
test("停止を本日適用して有効一覧から除き、停止一覧を更新",()=>{
  const c=setup().context;add(c);
  const {list,ui,el,sync,filter,press}=screen(c);
  press("集計停止");ui.click("masterConfirm");ui.click("masterSave");sync();sync();
  assert.equal(el("storeFilter").value,"有効");assert.equal(list().length,0);
  filter("停止");assert.equal(list().length,1);
});
for(const n of [0,1,3,11,12,13,20,100]) test(n+"店舗で表題の既定名・未設定名・数字を含む表示名を検証",()=>{
  const c=setup().context;
  if(n){
    const rows=Array.from({length:n},(_,i)=>["p-"+i,"第"+i+"店","add",before,"2026-11-30T00:00:00Z"]);
    c.salonWithLock_(()=>c.salonWriteChanges_(c.salonMaster_(),rows));
  }
  const report=()=>c.previewReport(day).split("\n");
  assert.equal(report()[0],"日報集計");
  save(c,"title","","サロン",day);
  assert.equal(report()[0],"サロン 日報集計");
  assert.equal(report()[2],"提出店舗数：0／"+n+"店舗");
  save(c,"title","","第12事業部 365",day);
  assert.equal(report()[0],"第12事業部 365 日報集計");
});
test("デモ12→11→12→13→12の各日で分母だけを変更。プレビュー・見出し・手動確認・送信本文を照合",()=>{
  const e=setup(true),c=e.context,s=view(c).stores[0];
  e.properties.setProperty("salon.chatworkTestStatus","sent");
  assert.match(c.previewReport(day),/^サロン 日報集計\n.*\n提出店舗数：0／12店舗/);
  save(c,"stop",s.id,s.name,day);
  save(c,"resume",s.id,s.name,later);
  assert.match(c.previewReport(day),/^サロン 日報集計\n.*\n提出店舗数：0／11店舗/);
  assert.match(c.previewReport(later),/^サロン 日報集計\n.*\n提出店舗数：0／12店舗/);
  const extra=add(c,"追加店",later);
  assert.match(c.previewReport(later),/^サロン 日報集計\n.*\n提出店舗数：0／13店舗/);
  remove(c,extra);
  assert.match(c.previewReport(later),/^サロン 日報集計\n.*\n提出店舗数：0／12店舗/);
  const f=fixture(e.exportPersistentState());f.recalc();
  const ui=browser();ui.requests[0].success(f.read());ui.click("sendButton");
  assert.equal(ui.elements.get("brand").textContent,"サロン · 本部用");
  assert.equal(ui.elements.get("sendText").textContent,f.read().report);
  assert.equal(f.send().status,"送信済み");
  assert.match(f.sent[0],/^サロン 日報集計\n.*\n提出店舗数：0／11店舗/);
});
test("前回の移行済み環境は移行当日以降の既定値だけ更新し再実行でも1度だけ",()=>{
  const e=setup(true,true),c=e.context;
  const prev=c.previewReport(before);
  assert.match(prev,/^サロン12店舗 日報集計/);
  c.migrateStoreMaster();const rows=view(c).rows;
  assert.equal(c.previewReport(before),prev);
  assert.match(c.previewReport(day),/^サロン 日報集計/);
  e.state.now+=86400000;c.migrateStoreMaster();
  assert.deepEqual(view(c).rows,rows);
});
test("手入力の同名表示・数字が入った社名・予約済みの表示名を勝手に変更しない",()=>{
  for(const label of ["サロン12店舗","1122合同会社","飲食グループ"]){
    const c=setup(true,true).context;
    save(c,"title","",label,before);
    const rows=view(c).rows;
    c.migrateStoreMaster();assert.deepEqual(view(c).rows,rows);
    assert.equal(c.previewReport(day).split("\n")[0],label+" 日報集計");
  }
  const c=setup(true,true).context;
  save(c,"title","","第11営業部",later);
  c.migrateStoreMaster();c.migrateStoreMaster();
  assert.equal(view(c).rows.filter(r=>r[2]==="title").length,3);
  assert.match(c.previewReport(day),/^サロン 日報集計/);
  assert.match(c.previewReport(later),/^第11営業部 日報集計/);
});
test("旧表題で送信済みの当日分を再集計すると手動訂正のみ許可。旧本文を変更せず以後は再送禁止",()=>{
  const e=setup(true,true);
  e.properties.setProperty("salon.chatworkTestStatus","sent");
  const old=fixture(e.exportPersistentState());
  old.recalc();old.send();
  const history=structuredClone(old.rows());
  const migrated=createFakeGoogle({persisted:old.e.exportPersistentState()});
  migrated.context.migrateStoreMaster();
  const f=fixture(migrated.exportPersistentState());
  f.recalc();assert.equal(f.read().chatwork.correction,true);
  assert.deepEqual(structuredClone(f.rows()),history);
  const ui=browser();ui.requests[0].success(f.read());ui.click("sendButton");
  assert.match(ui.elements.get("sendText").textContent,/^【訂正版】\nサロン 日報集計/);
  assert.equal(f.send().status,"送信済み");
  assert.equal(f.sent[0],ui.elements.get("sendText").textContent);
  assert.deepEqual(structuredClone(f.rows()[0]),history[0]);
  assert.equal(f.read().chatwork.canSend,false);
});
test("朝の自動集計・送信でデモ表題を維持して二重送信を防止",()=>{
  const e=setup(true),s=view(e.context).stores[0];
  account(e.context,s.id);submit(e);
  const f=fixture(e.exportPersistentState());
  f.props.setProperty("salon.chatworkAuto","ON");
  f.c.runDailyReports_();f.c.runDailyReports_();
  assert.equal(f.sent.length,1);
  assert.match(f.sent[0],/^サロン 日報集計\n.*\n提出店舗数：1／12店舗/);
});


test("入力不備の要確認も店舗照合に成功していれば解除後に削除できない",()=>{
  const e=setup(),c=e.context,id=add(c);
  account(c,id);submit(e,day,-1);account(c,id,email,true);
  assert.equal(e.savedSheet().getRange("F2").getValue(),"要確認");
  assert.equal(c.getResponseHistory({end:day}).days[0].submitted,0);
  blocked(c,id);
});
test("履歴読取に失敗した場合は削除を無効化し、確認済みの操作も実行しない",()=>{
  const e=setup(),c=e.context,id=add(c),request=confirmed(c,id);
  const target=e.savedSheet();
  e.state.beforeSheetRead=sheet=>{if(sheet===target)throw Error("保存行の読取不可");};
  assert.match(store(c,id).deleteReason,/確認できない/);
  assert.throws(()=>c.saveStoreChange(request));
  e.state.beforeSheetRead=null;
  assert.ok(store(c,id));
});
test("再確認した場合は古い確認を取り消し、保存直前の回答到着時は最新の確認でも削除しない",()=>{
  const e=setup(),c=e.context,id=add(c);
  account(c,id);
  const old=confirmed(c,id),latest=confirmed(c,id);
  assert.equal(c.saveStoreChange(old).saved,false);
  const invalidate=c.salonInvalidateStores_;
  c.salonInvalidateStores_=env=>{
    invalidate(env);
    e.responseSheet().getRange(2,1,1,3).setValues([[new Date(e.state.now),email,day]]);
  };
  assert.equal(c.saveStoreChange(latest).saved,false);
  assert.ok(store(c,id));
  assert.equal(e.accountsSheet().getRange("C2").getValue(),email);
});
test("既に表題を変更済みの環境では提供デモと同じ文字列を手入力しても上書きしない",()=>{
  const e=setup(),c=e.context;
  add(c,"第12号店");
  save(c,"title","","サロン12店舗",before);
  const rows=view(c).rows;
  c.migrateStoreMaster();
  assert.deepEqual(view(c).rows,rows);
});
test("削除後の追記と再起動で他店舗の回答、訂正、除外・復元の台帳も完全に保持",()=>{
  const e=setup(),c=e.context,unused=add(c,"未使用"),storeId=add(c);
  account(c,unused,"unused@example.test");account(c,storeId);
  submit(e,before);
  const d=c.getResponseHistory({storeId,date:before}),id=d.records[0].id;
  const req={storeId,date:before,id,snapshot:d.snapshot,to:day,undo:false,reason:"記入日訂正"};
  const plan=c.previewBusinessDateChange(req);
  assert.ok(c.saveBusinessDateChange({...req,confirmation:plan.confirmation,choice:""}).saved);
  for (const cancel of [true,false]) {
    const detail=c.getResponseHistory({storeId,date:day});
    assert.ok(c.setResponseCancellation({storeId,date:day,id,snapshot:detail.snapshot,cancel}).saved);
  }
  const preserved=env=>env.exportPersistentState().spreadsheets[0].sheets.filter(s=>!["店舗マスター","店舗アカウント","本部報告プレビュー"].includes(s.name));
  const original=preserved(e);
  remove(c,unused);add(c,"未使用");
  const next=restart(e);
  assert.deepEqual(preserved(next),original);
  assert.equal(next.context.getResponseHistory({end:day}).days[0].submitted,1);
  blocked(next.context,storeId);
});

