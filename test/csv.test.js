"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const { createFakeGoogle } = require("./helpers/fake-google");
const { browser } = require("./helpers/web-browser"); // Node VM と模擬DOMだけで動作
const { dateDemo } = require("../scripts/local-preview");
const stores = require("../config/stores.json");

const detail = "店舗別明細", daily = "日別集計", monthly = "月別集計", notes = "連絡事項一覧";
const a = "2026-12-16", b = "2026-12-17", first = stores[0].id;
const now = Date.parse("2026-12-18T08:30:00+09:00");
const request = (format, start=a, end=start, storeId="") => ({format,start,end,storeId});
function fixture(maintenance=false) {
  const setup = createFakeGoogle();
  setup.setupReady(); setup.context.setupDailyReports();
  setup.accountsSheet().getRange("C2").setValue("a@example.test");
  setup.accountsSheet().getRange("C3").setValue("b@example.test");
  setup.accountsSheet().getRange(14,1,1,3).setValues([[first,stores[0].name,"sub@example.test"]]);
  const env = createFakeGoogle({maintenance,persisted:setup.exportPersistentState()});
  env.state.now = now;
  const c = env.context;
  function add(day, sales, count, cancel=0, text="", who="a", seconds=0) {
    env.submitForm({businessDate:day,salesYen:sales,visitors:count,sameDayCancellations:cancel,notes:text},
      who+"@example.test",new Date(now+seconds*1000));
  }
  return {env,c,add};
}

// 生成関数を利用せず、CSVのバイト列を引用符状態と区切りから独立に読み戻す。
function parse(csv,width) {
  const bytes=Buffer.from(csv,"utf8");
  assert.deepEqual([...bytes.subarray(0,3)],[239,187,191]);
  const text=new TextDecoder("utf-8",{fatal:true}).decode(bytes);
  assert.equal(text,csv.slice(1));
  assert.doesNotMatch(text,/(?<!\r)\n|\r(?!\n)/);
  const rows=[];
  let row=[],field="",quoted=false,closed=false;
  for(let i=0;i<text.length;i++){
    const ch=text[i];
    if(quoted) {
      if(ch!=='"') field+=ch;
      else if(text[i+1]==='"'){field+='"';i++;}
      else {quoted=false;closed=true;}
    } else if(ch===","||ch==="\r"){
      row.push(field);field="";closed=false;
      if(ch==="\r"){
        assert.equal(text[++i],"\n");assert.equal(row.length,width);rows.push(row);row=[];
      }
    } else {
      assert.equal(closed,false);
      if(ch==='"'){assert.equal(field,"");quoted=true;}
      else field+=ch;
    }
  }
  assert.ok(!quoted && !closed && !field && !row.length);
  return rows;
}
const widths = {[detail]:11,[daily]:8,[monthly]:10,[notes]:5};
function rows(c, ...args) {
  const file=c.exportHistoryCsv(request(...args));
  return parse(file.csv,widths[args[0]]).slice(1);
}

test("CSV 4形式の列名・全日と全店の順、0円、店舗未確定、未提出、要確認、回答日時を実データ形式から検証",()=>{
  const {c,add}=fixture();
  add(a,0,0,0,"休業");add(a,1234,4,2,"","b",5);add(a,789,2,0,"非公開","unknown");
  const heads = {
    [detail]:"営業日,店舗ID,店舗名,提出状態,売上金額（税込）,来店客数,当日キャンセル件数,本部への連絡事項,回答日時,営業日要確認,営業日訂正の有無",
    [daily]:"営業日,対象店舗数,提出店舗数,未提出店舗数,売上金額合計（税込）,来店客数合計,当日キャンセル件数合計,客単価",
    [monthly]:"対象年月,店舗ID,店舗名,集計開始日,集計終了日,提出日数,売上金額合計（税込）,来店客数合計,当日キャンセル件数合計,客単価",
    [notes]:"営業日,店舗ID,店舗名,回答日時,連絡事項"
  };
  for(const format of Object.keys(heads)){
    const file=c.exportHistoryCsv(request(format,a,b));
    assert.equal(file.filename,format+"_20261216_20261217.csv");
    assert.equal(parse(file.csv,widths[format])[0].join(","),heads[format]);
    assert.doesNotMatch(file.csv,/example\.test|非公開|account:|[0-9a-f]{64}/);
  }
  const list=rows(c,detail,a,b);
  assert.equal(list.length,24);
  assert.deepEqual(list.map(r=>r[1]),[...stores,...stores].map(s=>s.id));
  assert.deepEqual(list[0],[a,first,stores[0].name,"提出済み","0","0","0","休業","2026-12-18 08:30:00","要確認","なし"]);
  assert.deepEqual(list[1].slice(4,7),["1234","4","2"]);
  assert.deepEqual(list[12],[b,first,stores[0].name,"未提出","","","","","","",""]);
  assert.deepEqual(rows(c,daily,a,b),[[a,"12","2","10","1234","4","2","309"],[b,"12","0","12","0","0","0",""]]);
  assert.deepEqual(rows(c,daily,a,a,first),[[a,"1","1","0","0","0","0",""]]);
  assert.deepEqual(rows(c,monthly)[0].slice(5),["1","0","0","0",""]);
  assert.deepEqual(rows(c,notes),[[a,first,stores[0].name,"2026-12-18 08:30:00","休業"]]);
});

test("CSV 月途中・年越し・うるう日を区切り、月間客単価は来店人数で加重。個別店ファイル名を安全化",()=>{
  const {c,add}=fixture(true);
  add("2025-12-29",9999,1);add("2025-12-30",1000,1,2);add("2025-12-31",2000,9,1);
  add("2026-01-01",11,2);add("2026-01-03",9999,1);add("2026-01-01",100,2,0,"","b");
  const file=c.exportHistoryCsv(request(monthly,"2025-12-30","2026-01-02",first));
  assert.equal(file.filename,"月別集計_青葉店_20251230_20260102.csv");
  assert.deepEqual(parse(file.csv,10).slice(1),[
    ["2025-12",first,stores[0].name,"2025-12-30","2025-12-31","2","3000","10","3","300"],
    ["2026-01",first,stores[0].name,"2026-01-01","2026-01-02","1","11","2","0","6"]]);
  const all=rows(c,monthly,"2025-12-30","2026-01-02");
  assert.equal(all.length,24);assert.equal(all[13][6],"100");
  assert.deepEqual(rows(c,daily,"2024-02-28","2024-03-01").map(r=>r[0]),["2024-02-28","2024-02-29","2024-03-01"]);
  const change=c.getStoreAccounts(true);
  assert.ok(c.saveStoreChange({action:"rename",id:stores[3].id,date:a,name:'店舗/名:*?"|\\',version:change.version}).saved);
  assert.match(c.exportHistoryCsv(request(detail,a,b,stores[3].id)).filename,/店舗_名/);
  assert.doesNotMatch(c.exportHistoryCsv(request(detail,a,b,stores[3].id)).filename,/[\\/:*?"<>|]/);
});

test("CSV 採用済みの連絡事項は赤い三角と一致。別担当者の訂正、除外、全件除外、復元を反映",()=>{
  const {c,add}=fixture();
  add(b,100,2,0,"旧連絡");add(b,0,0,0," \n　","sub",2);
  const check=(state,sales,note)=>{
    const line=rows(c,detail,b)[0];
    assert.equal(line[3],state);assert.equal(line[4],sales);
    const file=c.exportHistoryCsv(request(notes,b));
    const day=c.getResponseHistory({end:b}).days[0];
    assert.equal(day.notes[first],note);
    if(note)assert.equal(parse(file.csv,5)[1][4],note);
    else {assert.equal(file.csv,undefined);assert.match(file.message,/連絡事項はありません/);}
    assert.equal(rows(c,daily,b)[0][4],String(day.totals.salesYen));
  };
  function toggle(sales,cancel) {
    const d=c.getResponseHistory({storeId:first,date:b});
    const r=d.records.find(x=>x.salesYen===sales);
    assert.ok(c.setResponseCancellation({storeId:first,date:b,snapshot:d.snapshot,id:r.id,cancel}).saved);
  }
  check("提出済み","0");toggle(0,true);check("提出済み","100","旧連絡");
  toggle(100,true);check("除外済み","");toggle(0,false);check("提出済み","0");
});

test("CSV 既存・移動の両方の手動採用、営業日訂正と取り消しを全形式に反映し二重計上しない",()=>{
  for(const chooseMoving of [true,false]){
    const {c,add}=fixture();
    add(a,67870,22,0,"移動");add(b,61000,20,1,"既存","sub",2);
    function move(date,to,undo){
      const d=c.getResponseHistory({storeId:first,date});
      const q={storeId:first,date,to,undo,reason:"確認",snapshot:d.snapshot,id:d.records.find(r=>r.salesYen===67870).id};
      const p=c.previewBusinessDateChange(q);
      const choice=undo?"":chooseMoving?q.id:p.records.find(r=>r.selected).id;
      assert.ok(c.saveBusinessDateChange({...q,confirmation:p.confirmation,choice}).saved);
    }
    move(a,b,false);
    const list=rows(c,detail,a,b,first), chosen=chooseMoving?"67870":"61000";
    assert.equal(list[0][3],"未提出");assert.equal(list[1][4],chosen);
    assert.equal(list[1][10],chooseMoving?"あり":"なし");assert.equal(list[1][9],"なし");
    assert.deepEqual(rows(c,daily,a,b).map(r=>r[4]),["0",chosen]);
    assert.deepEqual(rows(c,monthly,a,b)[0].slice(5,7),["1",chosen]);
    assert.deepEqual(rows(c,notes,a,b).map(r=>[r[0],r[4]]),[[b,chooseMoving?"移動":"既存"]]);
    move(b,a,true);
    assert.deepEqual(rows(c,detail,a,b,first).map(r=>[r[4],r[10]]),[["67870","なし"],["61000","なし"]]);
    assert.equal(rows(c,monthly,a,b)[0][6],"128870");
  }
});

test("CSV UTF-8 BOM・CRLFとカンマ、改行、引用符、日本語、数式の無害化を独立解析",()=>{
  const {c,add}=fixture();
  const text='受付, "備品"の確認\n二行目\r最終行';
  add(a,12345,10,2,text);
  for(const [format,col] of [[detail,7],[notes,4]])
    assert.equal(rows(c,format)[0][col], '受付, "備品"の確認\r\n二行目\r\n最終行');
  for(const prefix of ["=","+","-","@","  =","　+","\t","\n"," \u0000-","\u200b@","＝"]){
    const input=prefix+'SUM(1,2)"';
    assert.equal(parse("\ufeff"+c.salonCsvField_(input)+"\r\n",1)[0][0],"'"+input.replace(/\n/g,"\r\n"));
  }
  add(b,0,0,0,"  =1+2");
  assert.equal(rows(c,detail,b)[0][7],"'  =1+2");
  assert.equal(rows(c,notes,b)[0][4],"'=1+2");
  assert.match(c.exportHistoryCsv(request(detail,a)).csv,/,12345,10,2,/);
  assert.equal(c.salonCsvField_(0),"0");
});

test("CSV 出力条件をサーバーでも検証し、提出0件は明細や日別を省略せず通知",()=>{
  const {c}=fixture();
  for(const value of [null,{...request(daily),extra:true},request("任意"),request(detail,"0000-01-01"),request(notes,b,a),
    request(daily,"2026-02-29"),request(notes,""),request(monthly,a,b,"不明"),request(detail,a,b,null)]){
    assert.throws(()=>c.exportHistoryCsv(value));
  }
  for(const format of [daily,detail,monthly]){
    const file=c.exportHistoryCsv(request(format));
    assert.match(file.message,/提出は0件/);assert.ok(parse(file.csv,widths[format]).length>1);
  }
});

test("CSV 4形式とも日報・一覧と一致。依存先の書込・送信・再集計なし。各シートは1回以下の読取",()=>{
  const env=dateDemo(now), c=env.context, preview=c.getHeadquartersPreview();
  const week=c.getResponseHistory({end:b}).days, before=env.exportPersistentState();
  const calls=[],reads=new Map(),writes=env.state.writes.length;
  for(const fn of ["salonPreview_","runDailyReports_","salonSendReport_","salonMorningDelivery_","salonDeliverReport_","recalculateHeadquartersReport"]){
    c[fn]=()=>{calls.push(fn);throw Error("出力中の業務操作");};
  }
  c.UrlFetchApp.fetch=()=>{calls.push("fetch");throw Error("通信禁止");};
  env.state.beforeSheetRead=s=>reads.set(s.id,(reads.get(s.id)||0)+1);
  const results={};
  for(const format of Object.keys(widths)){
    reads.clear();
    results[format]=rows(c,format,week[6].date,b);
    assert.ok(reads.size>0 && [...reads.values()].every(count=>count===1));
  }
  assert.equal(results[detail].length,84);
  for(const [i,line] of results[daily].entries()){
    const day=week[6-i], t=day.totals;
    assert.equal(line[0],day.date);
    assert.deepEqual(line.slice(2,7).map(Number),[day.submitted,12-day.submitted,t.salesYen,t.visitors,t.sameDayCancellations]);
    const selected=results[detail].filter(r=>r[0]===day.date&&r[3]==="提出済み");
    assert.equal(selected.length,day.submitted);
    assert.deepEqual([4,5,6].map(col=>selected.reduce((sum,r)=>sum+Number(r[col]),0)),line.slice(4,7).map(Number));
    assert.deepEqual(results[notes].filter(r=>r[0]===day.date).map(r=>r[1]),Object.keys(day.notes));
  }
  const last=results[daily].at(-1);
  assert.equal(preview.businessDate,b);
  for(const [col,label,unit] of [[4,"売上金額（税込）","円"],[5,"来店客数","人"],[6,"当日キャンセル件数","件"]])
    assert.ok(preview.report.includes(label+"："+Number(last[col]).toLocaleString("ja-JP")+unit));
  assert.deepEqual(env.exportPersistentState(),before);
  assert.equal(env.state.writes.length,writes);assert.deepEqual(c.getHeadquartersPreview(),preview);
  assert.deepEqual(calls,[]);assert.equal(env.state.locks,0);
});

test("CSV 365日×12店舗の保存行を一括読取。明細4380行と月別144行の合計が一致",()=>{
  const {env,c}=fixture();
  const data=[];
  for(let i=0;i<365;i++){
    const date=new Date(Date.UTC(2026,0,1+i)).toISOString().slice(0,10);
    for(const store of stores)data.push(["answer-"+data.length,new Date(date+"T14:55:00Z"),"staff@example.test",
      store.id,store.name,"照合済み","",date,12500,5,1,""]);
  }
  const sheet=env.savedSheet();
  sheet.getRange(2,1,data.length,12).setValues(data);
  let reads=0;env.state.beforeSheetRead=s=>{if(s===sheet)reads++;};
  const list=rows(c,detail,"2026-01-01","2026-12-31");
  assert.equal(reads,1);assert.equal(list.length,4380);
  assert.equal(list.at(-1)[8],"2026-12-31 23:55:00");
  const months=rows(c,monthly,"2026-01-01","2026-12-31");
  assert.equal(reads,2);assert.equal(months.length,144);
  assert.equal(months[12][5],"28");assert.ok(months.every(r=>r[9]==="2500"));
  assert.equal(months.reduce((n,r)=>n+Number(r[6]),0),4380*12500);
});

function csvScreen(instant=now){
  const {c,add}=fixture();
  add(b,12345,5,1,'改行\n"引用",テスト');
  const blobs=new Map(),files=[];
  const ui=browser({csv:{now:instant,url:{
    createObjectURL(blob){const id="blob:"+files.length;blobs.set(id,blob);return id;},
    revokeObjectURL(id){blobs.delete(id);}
  },download:(filename,href)=>files.push({filename,blob:blobs.get(href)})}});
  const el=id=>ui.elements.get(id),last=()=>ui.requests.at(-1);
  last().success(c.getHeadquartersPreview());
  ui.click("historyTab");last().success(JSON.parse(JSON.stringify(c.getResponseHistory({end:b}))));
  const period=value=>{el("csvPeriod").value=value;el("csvPeriod").listeners.get("change")();};
  const range=()=>[el("csvStart").value,el("csvEnd").value];
  return {ui,el,period,range,c,last,blobs,files};
}

test("CSV 模擬DOM 表示中の7日間・選択店舗を継承し状態は無視。JST月境界、先月末、任意期間、異常日",()=>{
  const {ui,el,period,range,last}=csvScreen(Date.parse("2026-12-31T15:00:00Z"));
  el("historyStore").value=first;el("historyFilter").value="missing";ui.click("csvOpen");
  assert.equal(el("csvDialog").open,true);assert.equal(el("csvStore").children.length,13);
  assert.equal(el("csvFormat").value,detail);assert.equal(el("csvStore").value,first);
  assert.deepEqual(range(),["2026-12-11",b]);assert.ok(el("csvEnd").disabled);
  period("month");assert.deepEqual(range(),["2027-01-01","2027-01-01"]);
  period("previous");assert.deepEqual(range(),["2026-12-01","2026-12-31"]);
  period("custom");assert.equal(el("csvStart").disabled,false);
  const n=ui.requests.length;
  for(const date of ["","2026-02-29","0000-01-01","2027-01-01"]){
    el("csvStart").value=date;ui.click("csvDownload");
    assert.equal(ui.requests.length,n);assert.match(el("csvNotice").textContent,/開始日/);
  }
  el("csvStart").value=a;el("csvEnd").value=b;ui.click("csvDownload");
  assert.deepEqual(last().request,request(detail,a,b,first));assert.equal(last().kind,"csv");
  assert.equal(el("historyEnd").value,b);assert.equal(el("historyFilter").value,"missing");
  last().failure();assert.deepEqual(range(),[a,b]);assert.match(el("csvNotice").textContent,/作成できません/);
  assert.equal(el("csvDownload").disabled,false);
  ui.click("csvCancel");assert.equal(el("csvDialog").open,false);
});

test("CSV 模擬DOM 4形式を直接ダウンロード。連打・処理中のEscを防ぎ、URL解放、一覧と表示期間を維持",async()=>{
  const {ui,el,c,last,files,blobs}=csvScreen();
  const table=el("historyTable").children[1],n=ui.requests.length;
  for(const format of Object.keys(widths)){
    ui.click("csvOpen");el("csvFormat").value=format;ui.click("csvDownload");
    assert.equal(el("csvDownload").disabled,true);
    ui.click("csvDownload");ui.click("csvCancel");
    let stopped=false;
    el("csvDialog").listeners.get("cancel")({preventDefault(){stopped=true;}});
    assert.ok(stopped && el("csvDialog").open);
    const q=last(),file=c.exportHistoryCsv(q.request);
    q.success(file);q.success(file);
    assert.equal(el("csvDialog").open,false);assert.equal(el("historyTable").children[1],table);
    const download=files.at(-1);
    assert.equal(download.filename,format+"_20261211_20261217.csv");
    const bytes=Buffer.from(await download.blob.arrayBuffer());
    assert.deepEqual(bytes,Buffer.from(file.csv));parse(bytes.toString("utf8"),widths[format]);
    ui.timeout(30000);assert.equal(blobs.size,0);assert.equal(ui.children.length,0);
  }
  assert.equal(files.length,4);assert.deepEqual(ui.requests.slice(n).map(r=>r.kind),["csv","csv","csv","csv"]);
  assert.equal(el("historyEnd").value,b);
});

test("CSV 模擬DOM 連絡事項なしは案内のみ、背景クリック・Esc・キャンセル、開き直しで初期化",()=>{
  const {ui,el,c,period,range,last,files}=csvScreen(Date.parse("2024-03-01T00:20:00+09:00"));
  ui.click("csvOpen");period("previous");assert.deepEqual(range(),["2024-02-01","2024-02-29"]);
  el("csvFormat").value=notes;ui.click("csvDownload");last().success(c.exportHistoryCsv(last().request));
  assert.equal(files.length,0);assert.match(el("csvNotice").textContent,/ありません/);
  const modal=el("csvDialog");modal.getBoundingClientRect=()=>({left:50,right:250,top:50,bottom:500});
  modal.listeners.get("cancel")({preventDefault(){assert.fail("Escの標準動作を妨げない");}});
  modal.listeners.get("click")({target:modal,clientX:70,clientY:70});assert.ok(modal.open);
  modal.listeners.get("click")({target:modal,clientX:10,clientY:70});assert.ok(!modal.open);
  ui.click("csvOpen");assert.equal(el("csvFormat").value,detail);assert.equal(el("csvPeriod").value,"week");
  assert.ok(el("csvNotice").hidden);ui.click("csvCancel");assert.ok(!modal.open);
});

test("CSV 両版の読取専用入口とモーダル。テスト用データ・検証用通信・外部保存なし",()=>{
  for(const dir of ["apps-script","apps-script-maintenance"]){
    const html=fs.readFileSync(dir+"/Headquarters.html","utf8");
    const code=fs.readFileSync(dir+"/Code.gs","utf8");
    assert.match(html,/id="historyReload"[\s\S]*?id="csvOpen"[\s\S]*?<svg[^>]*aria-hidden="true"/);
    assert.match(html,/id="csvDialog"/);assert.match(html,/\.csv-dates \{ grid-template-columns: minmax\(0,1fr\)/);
    assert.match(html,/状態フィルターは適用されません/);
    assert.match(code,/function exportHistoryCsv\(request\)/);
    assert.doesNotMatch(code+html,/翌月に引き継ぎます|simulateMorning|dateDemo|local-mock/);
  }
  assert.doesNotMatch(fs.readFileSync("gas/csv.js","utf8"),/DriveApp|UrlFetchApp|setValue|insertSheet|PropertiesService|\.email|Chatwork/);
});
