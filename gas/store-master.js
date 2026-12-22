// 1行1変更。台帳のIDと全行の照合値を別に保持し、空の新規環境と欠損を区別する。
var STORE_HEADER_ = ["店舗ID","名称","操作","適用日","記録日時（UTC）"];
var STORE_KEY_ = "salon.storeMaster";
var storeCache_ = null;
var storeMigrating_ = false;

function salonMaster_(refresh) {
  if (!refresh && storeCache_) return storeCache_;
  var props=PropertiesService.getScriptProperties();
  if (!storeMigrating_ && props.getProperty("salon.storeMigrating")) throw Error("店舗マスターの移行を再開してください。");
  var ss=SpreadsheetApp.openById(props.getProperty(SALON_KEYS_.spreadsheet));
  var meta=JSON.parse(props.getProperty(STORE_KEY_) || "null");
  if (!meta || typeof meta.id !== "string") throw Error("店舗マスターの初期設定または移行が必要です。");
  var sheet=salonSheetById_(ss,meta.id);
  var range=sheet.getDataRange(), values=range.getValues();
  var version=salonDigest_(values);
  if (range.isPartOfMerge() || sheet.getName() !== "店舗マスター" || JSON.stringify(values[0]) !== JSON.stringify(STORE_HEADER_) ||
      range.getFormulas().some(function (row) {return row.some(Boolean);}) ||
      (version !== meta.digest && version !== meta.pending)) throw Error("店舗マスターが一致しません。復旧してください。");
  var rows=values.slice(1), timeline=StoreTimeline.compile(rows);
  // 前の保存が確定直前で中断した場合、検証できた新しい版に限定する。
  if (meta.pending===version) props.setProperty(STORE_KEY_,JSON.stringify({id:meta.id,digest:version}));
  storeCache_={sheet:sheet,rows:rows,version:version,config:timeline,props:props,id:meta.id};
  return storeCache_;
}

function salonStoresOn_(date) {
  return salonMaster_().config.stores(date);
}

function salonWriteChanges_(master,rows) {
  StoreTimeline.compile(master.rows.concat(rows));
  var current=salonMaster_(true);
  if (current.version !== master.version || current.id !== master.id) throw Error("店舗一覧を再読み込みしてください。");
  var expected=salonDigest_([STORE_HEADER_].concat(master.rows,rows));
  var sheet=master.sheet, last=sheet.getLastRow(), max=sheet.getMaxRows();
  if (last+rows.length>max) sheet.insertRowsAfter(max,Math.max(100,last+rows.length-max));
  master.props.setProperty(STORE_KEY_,JSON.stringify({id:master.id,digest:master.version,pending:expected}));
  sheet.getRange(last+1,1,rows.length,STORE_HEADER_.length).setNumberFormat("@").setValues(rows);
  SpreadsheetApp.flush();
  if (salonMaster_(true).version!==expected) throw Error("店舗マスターの書き込みを確認してください。");

}

function salonStoreView_() {
  var master=salonMaster_(), config=master.config;
  var today=SalonSheetAdapter.businessDateFromCell(new Date());
  var stores=salonAccountState_().stores;
  var protectedIds;
  try { protectedIds=salonProtectedStores_(salonHistoryEnvironment_(),stores); }
  catch (_) { protectedIds=null; }
  stores.forEach(function (s) {
    var at=config.at(s.id,today);
    s.status=!at ? "開始前" : at.active ? "有効" : "停止";
    s.currentName=at ? at.name : s.name;
    s.deleteReason=!protectedIds ? "履歴を確認できないため削除できません。" :
      protectedIds.has(s.id) ? "回答履歴があるため削除できません。集計停止をご利用ください。" : "";
  });
  return {stores:stores,today:today,version:salonEditorVersion_(master),title:config.label(today),rows:master.rows};
}

function salonEditorVersion_(master) {
  return salonDigest_([master.version,master.props.getProperty("salon.storeSequence")]);
}

function salonInvalidateStores_(env) {
  salonDateChanged_(env.preview);
  env.preview.getRange("C5").setValue("店舗変更・再集計待ち");
  env.preview.getRange("B8").setValue("店舗構成を確認し、再集計してください。");
  SpreadsheetApp.flush();
}

function saveStoreChange(request) {
  return salonWithLock_(function () {
    var master=salonMaster_(), config=master.config;
    if (request && (request.action==="prepareDelete" || request.action==="delete")) {
      return salonDeleteStore_(master,request);
    }
    if (!request || Object.keys(request).sort().join()!=="action,date,id,name,version" ||
        Object.keys(request).some(function (k) {return typeof request[k]!=="string";}) ||
        salonEditorVersion_(master)!==request.version) return {saved:false,message:"一覧を再読み込みしてください。"};
    var action=request.action, id=request.id;
    if ((action==="add" || action==="title") !== (id==="")) return {saved:false,message:"店舗を確認してください。"};
    var serial;
    if (action==="add") {
      serial=Number(master.props.getProperty("salon.storeSequence") || "0")+1;
      if (!Number.isSafeInteger(serial) || serial<1) throw Error("店舗採番を確認してください。");
      id="store-"+serial+"-"+Utilities.getUuid();
    }
    var event=[id,request.name,action,request.date,new Date().toISOString()];
    try { StoreTimeline.compile(master.rows.concat([event])); }
    catch (err) {return {saved:false,message:err.message};}
    var env=salonHistoryEnvironment_();
    var records=salonHistoryRecords_(env).rows;
    if (action==="stop" && records.some(function (r) {
      return r.storeId===id && [r.originalDate,r.businessDate].concat((r.dateLog||[]).map(function (e) {return e.to;}))
        .some(function (day) {return day && day>=request.date;});
    })) return {saved:false,message:"停止日以降に回答または営業日訂正があります。停止日を変更してください。"};
    // 書込失敗時も古い画面からの送信を拒否する。店舗操作から送信処理は呼ばない。
    salonInvalidateStores_(env);
    // 店舗がゼロに戻っても採番・編集版を巻き戻さない。
    if (serial) master.props.setProperty("salon.storeSequence",String(serial));
    salonWriteChanges_(master,[event]);
    return {saved:true,id:id};
  });
}
