// 保守版限定。中断後は作成中の台帳のみを再利用し、任意の既存シートを初期化しない。
function salonInitMaster_(ss,props,kind) {
  if (props.getProperty(STORE_KEY_)) return salonMaster_(true);
  var key="salon.storeBootstrap", state=JSON.parse(props.getProperty(key)||"null");
  var sheet=ss.getSheetByName("店舗マスター");
  if (!state) {
    if (!kind || sheet) throw Error("店舗マスターの状態を確認し、既存環境では移行を実行してください。");
    state={book:ss.getId(),kind:kind};
    props.setProperty(key,JSON.stringify(state));
  }
  if (state.book!==ss.getId() || (kind && kind!==state.kind)) throw Error("店舗マスターの移行先が異なります。");
  if (!sheet && state.id) throw Error("作成途中の店舗マスターがありません。");
  if (!sheet) sheet=ss.insertSheet("店舗マスター");
  if (state.id && state.id!==String(sheet.getSheetId())) throw Error("作成先が一致しません。");
  if (!state.id && sheet.getLastRow()) throw Error("既存の店舗マスターを確認してください。");
  state.id=String(sheet.getSheetId());
  props.setProperty(key,JSON.stringify(state));
  if (!sheet.getLastRow()) sheet.getRange(1,1,1,STORE_HEADER_.length).setValues([STORE_HEADER_]);
  SpreadsheetApp.flush();
  var rows=[STORE_HEADER_];
  if (JSON.stringify(sheet.getDataRange().getValues())!==JSON.stringify(rows)) throw Error("店舗マスターの見出しが不正です。");
  sheet.setFrozenRows(1);
  props.setProperty(STORE_KEY_,JSON.stringify({id:state.id,digest:salonDigest_(rows)}));
  props.deleteProperty(key);
  return salonMaster_(true);
}

function salonSeedStores_(master,stores,title) {
  var stamp=new Date().toISOString();
  var rows=[["",title,"title","0001-01-01",stamp]].concat(stores.map(function (s) {
    return [s.id,s.name,"add","0001-01-01",stamp];
  }));
  if (master.rows.length) {
    if (rows.some(function (r,i) {return JSON.stringify(r.slice(0,4))!==JSON.stringify((master.rows[i]||[]).slice(0,4));})) {
      throw Error("既存の店舗登録を上書きできません。");
    }
    return;
  }
  salonWriteChanges_(master,rows);
}

function installSampleStores() {
  return salonWithLock_(function () {
    var master=salonMaster_(), props=master.props;
    var ss=master.sheet.getParent();
    var account=salonSheetById_(ss,props.getProperty(SALON_KEYS_.accounts));
    if (!master.rows.length && (account.getLastRow()>2 ||
        account.getRange("A2").getValue() || account.getRange("C2").getValue() ||
        salonSheetById_(ss,props.getProperty(SALON_KEYS_.saved)).getLastRow()>1)) throw Error("新規環境専用です。");
    salonSeedStores_(master,SalonDemo.stores,SalonDemo.label);
    if (!account.getRange("A2").getValue() && account.getLastRow()<=2) {
      account.getRange(2,1,SalonDemo.stores.length,1).setValues(SalonDemo.stores.map(function (s) {return [s.id];}));
    }
  });
}

function migrateStoreMaster() {
  return salonWithLock_(function () {
    storeMigrating_=true;
    try { return salonMigrateStores_(); }
    finally { storeMigrating_=false; }
  });
}

// 旧版で同時作成された初期行だけを識別。文字列単独で利用者入力を変更しない。
var STORE_OLD_LABEL_ = "サロン12店舗";
function salonUpgradeLabel_(master) {
  var rows=master.rows, seed=rows[0], first=rows[1];
  if (!seed || !first || seed[2]!=="title" || seed[1]!==STORE_OLD_LABEL_ ||
      seed[3]!=="0001-01-01" || first[2]!=="add" || first[3]!==seed[3] || first[4]!==seed[4]) return;
  var date=SalonSheetAdapter.businessDateFromCell(new Date());
  if (rows.slice(1).some(function (r) {return r[2]==="title" && r[3]<=date;})) return;
  var change=["",SalonDemo.label,"title",date,new Date().toISOString()];
  var next=rows.findIndex(function (r) {return r[2]==="title" && r[3]>date;});
  if (next<0) salonWriteChanges_(master,[change]);
  else {
    // 予約済みの利用者指定を残し、今日の既定名をその前に挿入する。
    var updated=rows.slice();
    updated.splice(next,0,change);
    salonBatchMaster_(master,updated,[]);
  }
}

function salonMigrateStores_() {
    var env=salonHistoryEnvironment_(), props=env.properties;
    var key="salon.storeMigrating", previous=props.getProperty(key);
    var sheet=salonSheetById_(env.ss,props.getProperty(SALON_KEYS_.accounts));
    var formula=sheet.getRange("B2").getFormula();
    if (formula===salonAccountNameFormula_()) {
      var restored=salonMaster_(true);
      if (previous && (!restored.rows.length || previous!==salonDigest_([env.ss.getId(),String(sheet.getSheetId())]))) {
        throw Error("移行元の照合が必要です。");
      }
      salonAccountState_();
      salonHistoryRecords_(env);
      salonUpgradeLabel_(restored);
      if (previous) props.deleteProperty(key);
      return "移行済み";
    }
    // 旧版の表示用配列からIDと正式名称をそのまま抽出する。
    var match=/^=ARRAYFORMULA\(IF\(A2:A="","",IFNA\(VLOOKUP\(A2:A,\{(.*)\},2,FALSE\),"未登録の店舗ID"\)\)\)$/.exec(formula);
    if (!match || sheet.getName()!=="店舗アカウント") throw Error("旧店舗対応表の式を確認してください。");
    var stores=match[1].split(";").map(function (part) {
      var pair=/^"([a-zA-Z0-9_-]+)","([^"]+)"$/.exec(part);
      if (!pair) throw Error("旧店舗の名称とIDを確認してください。");
      return {id:pair[1],name:pair[2]};
    });
    SalonDailyReport.validateStores(stores);
    var account=sheet.getRange(1,1,sheet.getLastRow(),3).getValues();
    if (JSON.stringify(account[0])!==JSON.stringify(SalonAccounts.MASTER_HEADERS) ||
        stores.some(function (s) {return !account.some(function (r) {return r[0]===s.id;});}) ||
        account.slice(1).some(function (r) {
          return r.some(Boolean) && !stores.some(function (s) {return r[0]===s.id && (!r[1] || r[1]===s.name);});
        })) throw Error("旧店舗の登録と対応表が一致しません。");
    var formulas=sheet.getRange(1,1,sheet.getLastRow(),3).getFormulas();
    if (formulas.some(function (r,i) { return r[0] || r[2] || (i!==1 && r[1]); })) {
      throw Error("旧店舗対応表に想定外の数式があります。");
    }
    var identity=salonDigest_([env.ss.getId(),String(sheet.getSheetId())]);
    if (previous && previous!==identity || !previous && props.getProperty(STORE_KEY_)) throw Error("移行先が一致しません。");
    props.setProperty(key,identity);
    var master=salonInitMaster_(env.ss,props,"migration");
    // 旧版の日付で再集計したときの送信済み本文を保つ。
    salonSeedStores_(master,stores,STORE_OLD_LABEL_);
    salonUpgradeLabel_(salonMaster_(true));
    salonHistoryRecords_(env);
    sheet.getRange("B2").setFormula(salonAccountNameFormula_());
    SpreadsheetApp.flush();
    salonAccountState_();
    props.deleteProperty(key);
    return "移行完了";
}
