// 日報の採用結果ではなく、元の保存行・旧回答・取消と訂正の全履歴を照合する。
function salonProtectedStores_(env,stores) {
  var blocked=new Set(), emails=new Map(), names=new Map();
  var remember=function (email) {
    var ids=emails.get(SalonAccountInput.normalizeEmail(email));
    if (ids) ids.forEach(function (id) {blocked.add(id);});
  };
  stores.forEach(function (s) {
    s.emails.forEach(function (email) {
      if (!emails.has(email)) emails.set(email,[]);
      emails.get(email).push(s.id);
    });
  });
  salonMaster_().config.all.forEach(function (s) {
    s.events.forEach(function (e) {names.set(e.name,s.id);});
  });
  var state=salonHistoryRecords_(env,function (v) {
    if (v[3]) blocked.add(v[3]);
    else if (names.has(v[4])) blocked.add(names.get(v[4]));
    else remember(v[2]);
  });
  state.rows.forEach(function (r) {if (r.storeId) blocked.add(r.storeId);});

  // トリガー処理待ちの原本も確認。既に別店へ照合済みの回答は現在の所属で読み替えない。
  var raw=env.response.getDataRange().getValues(), headers=raw[0];
  var nameColumn=headers.indexOf("店舗名"), emailColumn=headers.findIndex(function (h) {
    return /^(メールアドレス|email address)$/i.test(String(h).replace(/　/g," "));
  });
  var saved=new Set(state.rows.filter(function(r){return r.storeId && r.email;}).map(function(r){
    return JSON.stringify([r.email,Date.parse(r.submittedAt)]);
  }));
  raw.slice(1).forEach(function (r) {
    if (nameColumn>=0) {
      if (names.has(r[nameColumn])) blocked.add(names.get(r[nameColumn]));
      return;
    }
    var email=SalonAccountInput.normalizeEmail(r[emailColumn<0 ? 1 : emailColumn]);
    if (emails.has(email) && !saved.has(JSON.stringify([email,new Date(r[0]).getTime()]))) remember(email);
  });
  return blocked;
}

// Sheets APIの単一バッチでマスターと該当するA・C列のみを更新する。
// 行を物理移動しないので、店舗アカウントB2の配列数式と他店の登録位置を維持できる。
function salonBatchMaster_(master,rows,requests) {
  StoreTimeline.compile(rows);
  var current=salonMaster_(true);
  if (current.version!==master.version || current.id!==master.id) throw Error("店舗一覧が変更されました。");
  var expected=salonDigest_([STORE_HEADER_].concat(rows));
  var end=1+Math.max(rows.length,master.rows.length);
  if (end>master.sheet.getMaxRows()) master.sheet.insertRowsAfter(master.sheet.getMaxRows(),100);
  requests.push({updateCells:{
    range:{sheetId:Number(master.id),startRowIndex:1,endRowIndex:end,startColumnIndex:0,endColumnIndex:STORE_HEADER_.length},
    fields:"userEnteredValue",
    rows:rows.map(function (row) {
      return {values:row.map(function (v) {return {userEnteredValue:{stringValue:v}};})};
    })
  }});
  SpreadsheetApp.flush();
  master.props.setProperty(STORE_KEY_,JSON.stringify({id:master.id,digest:master.version,pending:expected}));
  // 応答喪失時は再送しない。次の取得で旧版または確定新版の照合値が合う場合だけ続行。
  storeCache_=null;
  Sheets.Spreadsheets.batchUpdate({requests:requests},master.sheet.getParent().getId());
  master.props.setProperty(STORE_KEY_,JSON.stringify({id:master.id,digest:expected}));
}

function salonDeleteStore_(master,request) {
  var commit=request.action==="delete";
  var keys=commit ? "action,confirmation,id,snapshot,version" : "action,id,snapshot,version";
  var conflict={saved:false,message:"登録内容が変わりました。一覧を再取得して確認してください。"};
  if (Array.isArray(request) || Object.keys(request).sort().join()!==keys ||
      Object.keys(request).some(function(k){return typeof request[k]!=="string";}) ||
      request.version!==salonEditorVersion_(master) || !request.id) return conflict;
  var env=salonHistoryEnvironment_();
  var accounts=salonAccountState_(), id=request.id;
  var store=accounts.stores.find(function(s){return s.id===id;});
  if (!store || store.snapshot!==request.snapshot) return conflict;
  var today=SalonSheetAdapter.businessDateFromCell(new Date());
  var key="salon.deleteConfirmation";
  var confirmation=commit ? request.confirmation : Utilities.getUuid();
  var proof=salonDigest_(["店舗削除",id,today,request.version,store.snapshot,confirmation]);
  if (commit && (!confirmation || master.props.getProperty(key)!==proof)) return conflict;
  if (salonProtectedStores_(env,accounts.stores).has(id)) {
    return {saved:false,message:"回答履歴があるため削除できません。集計停止をご利用ください。"};
  }
  var entry=master.config.all.find(function (s) {return s.id===id;});
  if (!commit) {
    // 同じ管理者が別タブで次の確認を始めた場合は先の確認を無効にする。
    master.props.setProperty(key,proof);
    var at=master.config.at(id,today);
    return {confirmation:confirmation, name:at ? at.name : entry.name, emails:store.emails,
      historyCount:entry.events.length, start:entry.start, affectsPast:entry.start<=today};
  }
  var requests=[];
  accounts.rows.filter(function(r){return r.id===id;}).forEach(function (r) {
    [0,2].forEach(function (column) {
      requests.push({updateCells:{fields:"userEnteredValue",rows:[],range:{
        sheetId:accounts.sheet.getSheetId(),startRowIndex:r.number-1,endRowIndex:r.number,
        startColumnIndex:column,endColumnIndex:column+1
      }}});
    });
  });
  var keep=master.rows.filter(function (r) {return r[0]!==id;});
  master.props.deleteProperty(key);
  salonInvalidateStores_(env);
  var latest=salonAccountState_();
  if (!latest.stores.some(function(s){return s.id===id && s.snapshot===request.snapshot;})) return conflict;
  if (salonProtectedStores_(env,latest.stores).has(id)) return {saved:false,message:"回答が追加されたため削除できません。"};
  salonBatchMaster_(master,keep,requests);
  return {saved:true,id:id};
}
