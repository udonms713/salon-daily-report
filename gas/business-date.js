// 回答原本と除外履歴は書き換えず、営業日の移動とその時点の採用判断を追記する。
var SALON_DATE_SHEET_ = "営業日訂正履歴";
var SALON_DATE_HEADERS_ = ["訂正管理ID","回答ID","回答照合値","店舗ID","回答日時（日本時間）","元の営業日",
  "変更前","変更後","操作日時（日本時間）","訂正理由（JSON文字列）","操作種別","採用回答ID","比較時の回答（JSON）","取り消す訂正ID"];

function salonDateLedger_(env, index) {
  var id = env.properties.getProperty(SALON_KEYS_.dates);
  var sheet = id ? salonSheetById_(env.ss, id) : env.ss.getSheetByName(SALON_DATE_SHEET_);
  if (!sheet) return null;
  var log = sheet.getDataRange().getValues();
  if (!id || sheet.getName() !== SALON_DATE_SHEET_ || JSON.stringify(log.shift()) !== JSON.stringify(SALON_DATE_HEADERS_)) {
    throw new Error("営業日訂正履歴の設定を確認してください。");
  }
  var ids = new Set();
  log.forEach(function (entry) {
    if (!entry[0] || ids.has(entry[0])) throw new Error("営業日訂正の管理IDを確認してください。");
    ids.add(entry[0]);
    salonApplyDateMove_(index, entry);
  });
  return sheet;
}

// 保存記録の再生と確定前の予測に同じ処理を使う。履歴の時刻順は追記順。
function salonApplyDateMove_(index, entry) {
  var r = index.get(entry[1]), undo = entry[10] === "取り消し";
  var reason = JSON.parse(entry[9]), members = JSON.parse(entry[12]);
  function requireValid(ok) { if (!ok) throw new Error("営業日訂正履歴と原本が一致しません。"); }
  requireValid(r && !r.review && salonHistoryKey_(r) === entry[2] && r.storeId === entry[3] &&
    salonHistoryTime_(r.submittedAt) === entry[4] && (r.originalDate || r.businessDate) === entry[5] &&
    r.businessDate === entry[6] && entry[7] !== entry[6] && Number.isFinite(Date.parse(entry[8])) &&
    typeof reason === "string" && Array.isArray(members));
  SalonDailyReport.validateBusinessDate(entry[7]);
  var stack = (r.dateStack || []).slice();
  if (undo) {
    var last = stack.pop();
    requireValid(last && last.id === entry[13] && last.from === entry[7]);
  } else {
    requireValid(entry[10] === "訂正" && !entry[13]);
    stack.push({id:entry[0], from:entry[6]});
  }
  r.originalDate = entry[5];
  r.businessDate = entry[7];
  r.dateStack = stack;
  r.dateLog = (r.dateLog || []).concat([{from:entry[6], to:entry[7], at:salonHistoryTime_(entry[8]),
    action:entry[10], reason:reason, choice:entry[11] ? (entry[11] === r.id ? "移動回答を採用" : "既存回答を採用") : ""}]);
  delete r.choice;
  if (entry[11]) {
    requireValid(members.length >= 2 && members.some(function (v) { return v[0] === r.id; }) &&
      members.some(function (v) { return v[0] === entry[11]; }));
    members.forEach(function (v) {
      var member = index.get(v[0]);
      requireValid(member && member.businessDate === r.businessDate && member.storeId === r.storeId &&
        salonHistoryKey_(member) === v[1]);
      member.choice = entry[11];
    });
  } else requireValid(members.length === 0);
}

// 新たな有効回答があれば通常の最新優先。指定回答が不在・除外中でも残りから選び直す。
function salonDateCandidates_(rows, date) {
  var active = rows.filter(function (r) { return !r.review && !r.cancelledAt && r.businessDate === date; });
  var choices = new Map();
  active.forEach(function (r) {
    if (r.choice === r.id) choices.set(r.storeId, r.id);
  });
  active.forEach(function (r) {
    if (choices.get(r.storeId) !== r.choice) choices.delete(r.storeId);
  });
  return active.filter(function (r) { return !choices.has(r.storeId) || choices.get(r.storeId) === r.id; });
}

function salonDateImpact_(env, result, storeId, room, history) {
  var date = result.targetDate;
  var current = result.selectedSubmissions.find(function (r) { return r.storeId === storeId; });
  var report = SalonDailyReport.formatReport(result);
  var send = salonSendStatus_(env.ss, {businessDate:date, report:report}, room, history);
  return { date:date, storeName:salonMaster_().config.at(storeId,date).name, total:result.totalStores, submitted:result.submittedCount, totals:result.totals,
    selected:current ? {id:current.id, time:salonHistoryTime_(current.submittedAt), sales:current.salesYen} : null,
    status:send.status, sent:!!send.previous, changed:!!send.correction, digest:salonDigest_(report) };
}

function salonDatePlan_(env, request, commit) {
  var keys = "date,id,reason,snapshot,storeId,to,undo";
  if (commit) keys = "choice,confirmation," + keys;
  if (!request || Object.keys(request).sort().join() !== keys || typeof request.id !== "string" ||
      !request.storeId || typeof request.undo !== "boolean" || typeof request.reason !== "string" ||
      request.reason.length > 1000 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(request.reason)) {
    throw new Error("訂正内容を確認してください。");
  }
  SalonDailyReport.validateBusinessDate(request.to);
  if (request.to.slice(0,4) === "0000") throw new Error("営業日を確認してください。");
  var state = salonHistoryRecords_(env);
  var source = salonHistoryDetail_(state.rows, request.storeId, request.date);
  var row = state.rows.find(function (r) { return r.id === request.id && r.storeId === request.storeId && r.businessDate === request.date; });
  var last = row && row.dateStack && row.dateStack[row.dateStack.length - 1];
  if (!row || row.review || source.snapshot !== request.snapshot || request.date === request.to ||
      (request.undo && (!last || last.from !== request.to))) throw new Error("営業日か回答が変わりました。詳細を開き直してください。");
  var eligible=salonMaster_().config.at(request.storeId,request.to);
  if (!eligible || !eligible.active) throw Error("変更先は店舗の集計対象外です。");
  var dest = salonHistoryDetail_(state.rows, row.storeId, request.to);
  var existing = dest.records.find(function (r) { return r.selected; });
  var compare = !row.cancelledAt && !!existing;
  var dates = [request.date, request.to];
  var rows = state.rows.filter(function (r) { return dates.includes(r.businessDate); });
  var room = env.properties.getProperty("CHATWORK_ROOM_ID");
  var ledger = salonSendRows_(env.ss);
  // 台帳不明時も訂正は可能。確認値に送信状態を含め、復旧などで変わったら再確認する。
  var history = ledger.error ? ledger : { id:ledger.id, rows:ledger.rows.filter(function (v) {
    return dates.includes(v[1]) && String(v[3]) === room;
  }) };
  var values = env.preview.getRange("B4:C8").getValues();
  var today = SalonSheetAdapter.businessDateFromCell(new Date());
  var confirmation = salonDigest_([request.id, dates, request.undo, request.reason, rows, room, history, today, salonWebSnapshot_(values)]);
  var choices = compare ? [existing.id, row.id] : [""];
  if (commit && (confirmation !== request.confirmation || !choices.includes(request.choice))) {
    throw new Error("候補・集計・送信状態が変わりました。内容を再確認してください。");
  }
  var members = compare ? rows.filter(function (r) {
    return r.storeId === row.storeId && (r.businessDate === request.to || r.id === row.id);
  }).map(function (r) { return [r.id, salonHistoryKey_(r)]; }) : [];
  // 理由は引用符で始まるJSON文字列。先頭の = や改行、引用符も原文のまま往復させる。
  var entry = [commit ? Utilities.getUuid() : "preview", row.id, salonHistoryKey_(row), row.storeId,
    salonHistoryTime_(row.submittedAt), row.originalDate || row.businessDate, request.date, request.to,
    salonHistoryTime_(new Date()).replace(" ", "T") + "+09:00",
    JSON.stringify(request.reason), request.undo ? "取り消し" : "訂正", commit ? request.choice : "",
    JSON.stringify(members), request.undo ? last.id : ""];
  var previewDate;
  try { previewDate = SalonSheetAdapter.businessDateFromCell(values[0][1]); } catch (_) { previewDate = ""; }
  if (dates.includes(previewDate) && values[3][1] === true) throw new Error("再集計の終了後に確認してください。");
  if (commit) return {entry:entry, sheet:state.dateSheet, refresh:dates.includes(previewDate) ? previewDate : ""};
  function impacts(group) {
    return dates.map(function (day) { return salonDateImpact_(env, salonHistoryDay_(group, day), row.storeId, room, history); });
  }
  var options = choices.map(function (choice) {
    var copy = rows.map(function (r) { return Object.assign({}, r); });
    entry[11] = choice;
    salonApplyDateMove_(new Map(copy.map(function (r) { return [r.id,r]; })), entry);
    return {choice:choice, after:impacts(copy)};
  });
  return { confirmation:confirmation, before:impacts(rows), options:options, records:dest.records,
    future:request.to > today, warning:salonHistoryWarning_(Object.assign({},row,{businessDate:request.to})) };
}

function previewBusinessDateChange(request) {
  return salonWithLock_(function () { return salonDatePlan_(salonHistoryEnvironment_(), request, false); });
}

function saveBusinessDateChange(request) {
  return salonWithLock_(function () {
    var env = salonHistoryEnvironment_(), plan;
    try { plan = salonDatePlan_(env, request, true); }
    catch (_) { return {saved:false, message:"回答・集計・送信状態を再確認してください。訂正は保存していません。"}; }
    var sheet = plan.sheet, preview = env.preview;
    if (!sheet) {
      sheet = env.ss.insertSheet(SALON_DATE_SHEET_);
      sheet.getRange(1,1,1,SALON_DATE_HEADERS_.length).setValues([SALON_DATE_HEADERS_]);
      env.properties.setProperty(SALON_KEYS_.dates, String(sheet.getSheetId()));
    }
    var n = sheet.getLastRow() + 1;
    if (n > sheet.getMaxRows()) sheet.insertRowsAfter(n - 1, 100);
    if (plan.refresh) {
      if (preview.getRange("C7").getValue() === true ||
          SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()) !== plan.refresh) {
        return {saved:false, message:"営業日が変更されました。再確認してください。"};
      }
      salonDateChanged_(preview);
      SpreadsheetApp.flush();
    }
    // setValues だけでは確定とみなさない。ここで失敗した場合は再送せず、結果不明を通知する。
    try {
      var range = sheet.getRange(n,1,1,plan.entry.length);
      range.setNumberFormat("@").setValues([plan.entry]);
      SpreadsheetApp.flush();
      if (JSON.stringify(range.getValues()[0]) !== JSON.stringify(plan.entry)) throw new Error("照合不一致");
    } catch (_) {
      throw new Error("営業日訂正の保存結果を確認できません。再操作せず履歴を確認してください。");
    }
    var message = request.undo ? "営業日の訂正を取り消しました。" : "営業日を訂正しました。";
    try {
      var rows = salonHistoryRecords_(env).rows;
      var room = env.properties.getProperty("CHATWORK_ROOM_ID"), history = salonSendRows_(env.ss);
      var selectedDay;
      var days = [request.date, request.to].map(function (date) {
        var result = salonHistoryDay_(rows, date);
        if (date === plan.refresh) selectedDay = result;
        return salonDateImpact_(env, result, request.storeId, room, history);
      });
      // 保存枠は一つ。対象外のC4には触れず、両日の結果は履歴と操作結果にも返す。
      if (plan.refresh) {
        if (preview.getRange("C7").getValue() === true ||
            SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()) !== plan.refresh ||
            salonPreview_(env, plan.refresh, "手動再集計", selectedDay).cancelled) throw new Error("再集計中断");
        SpreadsheetApp.flush();
      }
      return {saved:true, days:days, message:message + days.map(function (d) {
        return d.date + "　" + (d.selected ? d.selected.sales.toLocaleString("ja-JP") + "円" : "未提出") + "・" + d.status;
      }).join(" ／ ")};
    } catch (_) {
      return {saved:true, message:message + "両日の再集計を確認できません。再訂正せず日報を確認してください。"};
    }
  });
}
