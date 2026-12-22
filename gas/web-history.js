/* 旧回答と照合時点の保存回答を読む。取消履歴は初回操作時だけ別シートに作る。 */
var SALON_HISTORY_NAME_ = "回答取消履歴";
var SALON_HISTORY_HEADERS_ = ["回答ID", "回答照合値", "操作", "操作日時"];

function salonHistoryRecords_(env, guard) {
  var master=salonMaster_().config;
  var legacyId = env.properties.getProperty(SALON_KEYS_.legacyResponse);
  var legacy = legacyId ? salonSheetById_(env.ss, legacyId) : env.response;
  var values = legacy.getDataRange().getValues();
  var rows = values[0].indexOf("店舗名") < 0 ? [] :
    SalonSheetAdapter.rowsToSubmissions(values, { stores: master.all.map(function (s) {return {id:s.id,name:s.original};}), sheetId: legacy.getSheetId() });
  var saved = env.saved.getDataRange().getValues();
  var accepted = SalonAccounts.savedRowsToSubmissions(saved, master.all);
  var columns = SalonAccounts.SAVED_HEADERS.map(function (name) { return saved[0].indexOf(name); });
  var byId = new Map(accepted.map(function (item) { return [item.id, item]; }));
  saved.slice(1).forEach(function (row) {
    if (row.every(function (v) { return v === "" || v == null; })) return;
    var v = columns.map(function (index) { return row[index]; });
    if (!v[0]) throw new Error("日報保存の回答IDがありません。");
    var id = "account:" + v[0];
    var item = byId.get(id);
    if (guard) guard(v);
    if (v[5] === "要確認") {
      // 正しい店舗が未確定のため、現在のアカウント表から推定しない。
      var date;
      try { date = SalonSheetAdapter.businessDateFromCell(v[7]); }
      catch (error) { date = String(v[7]); }
      item = { id: id, storeId: "", review: true, reason: String(v[6]), businessDate: date,
        submittedAt: SalonSheetAdapter.timestampFromCell(v[1]), salesYen: v[8], visitors: v[9],
        sameDayCancellations: v[10], notes: String(v[11]) };
    }
    item.email = String(v[2]);
    rows.push(item);
  });
  var index = new Map();
  rows.forEach(function (item, i) {
    if (index.has(item.id)) throw new Error("回答IDが重複しています。");
    index.set(item.id, item);
    item.order = i;
    item.cancelledAt = "";
    item.revision = 0;
  });
  var ledgerId = env.properties.getProperty(SALON_KEYS_.history);
  var sheet = ledgerId ? salonSheetById_(env.ss, ledgerId) : env.ss.getSheetByName(SALON_HISTORY_NAME_);
  if (sheet) {
    var log = sheet.getDataRange().getValues();
    if (!ledgerId || sheet.getName() !== SALON_HISTORY_NAME_ ||
        JSON.stringify(log[0]) !== JSON.stringify(SALON_HISTORY_HEADERS_)) {
      throw new Error("回答の除外履歴の設定を確認してください。");
    }
    log.slice(1).forEach(function (entry) {
      var item = index.get(entry[0]);
      if (!item || entry[1] !== salonHistoryKey_(item) ||
          entry[2] !== (item.cancelledAt ? "復元" : "取消") || !Number.isFinite(Date.parse(entry[3]))) {
        throw new Error("回答と除外履歴が一致しません。シートを確認してください。");
      }
      item.cancelledAt = entry[2] === "取消" ? entry[3] : "";
      item.revision++;
    });
  }
  return { rows: rows, sheet: sheet, dateSheet: salonDateLedger_(env, index) };
}

// 旧回答の行番号が同じでも、内容が変わっていれば別の回答に操作を適用しない。
function salonHistoryKey_(r) {
  return salonDigest_([r.id, r.storeId, r.originalDate || r.businessDate, r.submittedAt, r.email, r.salesYen,
    r.visitors, r.sameDayCancellations, r.notes, r.reason]);
}

function salonHistoryDay_(rows, date) {
  return SalonDailyReport.aggregateDailyReports({ stores: salonStoresOn_(date), label:salonMaster_().config.label(date), targetDate: date,
    submissions: salonDateCandidates_(rows, date) });
}

function salonHistoryWarning_(row) {
  // 回答時刻を日本の暦日に変換し、日付同士を同じ基準の午前0時で比較する。
  var sent = SalonSheetAdapter.businessDateFromCell(new Date(row.submittedAt));
  var business = row.businessDate;
  try { SalonDailyReport.validateBusinessDate(business); }
  catch (error) { return "営業日が未入力または不正です。入力内容を確認してください。"; }
  var days = (Date.parse(sent + "T00:00:00Z") - Date.parse(business + "T00:00:00Z")) / 86400000;
  if (days === 0 || days === 1) return "";
  return "回答日は" + sent.replace(/-/g, "/") + "ですが、営業日は" + business.replace(/-/g, "/") + "です。" +
    (days < 0 ? "未来の営業日が指定されています。" : "回答日の" + days + "日前が指定されています。");
}

function salonHistoryTime_(value) {
  return value ? Utilities.formatDate(new Date(value), SalonSheetAdapter.TIME_ZONE, "yyyy-MM-dd HH:mm:ss") : "";
}

function salonHistoryWeek_(rows, end) {
  var last = end === "" ? SalonDailyReport.getYesterdayInJapan() : SalonDailyReport.validateBusinessDate(end);
  var days = [];
  for (var i = 0; i < 7; i++) {
    var date = new Date(Date.parse(last + "T00:00:00Z") - i * 86400000).toISOString().slice(0, 10);
    var group = rows.filter(function (r) { return r.businessDate === date && !r.review; });
    var result = salonHistoryDay_(group, date);
    var cells = salonMaster_().config.all.map(function (store) {
      var at=salonMaster_().config.at(store.id,date);
      if (!at || !at.active) return {state:"outside",sales:null,count:0,warning:false};
      var records = group.filter(function (r) { return r.storeId === store.id; });
      var current = result.selectedSubmissions.find(function (r) { return r.storeId === store.id; });
      var warning = records.some(function (r) { return !r.cancelledAt && salonHistoryWarning_(r); });
      // 通信で null の項目が省略されても、採用結果を金額とは独立して伝える。
      var state = current ? "submitted" : records.length ? "cancelled" : "missing";
      var cell = { state: state, sales: current ? current.salesYen : null, count: records.length, warning: warning };
      if (at.name!==(salonMaster_().config.at(store.id,last)||{}).name) cell.name=at.name;
      if (records.some(function (r) { return r.dateStack && r.dateStack.length; })) cell.dateAdjusted = true;
      return cell;
    });
    // 日報本文と同じ採用済みの連絡事項だけを、店舗IDで参照できる形で渡す。
    var notes = {};
    result.contacts.forEach(function (contact) { notes[contact.storeId] = contact.text; });
    days.push({ date: date, cells: cells, total:result.totalStores, submitted: result.submittedCount, totals: result.totals, notes: notes });
  }
  var alerts = rows.filter(function (row) { return row.review || (!row.cancelledAt && salonHistoryWarning_(row)); })
    .map(function (r) { return { storeName:(salonMaster_().config.at(r.storeId,r.businessDate)||{}).name || "", storeId: r.storeId, date: r.businessDate, time: salonHistoryTime_(r.submittedAt),
      review: !!r.review, cancelled: !!r.cancelledAt, warning: !!salonHistoryWarning_(r) }; })
    .sort(function (a, b) { return b.time.localeCompare(a.time); });
  return { stores: salonMaster_().config.all.map(function (s) {
    var e=salonMaster_().config.at(s.id,last);
    return {id:s.id,name:e ? e.name : s.original};
  }), days: days, alerts: alerts };
}

function salonHistoryDetail_(rows, storeId, date) {
  var group = rows.filter(function (r) { return r.storeId === storeId && r.businessDate === date; });
  if (storeId) {
    if (!salonMaster_().config.all.some(function (s) { return s.id === storeId; })) throw new Error("店舗を確認してください。");
    SalonDailyReport.validateBusinessDate(date);
  } else if (storeId !== "" || !group.length) throw new Error("対象回答がありません。");
  var snapshot = salonDigest_([salonMaster_().version,storeId, date, group]);
  var current = storeId && salonHistoryDay_(group, date).selectedSubmissions[0];
  var preferred = current && group.some(function (r) { return r.choice === current.id; }) &&
    group.every(function (r) { return r.cancelledAt || r.choice === current.id; });
  var records = group.map(function (r) {
    // 操作後の採用回答も保存時と同じ判定。回答者メールと訂正前の連絡事項は詳細にだけ渡す。
    var changed = group.map(function (other) {
      return other === r ? Object.assign({}, r, { cancelledAt: r.cancelledAt ? "" : "取消" }) : other;
    });
    var next = storeId && salonHistoryDay_(changed, date).selectedSubmissions[0];
    var warningReason = salonHistoryWarning_(r);
    return Object.assign({}, r, { selected: !!current && current.id === r.id, compared: !!preferred && r.choice === current.id, warning: !!warningReason, warningReason: warningReason,
      time: salonHistoryTime_(r.submittedAt), cancelledAt: salonHistoryTime_(r.cancelledAt),
      next: next ? { id: next.id, time: salonHistoryTime_(next.submittedAt), sales: next.salesYen } : null });
  });
  records.sort(function (a, b) { return Date.parse(b.submittedAt) - Date.parse(a.submittedAt) || b.order - a.order; });
  return { storeName:(salonMaster_().config.at(storeId,date)||{}).name || "", storeId: storeId, date: date, snapshot: snapshot, records: records };
}

function salonHistoryEnvironment_() {
  var target = salonDailyTarget_();
  var props = PropertiesService.getScriptProperties();
  target.properties = props;
  target.saved = salonSheetById_(target.ss, props.getProperty(SALON_KEYS_.saved));
  target.response = salonSheetById_(target.ss, props.getProperty(SALON_KEYS_.responseSheet));
  return target;
}

function getResponseHistory(request) {
  return salonWithLock_(function () {
    var rows = salonHistoryRecords_(salonHistoryEnvironment_()).rows;
    if (request && Object.keys(request).sort().join() === "date,storeId") {
      return salonHistoryDetail_(rows, request.storeId, request.date);
    }
    if (!request || Object.keys(request).join() !== "end") throw new Error("表示期間を確認してください。");
    return salonHistoryWeek_(rows, request.end);
  });
}

function setResponseCancellation(request) {
  if (!request || Object.keys(request).sort().join() !== "cancel,date,id,snapshot,storeId" ||
      typeof request.cancel !== "boolean" || typeof request.id !== "string") {
    throw new Error("集計から除外する回答、または集計に戻す回答を確認してください。");
  }
  return salonWithLock_(function () {
    var env = salonHistoryEnvironment_();
    var state = salonHistoryRecords_(env);
    var detail = salonHistoryDetail_(state.rows, request.storeId, request.date);
    var item = detail.records.find(function (r) { return r.id === request.id; });
    if (!item || request.snapshot !== detail.snapshot || !!item.cancelledAt === request.cancel) {
      return { saved: false, message: "回答が更新されました。再読み込みしてから確認してください。" };
    }
    var sheet = state.sheet;
    if (!sheet) {
      sheet = env.ss.insertSheet(SALON_HISTORY_NAME_);
      sheet.getRange(1, 1, 1, 4).setValues([SALON_HISTORY_HEADERS_]);
      env.properties.setProperty(SALON_KEYS_.history, String(sheet.getSheetId()));
    }
    var row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(row - 1, 100);
    var preview = env.preview, previewDate;
    try { previewDate = SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()); }
    catch (error) { previewDate = null; }
    var refresh = !item.review && previewDate === request.date;
    // 書込途中や再集計失敗でも、過去の成功結果をコピー可能な状態に残さない。
    if (refresh) {
      salonDateChanged_(preview);
      SpreadsheetApp.flush();
    }
    sheet.getRange(row, 1, 1, 4).setNumberFormat("@").setValues([[
      item.id, salonHistoryKey_(item), request.cancel ? "取消" : "復元", new Date().toISOString()
    ]]);
    SpreadsheetApp.flush();
    var completed = request.cancel ? "集計から除外しました。" : "集計に戻しました。";
    if (refresh) {
      try {
        if (preview.getRange("C7").getValue() === true ||
            SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()) !== previewDate ||
            salonPreview_(env, previewDate, "手動再集計").cancelled) {
          return { saved: true, message: completed + "プレビューの再集計を確認してください。" };
        }
        SpreadsheetApp.flush();
      } catch (error) {
        return { saved: true, message: completed + "日報を再集計できません。プレビューを確認してください。" };
      }
    }
    return { saved: true, message: completed };
  });
}
