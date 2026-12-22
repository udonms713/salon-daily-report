// 履歴を一括で読み、営業日訂正適用後のデータを日ごとにまとめる。
// 採用・除外・手動選択・連絡事項は回答履歴と同じ日報集計結果を使う。
function salonCsvDays_(rows, start, end, stores) {
  var ids = new Set(stores.map(function (s) { return s.id; }));
  var groups = new Map();
  rows.forEach(function (r) {
    if (r.review || !ids.has(r.storeId) || r.businessDate < start || r.businessDate > end) return;
    if (!groups.has(r.businessDate)) groups.set(r.businessDate, []);
    groups.get(r.businessDate).push(r);
  });
  var days = [];
  var last = Date.parse(end + "T00:00:00Z");
  for (var t = Date.parse(start + "T00:00:00Z"); t <= last; t += 86400000) {
    var date = new Date(t).toISOString().slice(0, 10);
    var group = groups.get(date) || [];
    var active=salonStoresOn_(date).filter(function (s) {return ids.has(s.id);});
    var result = SalonDailyReport.aggregateDailyReports({stores:active, targetDate:date,
      submissions:salonDateCandidates_(group,date)});
    var selected = new Map(result.selectedSubmissions.map(function (r) { return [r.storeId, r]; }));
    var adjusted = new Set(group.filter(function (r) { return r.dateStack && r.dateStack.length; })
      .map(function (r) { return r.id; }));
    days.push({date:date,stores:active, totals:result.totals, selected:selected, contacts:result.contacts,
      adjusted:adjusted, answered:new Set(group.map(function (r) { return r.storeId; }))});
  }
  return days;
}

function salonCsvMonthly_(days, stores) {
  var months = [], month;
  days.forEach(function (day) {
    var key = day.date.slice(0, 7);
    if (!month || month.key !== key) {
      month = {key:key, start:day.date, stores:stores.map(function (store) {
        return {store:store, eligible:false, count:0, salesYen:0, visitors:0, sameDayCancellations:0};
      })};
      months.push(month);
    }
    month.end = day.date;
    var eligible=new Map(day.stores.map(function (s) {return [s.id,s];}));
    month.stores.forEach(function (total) {
      if (!eligible.has(total.store.id)) return;
      total.eligible=true;
      total.store=eligible.get(total.store.id);
      var r = day.selected.get(total.store.id);
      if (!r) return;
      total.count++;
      ["salesYen","visitors","sameDayCancellations"].forEach(function (field) {
        total[field] += r[field];
        if (!Number.isSafeInteger(total[field])) throw new Error("月別合計が集計範囲を超えました。");
      });
    });
  });
  return months;
}

function salonCsvContacts_(days) {
  var list = [];
  days.forEach(function (day) {
    day.contacts.forEach(function (contact) {
      list.push({date:day.date, storeId:contact.storeId, storeName:contact.storeName,
        submittedAt:day.selected.get(contact.storeId).submittedAt, text:contact.text});
    });
  });
  return list;
}

function salonCsvTotals_(t) {
  return [t.salesYen, t.visitors, t.sameDayCancellations, t.visitors ? Math.round(t.salesYen / t.visitors) : ""];
}

function salonCsvRows_(format, days, stores) {
  var rows = [];
  if (format === "店舗別明細") {
    rows.push(["営業日","店舗ID","店舗名","提出状態","売上金額（税込）","来店客数","当日キャンセル件数",
      "本部への連絡事項","回答日時","営業日要確認","営業日訂正の有無"]);
    days.forEach(function (day) {
      day.stores.forEach(function (s) {
        var r = day.selected.get(s.id);
        var fields = r ? ["提出済み", r.salesYen, r.visitors, r.sameDayCancellations, r.notes,
          salonHistoryTime_(r.submittedAt), salonHistoryWarning_(r) ? "要確認" : "なし", day.adjusted.has(r.id) ? "あり" : "なし"]
          : [day.answered.has(s.id) ? "除外済み" : "未提出", "", "", "", "", "", "", ""];
        rows.push([day.date, s.id, s.name].concat(fields));
      });
    });
  } else if (format === "日別集計") {
    rows.push(["営業日","対象店舗数","提出店舗数","未提出店舗数","売上金額合計（税込）","来店客数合計","当日キャンセル件数合計","客単価"]);
    days.forEach(function (day) {
      rows.push([day.date, day.stores.length, day.selected.size, day.stores.length - day.selected.size].concat(salonCsvTotals_(day.totals)));
    });
  } else if (format === "月別集計") {
    rows.push(["対象年月","店舗ID","店舗名","集計開始日","集計終了日","提出日数","売上金額合計（税込）","来店客数合計","当日キャンセル件数合計","客単価"]);
    salonCsvMonthly_(days, stores).forEach(function (month) {
      month.stores.forEach(function (t) {
        if (!t.eligible) return;
        rows.push([month.key,t.store.id,t.store.name,month.start,month.end,t.count].concat(salonCsvTotals_(t)));
      });
    });
  } else {
    rows.push(["営業日","店舗ID","店舗名","回答日時","連絡事項"]);
    salonCsvContacts_(days).forEach(function (entry) {
      rows.push([entry.date,entry.storeId,entry.storeName,salonHistoryTime_(entry.submittedAt),entry.text]);
    });
  }
  return rows;
}

function salonCsvField_(value) {
  if (typeof value === "number") return String(value);
  var text = value.replace(/\r\n?|\n/g, "\r\n");
  // 引用符だけではExcelの数式解釈を止められない。先頭の制御文字・空白・不可視文字も考慮する。
  if (/^[\s\u200b-\u200f\u2060]*[=+\-@＝＋－＠\x00-\x1f\x7f-\x9f]/.test(text)) text = "'" + text;
  return /[",\r\n]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text;
}

function exportHistoryCsv(request) {
  if (!request || Object.keys(request).sort().join() !== "end,format,start,storeId" ||
      !["店舗別明細","日別集計","月別集計","連絡事項一覧"].includes(request.format)) {
    throw new Error("CSVの出力条件を確認してください。");
  }
  var start = SalonDailyReport.validateBusinessDate(request.start);
  var end = SalonDailyReport.validateBusinessDate(request.end);
  if (start < "0001-01-01" || start > end) throw new Error("出力期間を確認してください。");
  return salonWithLock_(function () {
  var stores = salonMaster_().config.all.filter(function (s) { return request.storeId === "" || request.storeId === s.id; });
  if (!stores.length && request.storeId!=="") throw new Error("対象店舗を確認してください。");
  var records = salonHistoryRecords_(salonHistoryEnvironment_()).rows;
  var days = salonCsvDays_(records, start, end, stores);
  var rows = salonCsvRows_(request.format, days, stores);
  if (rows.length === 1) return {message:request.format==="連絡事項一覧" ? "指定期間・店舗に連絡事項はありません。" : "集計対象店舗なし"};
  var name = request.storeId ? "_" + StoreTimeline.shortName(salonMaster_().config.at(request.storeId,end)||{name:stores[0].original},salonMaster_().config.all).replace(/[\\/:*?"<>|\x00-\x1f]/g, "_") : "";
  return {
    filename:request.format + name + "_" + start.replace(/-/g, "") + "_" + end.replace(/-/g, "") + ".csv",
    csv:"\uFEFF" + rows.map(function (row) { return row.map(salonCsvField_).join(","); }).join("\r\n") + "\r\n",
    message:days.some(function (day) { return day.selected.size; }) ? "" : "指定期間・店舗の提出は0件です。"
  };
  });
}
