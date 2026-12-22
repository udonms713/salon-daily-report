(function () {
  "use strict";
  var el = function (id) { return document.getElementById(id); };
  var dialog = el("historyDialog"), body = el("historyBody"), table = el("historyTable");
  var tip = el("historyNote");
  var end = el("historyEnd"), filter = el("historyFilter"), store = el("historyStore");
  var data, detail, pending, busy = false, fromAlerts = false;
  var detailVisible = false, backdropPress = null;
  var number = function (n) { return typeof n === "number" ? n.toLocaleString("ja-JP") : String(n); };
  function add(parent, tag, text, style) {
    var node = document.createElement(tag);
    node.textContent = text;
    if (style) node.className = style;
    parent.appendChild(node);
    return node;
  }
  function button(parent, label, fn, style) {
    var node = add(parent, "button", label, style);
    node.type = "button";
    node.addEventListener("click", function () { if (!busy) fn(); });
    return node;
  }
  function notice(id, text) {
    el(id).textContent = text;
    el(id).hidden = !text;
  }
  function call(write, request, success, failure) {
    if (busy) return;
    hideNote();
    busy = true;
    var controls = ["previousWeek","nextWeek","recentWeek","historyEnd","historyStore","historyFilter",
      "historyReload","csvOpen","csvCancel","csvDownload","csvStore","csvFormat","csvPeriod",
      "showAlerts","historyClose","historySave","dateCancel","historyBack","alertDate","historyTab","accountTab","reportTab","chatworkTab"];
    controls.forEach(function (id) { el(id).disabled = true; });
    var done = false;
    function finish(fn, value) {
      if (done) return;
      done = true;
      clearTimeout(timer);
      busy = false;
      controls.forEach(function (id) { el(id).disabled = false; });
      fn(value);
    }
    var timer = setTimeout(function () { finish(failure); }, 35000);
    try {
      var runner = google.script.run.withSuccessHandler(function (value) { finish(success, value); })
        .withFailureHandler(function () { finish(failure); });
      if (write === "csv") runner.exportHistoryCsv(request);
      else if (write === "plan") runner.previewBusinessDateChange(request);
      else if (write === "move") runner.saveBusinessDateChange(request);
      else if (write) runner.setResponseCancellation(request);
      else runner.getResponseHistory(request);
    } catch (error) { finish(failure); }
  }
  var csvDialog = el("csvDialog"), csvStart = el("csvStart"), csvEnd = el("csvEnd");
  function csvPeriod() {
    var period = el("csvPeriod").value;
    notice("csvNotice", "");
    csvStart.disabled = csvEnd.disabled = period !== "custom";
    if (period === "custom") return;
    if (period === "week") {
      csvStart.value = data.days[6].date;
      csvEnd.value = data.days[0].date;
      return;
    }
    var today = new Date(Date.now() + 9 * 3600000).toISOString().slice(0, 10);
    var first = today.slice(0, 7) + "-01";
    var last = new Date(Date.parse(first + "T00:00:00Z") - 86400000).toISOString().slice(0, 10);
    csvStart.value = period === "month" ? first : last.slice(0, 7) + "-01";
    csvEnd.value = period === "month" ? today : last;
  }
  function csvValid(date) {
    var value = new Date(date + "T00:00:00Z");
    return date >= "0001-01-01" && /^\d{4}-\d{2}-\d{2}$/.test(date) &&
      Number.isFinite(value.getTime()) && value.toISOString().slice(0, 10) === date;
  }
  el("csvOpen").addEventListener("click", function () {
    if (busy || !data || csvDialog.open) return;
    hideNote();
    el("csvFormat").value = "店舗別明細";
    el("csvPeriod").value = "week";
    var list = el("csvStore");
    list.replaceChildren();
    add(list, "option", "全店舗").value = "";
    data.stores.forEach(function (s) { add(list, "option", shortName(s)).value = s.id; });
    list.value = store.value;
    csvPeriod();
    csvDialog.showModal();
  });
  el("csvPeriod").addEventListener("change", csvPeriod);
  el("csvCancel").addEventListener("click", function () { if (!busy) csvDialog.close(); });
  csvDialog.addEventListener("cancel", function (e) { if (busy) e.preventDefault(); });
  csvDialog.addEventListener("click", function (e) {
    if (!busy && onBackdrop(e, csvDialog)) csvDialog.close();
  });
  el("csvDownload").addEventListener("click", function () {
    if (busy || !csvDialog.open) return;
    var request = { format:el("csvFormat").value, storeId:el("csvStore").value, start:csvStart.value, end:csvEnd.value };
    if (!csvValid(request.start) || !csvValid(request.end) || request.start > request.end) {
      notice("csvNotice", "開始日と終了日を確認してください。開始日は終了日以前の日付を指定してください。");
      return;
    }
    csvStart.disabled = csvEnd.disabled = true;
    notice("csvNotice", "CSVを作成中…");
    function failed() {
      csvPeriod();
      notice("csvNotice", "CSVを作成できませんでした。期間と通信状況を確認してください。");
    }
    call("csv", request, function (file) {
      csvPeriod();
      if (!file || (!file.csv && !file.message)) return failed();
      if (file.csv) {
        var link = document.createElement("a");
        try {
          link.href = URL.createObjectURL(new Blob([file.csv], {type:"text/csv;charset=utf-8"}));
          link.download = file.filename;
          document.body.appendChild(link);
          link.click();
        } catch (error) { return failed(); }
        finally {
          link.remove();
          if (link.href) setTimeout(function () { URL.revokeObjectURL(link.href); }, 30000);
        }
      }
      if (file.message) notice("csvNotice", file.message);
      else csvDialog.close();
    }, failed);
  });

  function shortName(s) {
    return StoreTimeline.shortName(s,data.stores);
  }
  function dayLabel(date) {
    var day = new Date(date + "T00:00:00Z");
    return (day.getUTCMonth() + 1) + "/" + day.getUTCDate() + "(" + "日月火水木金土"[day.getUTCDay()] + ")";
  }
  function move(n) {
    if (busy || !data) return;
    var date = new Date(Date.parse(data.days[0].date + "T00:00:00Z") + n * 86400000);
    load(date.toISOString().slice(0, 10));
  }
  function cellState(c) {
    if (!c || !Number.isSafeInteger(c.count) || typeof c.warning !== "boolean") return "invalid";
    if (c.state === "submitted" && c.count > 0 && Number.isSafeInteger(c.sales) && c.sales >= 0) {
      return c.warning ? "flagged" : "submitted";
    }
    if (c.sales == null && !c.warning) {
      if (c.state === "missing" && c.count === 0) return "missing";
      if (c.state === "cancelled" && c.count > 0) return "cancelled";
    }
    return "invalid";
  }
  function hideNote() {
    tip.hidden = true;
    tip.textContent = "";
  }
  function markNote(cell, text) {
    cell.setAttribute("data-has-note", "");
    cell.addEventListener("pointerenter", function (event) {
      if (event.pointerType !== "mouse" || busy || dialog.open) return;
      var rect = cell.getBoundingClientRect(), viewport = document.documentElement;
      var below = viewport.clientHeight - rect.bottom;
      tip.textContent = text;
      tip.style.maxHeight = Math.max(rect.top, below) - 8 + "px";
      tip.hidden = false;
      tip.scrollTop = 0;
      tip.style.left = Math.max(8, Math.min(rect.left, viewport.clientWidth - tip.offsetWidth - 8)) + "px";
      tip.style.top = (below >= rect.top ? rect.bottom : rect.top - tip.offsetHeight) + "px";
      // 長文のときだけ吹き出し内で続きをスクロールできるようにする。
      tip.style.pointerEvents = tip.scrollHeight > tip.clientHeight ? "auto" : "none";
    });
    cell.addEventListener("pointerleave", function (event) {
      if (event.relatedTarget !== tip) hideNote();
    });
  }
  function draw() {
    hideNote();
    if (!data) return;
    table.replaceChildren();
    var days = data.days;
    var head = add(add(table, "thead", ""), "tr", "");
    add(head, "th", "店舗名");
    days.forEach(function (d) { add(head, "th", dayLabel(d.date)).scope = "col"; });
    var rows = add(table, "tbody", ""), count = 0;
    data.stores.forEach(function (s, i) {
      if (store.value && s.id !== store.value) return;
      var states = days.map(function (d) { return cellState(d.cells[i]); });
      if (filter.value === "missing" && !states.includes("missing") && !states.includes("cancelled")) return;
      if (filter.value === "warning" && !states.includes("flagged")) return;
      count++;
      var row = add(rows, "tr", "");
      add(row, "th", shortName(s)).scope = "row";
      days.forEach(function (d, j) {
        var c = d.cells[i], style = states[j];
        if(c && c.state==="outside") {add(row,"td","対象外","outside");return;}
        if (style === "invalid") {
          add(row, "td", "データ異常", style);
          return;
        }
        var missing = style === "missing" || style === "cancelled";
        var label = missing ? (style === "cancelled" ? "除外済み" : "未提出") :
          (c.warning ? "⚠ " : "") + number(c.sales) + (c.count > 1 ? " ↺" : "");
        var displayName=c.name || s.name;
        if(displayName!==s.name) label=displayName+" "+label;
        var cell = add(row, "td", "", style);
        var action = button(cell, label, function () { openDetail(s.id, d.date, false); });
        if (c.dateAdjusted) action.setAttribute("data-adjusted", "");
        var note = d.notes && d.notes[s.id];
        var hasNote = !missing && typeof note === "string" && note.trim() !== "";
        if (hasNote) markNote(cell, displayName + "　営業日 " + d.date + "\n" + note);
        action.setAttribute("aria-label", displayName + " " + d.date + " " + (c.dateAdjusted ? "営業日訂正済み " : "") + (missing ? label :
          "提出済み " + number(c.sales) + "円" + (c.warning ? " 営業日要確認" : "") + (c.count > 1 ? " 訂正履歴あり" : "") +
          (hasNote ? " 連絡事項あり" : "")));
      });
    });
    el("historyScope").textContent = "表示 " + count + "/" + data.stores.length + "店舗" + (store.value || filter.value ? "（絞り込み中）" : "") +
      (days.every(function(d){return d.total===data.stores.length;}) ? "　合計は全"+data.stores.length+"店舗対象" : "　合計は各日の有効店舗が対象");
    var foot = add(table, "tfoot", "");
    [["提出店舗数","submitted"],["売上合計","salesYen"],["来店客数","visitors"],["当日キャンセル","sameDayCancellations"]].forEach(function (pair) {
      var tr = add(foot, "tr", "");
      add(tr, "th", pair[0]).scope = "row";
      days.forEach(function (d) {
        if (pair[1] === "submitted") add(tr, "td", d.submitted + "/" + d.total, d.submitted < d.total ? "missing" : "");
        else add(tr, "td", number(d.totals[pair[1]]));
      });
    });
  }
  function load(date, updated) {
    if (busy) return;
    var scroll = el("historyScroll"), left = scroll.scrollLeft, top = scroll.scrollTop;
    var same = data && data.days[0].date === date;
    notice("historyNotice", "履歴を取得中…");
    call(false, { end: date }, function (result) {
      data = result;
      end.value = data.days[0].date;
      el("period").textContent = data.days[6].date + " 〜 " + end.value;
      var previous = store.value;
      store.replaceChildren();
      add(store, "option", "全店舗").value = "";
      data.stores.forEach(function (s) { add(store, "option", shortName(s)).value = s.id; });
      store.value = previous;
      var warnings = data.alerts.filter(function (a) { return a.warning && !a.cancelled; }).length;
      el("showAlerts").textContent = "全期間の要確認 " + data.alerts.length + "件（営業日 " + warnings + "件）";
      draw();
      scroll.scrollLeft = same ? left : 0;
      scroll.scrollTop = same ? top : 0;
      notice("historyNotice", updated ? updated.message : "");
      if (updated) openDetail(detail.storeId, updated.movedTo || detail.date, fromAlerts, updated);
    }, function () {
      data = null;
      el("csvOpen").disabled = true;
      table.replaceChildren();
      el("period").textContent = el("historyScope").textContent = "";
      el("showAlerts").textContent = "全期間の要確認";
      if (dialog.open) dialog.close();
      notice("historyNotice", (updated ? updated.message : "") + "履歴を取得できません。再読み込みしてください。");
    });
  }
  function panel(title, back, save, dateMode) {
    editing = null;
    el("historyClose").hidden = !!dateMode;
    el("dateCancel").hidden = !dateMode;
    el("historySave").disabled = false;
    detailVisible = false;
    backdropPress = null;
    el("historyTitle").textContent = title;
    body.replaceChildren();
    dialog.scrollTop = 0;
    el("historyBack").hidden = !back;
    el("historySave").hidden = !save;
    el("alertDateLabel").hidden = true;
    notice("historyError", "");
    el("historyResult").replaceChildren();
    notice("historyResult", "");
    if (!dialog.open) dialog.showModal();
  }
  function nameOf(id) {
    return id ? data.stores.find(function (s) { return s.id === id; }).name : "店舗未確定（集計対象外）";
  }
  function alerts() {
    if (busy || !data) return;
    pending = null;
    panel("全期間の要確認", false, false);
    el("alertDateLabel").hidden = false;
    var list = data.alerts.filter(function (a) { return !el("alertDate").value || a.time.slice(0, 10) === el("alertDate").value; });
    if (!list.length) add(body, "p", "該当する回答はありません。");
    list.forEach(function (a) {
      button(body, (a.warning ? "⚠ 営業日要確認 " : "") + (a.storeName || nameOf(a.storeId)) + (a.cancelled ? " 除外済み" : "") +
        "　回答日時 " + a.time + " ／ 営業日 " + (a.date || "未入力"), function () { openDetail(a.storeId, a.date, true); }, "alert-row");
    });
  }
  function openDetail(id, date, alertsMode, updated) {
    if (busy) return;
    fromAlerts = alertsMode;
    pending = null;
    panel("回答詳細を取得中…", false, false);
    call(false, { storeId: id, date: date }, function (value) {
      detail = value;
      renderDetail();
      if (updated && updated.days) showDateResult(updated);
      else if (updated) notice("historyResult", updated.message);
    },
      function () { panel("回答詳細", false, false); notice("historyError", (updated ? updated.message : "") + "詳細を取得できません。一覧を再読み込みしてください。"); });
  }
  function title() { return (detail.storeName || nameOf(detail.storeId)) + "　営業日 " + (detail.date || "未入力"); }
  function renderDetail() {
    pending = null;
    panel(title(), fromAlerts, false);
    detailVisible = true;
    if (!detail.records.length) add(body, "p", "この店舗・営業日の回答はありません。");
    detail.records.forEach(function (r) {
      var section = add(body, "article", "");
      var state = r.cancelledAt ? "除外済み" : r.review ? "要確認・集計対象外" : r.selected ? "集計対象" : "訂正前";
      if (r.compared && !r.cancelledAt) state = r.selected ? "集計対象（本部選択）" : "比較で非採用";
      add(section, "strong", state + (r.warning ? "　⚠ 営業日要確認" : ""), r.selected ? "submitted" : "cancelled");
      if (r.warningReason) add(section, "p", r.warningReason, "warning");
      add(section, "p", "回答日時（日本時間） " + r.time + "\n" + (r.email || "メール記録なし"));
      add(section, "p", "売上 " + number(r.salesYen) + "円　来店 " + number(r.visitors) + "人　当日キャンセル " + number(r.sameDayCancellations) + "件");
      add(section, "p", "連絡事項　" + (r.notes || "なし"));
      if (r.review) add(section, "p", "要確認・集計対象外　" + r.reason);
      if (r.cancelledAt) add(section, "p", "除外日時 " + r.cancelledAt);
      dateDetails(section, r);
      button(section, r.cancelledAt ? "集計に戻す" : "集計から除外", function () { confirmRecord(r); });
    });
  }
  function dateDetails(section, r) {
    if (r.dateLog && r.dateLog.length) {
      add(section, "p", (r.dateStack.length ? "◆ 営業日訂正済み　" : "") +
        "元の営業日 " + r.originalDate + "　現在 " + r.businessDate);
      var log = add(section, "details", "");
      add(log, "summary", "営業日訂正履歴（" + r.dateLog.length + "件）");
      r.dateLog.slice().reverse().forEach(function (v) {
        add(log, "p", v.at + "　" + v.action + "\n" + v.from + " → " + v.to +
          (v.choice ? "\n" + v.choice : "") + (v.reason ? "\n理由　" + v.reason : ""));
      });
    }
    if (r.review) return;
    button(section, "営業日を訂正", function () { editDate(r, false); });
    if (r.dateStack && r.dateStack.length) {
      button(section, "営業日訂正を取り消す", function () { editDate(r, true); });
    }
  }
  var editing;
  function dateSubject(r) {
    add(body, "strong", detail.storeName || nameOf(detail.storeId));
    add(body, "p", "対象回答　" + r.time + "（日本時間）\n" + (r.email || "メール記録なし") +
      "　売上 " + number(r.salesYen) + "円\n変更前　" + detail.date);
    if (r.cancelledAt) add(body, "p", "除外済みのため、移動後も集計対象外です。", "notice");
  }
  function editDate(r, undo, draft) {
    panel(undo ? "営業日訂正を取り消す" : "営業日を訂正", false, true, true);
    detailVisible = true;
    dateSubject(r);
    var date = add(add(body, "label", "変更後の営業日"), "input", "");
    date.type = "date";
    date.value = undo ? r.dateStack[r.dateStack.length - 1].from : draft ? draft.to : "";
    date.disabled = undo;
    var reason = add(add(body, "label", "理由（任意）"), "textarea", "");
    reason.rows = 2;
    reason.maxLength = 1000;
    reason.value = draft ? draft.reason : "";
    editing = {record:r, undo:undo, date:date, reason:reason};
    el("historySave").textContent = "訂正内容を確認";
    el("historySave").className = "primary";
  }
  function checkDate() {
    var edit = editing, to = edit.date.value;
    var d = new Date(to + "T00:00:00Z");
    if (to.slice(0,4) === "0000" || !/^\d{4}-\d{2}-\d{2}$/.test(to) || !Number.isFinite(d.getTime()) || d.toISOString().slice(0,10) !== to || to === detail.date) {
      notice("historyError", "変更前とは異なる実在の営業日を選択してください。");
      return;
    }
    var request = {storeId:detail.storeId, date:detail.date, snapshot:detail.snapshot, id:edit.record.id,
      to:to, undo:edit.undo, reason:edit.reason.value};
    edit.date.disabled = edit.reason.disabled = true;
    call("plan", request, function (plan) {
      edit.request = request;
      edit.plan = plan;
      confirmDate(edit);
    }, function () {
      edit.date.disabled = edit.undo;
      edit.reason.disabled = false;
      notice("historyError", "訂正内容を確認できません。入力を確認し、回答が更新された場合は詳細を開き直してください。");
    });
  }
  function dateNotice(result, request) {
    var store = data.stores.find(function (s) { return s.id === request.storeId; });
    var sourceName=result.days[0].storeName, targetName=result.days[1].storeName;
    var name = sourceName && sourceName!==targetName ? sourceName+" → "+targetName :
      shortName(sourceName ? {name:sourceName} : store);
    var operation = request.undo ? "営業日の訂正を取り消しました" : "営業日を訂正しました";
    result.heading = operation + "（" + name + "）";
    result.message = name + "の" + operation + "。" + shortDate(request.date) + " → " + shortDate(request.to);
    result.days.forEach(function (day) {
      if (/要確認|失敗|設定不備|送信中|内容変更/.test(day.status)) {
        result.message += "　⚠ " + shortDate(day.date) + " " + day.status;
      }
    });
  }
  function showDateResult(result) {
    var box = el("historyResult");
    add(box, "strong", result.heading);
    var table = add(box, "table", "", "date-result");
    var head = add(add(table, "thead", ""), "tr", "");
    ["区分","営業日","集計対象","Chatwork"].forEach(function (text) { add(head, "th", text).scope = "col"; });
    var rows = add(table, "tbody", "");
    result.days.forEach(function (day, i) {
      var row = add(rows, "tr", "");
      add(row, "th", i ? "訂正先" : "訂正元").scope = "row";
      add(row, "td", shortDate(day.date));
      add(row, "td", salesText(day));
      statusBadge(add(row, "td", ""), day.status);
    });
    box.hidden = false;
  }

  function dateTable(parent, caption, left, right) {
    var table = add(parent, "table", "", "date-table");
    add(table, "caption", caption);
    var head = add(add(table, "thead", ""), "tr", "", "date-compare");
    ["項目",left,right].forEach(function (text) { add(head, "th", text).scope = "col"; });
    return table;
  }
  function dateRow(group, label) {
    var row = add(group, "tr", "", "date-compare");
    add(row, "th", label).scope = "row";
    return row;
  }
  function compareAnswers(current, edit, onSelect) {
    var moving = edit.record;
    var table = dateTable(body, "回答の比較", "既存回答（集計対象）", "訂正する回答");
    var rows = add(table, "tbody", "");
    [["回答日時","time"], ["売上金額","salesYen","円"], ["来店客数","visitors","人"],
      ["当日キャンセル","sameDayCancellations","件"], ["回答アカウント","email"], ["連絡事項","notes"]]
      .forEach(function (field) {
        var row = dateRow(rows, field[0]);
        var key = field[1], changed = field[2] && current[key] !== moving[key];
        [current,moving].forEach(function (r) {
          add(row, "td", field[2] ? number(r[key]) + field[2] : r[key] || "なし", changed ? "different" : "");
        });
      });
    var choice = dateRow(rows, "採用する回答");
    [current,moving].forEach(function (record, i) {
      var label = add(add(choice, "td", ""), "label", "", "date-option");
      var radio = add(label, "input", "");
      radio.type = "radio";
      radio.name = "dateWinner";
      radio.checked = false;
      radio.value = record.id;
      add(label, "span", i ? "訂正する回答を採用" : "既存回答を採用");
      radio.addEventListener("change", function () {
        if (busy || !radio.checked) return;
        var option = edit.plan.options.find(function (v) { return v.choice === record.id; });
        table.setAttribute("data-selected", i ? "moving" : "existing");
        onSelect(option);
      });
    });
  }

  function salesText(day) {
    return day.selected ? number(day.selected.sales) + "円" : "未提出";
  }
  function statusBadge(parent, status) {
    var badge = add(parent, "span", status, "date-status");
    badge.setAttribute("data-status", status.split(" ")[0]);
  }
  function shortDate(date) { return date.slice(5).replace("-", "/"); }
  function showImpact(parent, before, after) {
    parent.replaceChildren();
    var table = dateTable(parent, "訂正による集計への影響",
      "訂正元 " + shortDate(after[0].date), "訂正先 " + shortDate(after[1].date));
    var group = add(table, "tbody", "");
    if (after[0].storeName!==after[1].storeName) {
      var names=dateRow(group,"店舗名");
      after.forEach(function (day) {add(names,"td",day.storeName);});
    }
    var metrics = [
      ["対象店舗の売上", function (d) { return d.selected ? salesText(d) : "未提出（集計対象なし）"; }],
      ["提出店舗数", function (d) { return d.submitted + "/" + d.total + "店舗"; }],
      ["全店売上合計", function (d) { return number(d.totals.salesYen) + "円"; }],
      ["来店客数", function (d) { return number(d.totals.visitors) + "人"; }],
      ["当日キャンセル", function (d) { return number(d.totals.sameDayCancellations) + "件"; }]
    ];
    metrics.forEach(function (metric, index) {
      var row = dateRow(group, metric[0]);
      after.forEach(function (day, i) {
        var old = metric[1](before[i]), next = metric[1](day);
        var cell = add(row, "td", "");
        if (old !== next) {
          add(cell, "span", old + " → ", "date-before");
          add(cell, "b", next, "date-after");
        } else add(cell, "span", next);
        if (index !== 0) return;
        var prev = before[i].selected, item = day.selected;
        if (!item) return;
        if (prev && prev.id === item.id) add(cell, "small", "集計対象は変更なし", "date-explanation");
        else add(cell, "small", (!i && prev ? "以前の回答を再採用" : "採用") + "　" + item.time, "date-explanation");
      });
    });
    var chat = dateRow(group, "Chatwork");
    after.forEach(function (day, i) {
      var cell = add(chat, "td", "");
      if (before[i].status !== day.status) add(cell, "span", before[i].status + " → ", "date-before");
      statusBadge(cell, day.status);
      if (day.sent && day.digest !== before[i].digest) {
        add(cell, "small", "送信済みの日報に影響します。" +
          (day.changed && day.status !== "送信後に内容変更あり" ? "（送信後に内容変更あり）" : ""), "date-alert");
      }
    });
  }

  function confirmDate(edit) {
    var plan = edit.plan, r = edit.record;
    panel(edit.undo ? "営業日訂正の取り消しを確認" : "営業日訂正の確認", !edit.undo, true, true);
    detailVisible = true;
    editing = edit;
    var header = add(body, "div", "", "date-heading");
    add(header, "h3", detail.storeName || nameOf(detail.storeId));
    add(header, "b", detail.date.replace(/-/g, "/") + " → " + edit.request.to.replace(/-/g, "/"));
    add(body, "p", "対象回答　" + r.time + "（日本時間）　" + (r.email || "メール記録なし") + "　" + number(r.salesYen) + "円");
    if (edit.request.reason) add(body, "p", "訂正理由　" + edit.request.reason);
    if (r.cancelledAt) add(body, "p", "除外済みのため、移動後も集計対象外です。", "notice");
    if (plan.future || plan.warning) add(body, "p", (plan.future ? "本日（日本時間）より未来の営業日です。日付を確認してください。\n" : "") + plan.warning, "warning");
    var save = el("historySave");
    save.className = "primary";
    save.textContent = edit.undo ? "訂正を取り消す" : "訂正する";
    var existing = plan.records.find(function (v) { return v.selected; });
    var compare = plan.options.length > 1;
    var impact;
    save.disabled = compare;
    if (compare) {
      compareAnswers(existing, edit, function (option) {
        edit.option = option;
        showImpact(impact, plan.before, option.after);
        save.disabled = false;
      });
      add(body, "p", "採用する回答を選択してください。どちらを選んでも営業日は移動し、両方の回答が残ります。", "date-hint");
    } else edit.option = plan.options[0];
    var others = plan.records.filter(function (v) { return !compare || !v.selected; });
    if (others.length) {
      var info = add(body, "details", "");
      add(info, "summary", "訂正先の" + (compare ? "その他の" : "") + "回答履歴（" + others.length + "件）");
      others.forEach(function (v) {
        add(info, "p", v.time + "　" + (v.cancelledAt ? "除外済み" : v.selected ? "集計対象" : "非採用") +
          "\n" + number(v.salesYen) + "円　" + v.visitors + "人　当日キャンセル" + v.sameDayCancellations +
          "件\n" + (v.email || "メール記録なし") + "\n" + (v.notes || "連絡事項なし"));
      });
    }
    impact = add(body, "div", "");
    impact.setAttribute("aria-live","polite");
    if (edit.option) showImpact(impact, plan.before, edit.option.after);
    add(body, "p", "元の回答は削除されません。Chatworkへの送信は行いません。");
  }
  function confirmRecord(r) {
    pending = r;
    var action = r.cancelledAt ? "集計に戻す" : "集計から除外";
    panel(r.cancelledAt ? "集計に戻しますか？" : "集計から除外しますか？", true, true);
    add(body, "strong", title());
    add(body, "p", "回答日時（日本時間） " + r.time + "\n" + (r.email || "メール記録なし") +
      "\n対象回答の売上 " + number(r.salesYen) + "円");
    var before = detail.records.find(function (item) { return item.selected; });
    // 採用の判定はサーバー側で実施済み。同額の別回答もIDで区別する。
    var after = r.next && detail.records.find(function (item) { return item.id === r.next.id; });
    function summary(item) {
      if (r.review) return "要確認・集計対象外（計上なし）";
      if (!item) return "未提出（集計対象なし）";
      return "回答日時 " + item.time + (item.email ? "\n" + item.email : "") + "　売上 " + number(item.salesYen) + "円";
    }
    var effect;
    if (r.review) effect = "店舗未確定のため、操作後も集計には含まれません。";
    else if (!after) effect = "すべての回答が除外済みになり、未提出扱いになります。";
    else if (before && before.id === after.id && (r.compared || before.compared)) effect = "本部の選択により、集計結果は変わりません。";
    else if (before && before.id === after.id) effect = "より新しい有効な回答があるため、集計結果は変わりません。";
    else if (r.choice || (before && before.choice) || after.choice) effect = "本部の採用指定と有効な回答に基づき、集計対象が変わります。";
    else if (r.cancelledAt) effect = "元の回答日時に基づき、この回答が集計対象になります。";
    else effect = "直前の有効な回答が集計対象になります。";
    add(body, "p", "操作前の集計対象\n" + summary(before) + "\n\n操作後の集計対象\n" + summary(after) + "\n\n" + effect, "notice");
    add(body, "p", "元のGoogleフォーム回答は削除されません。");
    el("historySave").textContent = action;
    el("historySave").className = r.cancelledAt ? "primary" : "primary cancel";
  }
  function save() {
    if (busy || el("historySave").disabled) return;
    var move = editing;
    if (move && !move.plan) return checkDate();
    if (move ? !move.option : !pending) return;
    if (move) {
      body.replaceChildren();
      notice("historyResult", "訂正を保存中…");
    }
    var request = move ? Object.assign({},move.request,{confirmation:move.plan.confirmation, choice:move.option.choice}) : { storeId: detail.storeId, date: detail.date, id: pending.id, cancel: !pending.cancelledAt, snapshot: detail.snapshot };
    function uncertain(message) {
      pending = null;
      panel("保存結果の確認", false, false);
      data = null;
      el("csvOpen").disabled = true;
      table.replaceChildren();
      el("historyScope").textContent = el("period").textContent = "";
      el("showAlerts").textContent = "全期間の要確認";
      notice("historyError", message);
      notice("historyNotice", message);
      window.reloadSalonReport();
    }
    window.invalidateSalonReport();
    call(move ? "move" : true, request, function (result) {
      if (!result.saved) { uncertain(result.message); return; }
      pending = null;
      if (move) {
        result.movedTo = request.to;
        if (result.days) dateNotice(result, request);
      }
      panel("保存しました", false, false);
      window.reloadSalonReport();
      load(end.value, result);
    }, function () { uncertain("保存結果を確認できません。再送せず、閉じて再読み込みしてください。"); });
  }
  tip.addEventListener("pointerleave", hideNote);
  el("historyScroll").addEventListener("scroll", hideNote);
  window.addEventListener("scroll", hideNote);
  window.addEventListener("resize", hideNote);
  window.addEventListener("keydown", function (event) { if (event.key === "Escape") hideNote(); });
  el("previousWeek").addEventListener("click", function () { move(-7); });
  el("nextWeek").addEventListener("click", function () { move(7); });
  el("recentWeek").addEventListener("click", function () { load(""); });
  el("historyReload").addEventListener("click", function () { load(end.value); });
  end.addEventListener("change", function () {
    if (end.value) load(end.value);
    else if (data) end.value = data.days[0].date;
  });
  store.addEventListener("change", draw);
  filter.addEventListener("change", draw);
  el("showAlerts").addEventListener("click", alerts);
  el("alertDate").addEventListener("change", alerts);
  el("dateCancel").addEventListener("click", function () { if (!busy) renderDetail(); });
  el("historyBack").addEventListener("click", function () {
    if (busy) return;
    if (editing) editDate(editing.record, editing.undo, editing.request);
    else if (pending) renderDetail();
    else alerts();
  });
  el("historySave").addEventListener("click", function (event) {
    // 入力と確定で同じボタンを使うため、確認直後のダブルクリックを引き継がない。
    if (editing && event && event.detail > 1) return;
    save();
  });
  function closeHistory() {
    if (busy) return;
    pending = null;
    backdropPress = null;
    dialog.close();
  }
  // 背景も内部の余白もイベントの対象が dialog になるため、座標も照合する。
  function onBackdrop(event, modal) {
    modal = modal || dialog;
    if (event.target !== modal || !modal.open) return false;
    var rect = modal.getBoundingClientRect();
    return event.clientX < rect.left || event.clientX > rect.right ||
      event.clientY < rect.top || event.clientY > rect.bottom;
  }
  function trackPress(event) {
    if (!backdropPress) return;
    if (event.pointerId !== backdropPress.id || !onBackdrop(event) ||
        Math.hypot(event.clientX - backdropPress.x, event.clientY - backdropPress.y) > 8) {
      backdropPress = null;
    } else if (event.type === "pointerup") {
      backdropPress.released = true;
    }
  }
  el("historyClose").addEventListener("click", closeHistory);
  dialog.addEventListener("pointerdown", function (event) {
    backdropPress = detailVisible && !busy && event.isPrimary && event.button === 0 && onBackdrop(event)
      ? { id: event.pointerId, x: event.clientX, y: event.clientY } : null;
  });
  dialog.addEventListener("pointermove", trackPress);
  dialog.addEventListener("pointerup", trackPress);
  dialog.addEventListener("pointercancel", function () { backdropPress = null; });
  dialog.addEventListener("scroll", function () { backdropPress = null; });
  // pointerup では閉じず、背後の一覧が操作されないよう click を受け取ってから閉じる。
  dialog.addEventListener("click", function (event) {
    var press = backdropPress;
    backdropPress = null;
    if (!press || !press.released || !detailVisible || busy || !onBackdrop(event)) return;
    event.preventDefault();
    event.stopPropagation();
    closeHistory();
  });
  dialog.addEventListener("cancel", function (e) { if (busy) e.preventDefault(); else pending = null; });
  window.openSalonHistory = function () { load(end.value); };
})();
