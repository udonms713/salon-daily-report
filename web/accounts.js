(function () {
  "use strict";
  var el = function (id) { return document.getElementById(id); };
  var dialog = el("accountDialog"), input = el("accountEmail"), list = el("storeList");
  var stores = [], draft = null, busy = false, sequence = 0;
  var pendingDraft = null;
  var draftKey = "salon.accountDraft." + location.pathname;

  function message(id, text, error) {
    var node = el(id);
    node.textContent = text;
    node.hidden = !text;
    node.setAttribute("data-error", String(!!error));
  }

  function selectPage(accounts, history, chatwork) {
    if (masterDialog.open || draft || busy || el("historyDialog").open || el("historyTab").disabled) return;
    if (el("cwDetail").open || el("cwConfirm").open) return;
    var report = !accounts && !history && !chatwork;
    el("chatworkPage").hidden = !chatwork;
    el("chatworkTab").setAttribute("aria-pressed", String(!!chatwork));
    if (chatwork) window.openChatwork();
    var returning = report && el("reportPage").hidden;
    el("reportPage").hidden = !report;
    el("historyPage").hidden = !history;
    el("historyTab").setAttribute("aria-pressed", String(!!history));
    el("accountPage").hidden = !accounts;
    el("accountTab").setAttribute("aria-pressed", String(accounts));
    el("reportTab").setAttribute("aria-pressed", String(report));
    if (returning) window.reloadSalonReport();
    if (history) window.openSalonHistory();
    if (accounts) reload(false);
  }

  function setBusy(value) {
    busy = value;
    ["storeNew","titleEdit","storeFilter","masterCancel","masterBack","masterConfirm","masterSave","masterRefresh","accountReload", "chatworkTab", "reportTab", "accountTab", "historyTab", "accountSave", "accountBack", "accountCancel", "accountConfirm", "accountRefresh"]
      .forEach(function (id) { el(id).disabled = value; });
  }

  // 同じ通信で成功・失敗・タイムアウトを一度だけ処理。保存は自動再送しない。
  function call(request, success, failure) {
    var current = ++sequence;
    setBusy(true);
    var timer = setTimeout(function () { finish(failure); }, 35000);
    function finish(callback, result) {
      if (current !== sequence) return;
      ++sequence;
      clearTimeout(timer);
      setBusy(false);
      callback(result);
    }
    try {
      var runner = google.script.run.withSuccessHandler(function (data) { finish(success, data); })
        .withFailureHandler(function () { finish(failure); });
      if (request && request.version) runner.saveStoreChange(request);
      else if (request) runner.saveStoreAccount(request);
      else runner.getStoreAccounts(true);
    } catch (error) { finish(failure); }
  }

  function add(parent, tag, text, style) {
    var node = document.createElement(tag);
    node.textContent = text;
    if (style) node.className = style;
    parent.appendChild(node);
    return node;
  }

  var master, timeline, change;
  el("storeFilter").value="有効";
  var masterDialog=el("masterDialog"), nameField=el("masterName"), dayField=el("masterDate");
  var labels={add:"店舗登録",rename:"店名変更",stop:"集計停止",resume:"再開",title:"表示名変更"};

  function renderList() {
    if (!master) return;
    list.replaceChildren();
    var filter=el("storeFilter").value;
    var active=stores.filter(function (s) { return s.status==="有効"; });
    el("brand").textContent=(master.title || "日報集計")+" · 本部用";
    el("storeCount").textContent=master.today+"　登録 "+stores.length+"店舗 ／ 有効 "+active.length+
      "店舗　表示名 "+(master.title || "未設定")+(stores.length ? "" : "　最初の店舗を登録してください。");
    el("titleEvents").replaceChildren();
    timeline.titles.forEach(function(t){add(el("titleEvents"),"p",t.date+"　"+t.name);});
    var shown=stores.filter(function (s) {return !filter || s.status===filter;});
    var empty={有効:"有効な店舗はありません。",停止:"停止中の店舗はありません。",開始前:"開始前の店舗はありません。"};
    message("storeEmpty",shown.length || !stores.length ? "" : empty[filter]);
    shown.forEach(renderStore);
  }

  function masterStage(confirming) {
    el("masterSave").className="primary";
    el("masterSave").textContent="保存する";
    el("masterFields").hidden=el("masterConfirm").hidden=confirming;
    el("masterBack").hidden=el("masterSave").hidden=el("masterDiff").hidden=!confirming;
    el("masterRefresh").hidden=true;
    message("masterError","");
  }

  function openMaster(action,store) {
    if (busy || draft || !master || masterDialog.open) return;
    var previous=store || (action==="title" && timeline.titles[timeline.titles.length-1]);
    var limit=previous && (previous.last || previous.date);
    var period=action==="stop" || action==="resume";
    if (period && limit==="9999-12-31") return message("accountNotice","この適用日より後の期間を登録できません。",true);
    if (period && store.since===limit) limit=new Date(Date.parse(limit)+86400000).toISOString().slice(0,10);
    change={action:action,id:store ? store.id : "",version:master.version};
    el("masterHeading").textContent=labels[action];
    el("masterHint").textContent=(action==="stop" ? "指定日以降の集計対象から外します。過去の回答と集計履歴は保持され、後から再開できます。回答がある期間は停止できません。" :
      "適用日から再集計に反映します。") + (limit ? " 適用可能日 " + limit + " 以降" : "");
    el("masterLabel").textContent=action==="title" ? "報告書の表示名" : "店舗名";
    nameField.readOnly=period;
    nameField.value=previous ? previous.name : "";
    dayField.value=limit && limit>master.today ? limit : master.today;
    masterStage(false);
    masterDialog.showModal();
    (period ? dayField : nameField).focus();
  }

  function prepareDelete(store) {
    if (busy || draft || !master || masterDialog.open || store.deleteReason!=="") return;
    var request={action:"prepareDelete",version:master.version,id:store.id,snapshot:store.snapshot};
    function failed(result) {
      message("accountNotice",result && result.message || "削除条件を確認できません。一覧を再読み込みしてください。",true);
    }
    call(request,function(plan){
      if (!plan || !plan.confirmation || !Array.isArray(plan.emails)) return failed(plan);
      change={action:"delete",version:request.version,id:request.id,snapshot:request.snapshot,confirmation:plan.confirmation};
      masterStage(true);
      el("masterHeading").textContent="店舗削除の確認";
      el("masterHint").textContent="「"+plan.name+"」を完全に削除します。元に戻せません。";
      el("masterDiff").textContent=[
        "削除する登録　店舗情報と変更履歴 "+plan.historyCount+"件（改名・停止・再開の予約を含む）",
        "解除するアカウント　"+(plan.emails.join("、") || "なし"),
        "Googleアカウント自体とフォームの原本は残ります。",
        plan.affectsPast ? "過去の日報を再集計すると、この店が対象だった日の分母が1店舗減り、未提出店舗一覧からも外れます。" :
          "開始前のため、過去の日報への影響はありません。",
        "Chatworkの送信済み本文・履歴は変更しません。自動送信も行いません。"
      ].join("\n\n");
      el("masterBack").hidden=true;
      el("masterSave").textContent="削除する";
      el("masterSave").className="primary delete-store";
      masterDialog.showModal();
      el("masterCancel").focus();
    },failed);
  }

  function closeMaster() {
    if (busy) return;
    change=null;
    masterDialog.close();
  }
  el("storeNew").addEventListener("click",function(){openMaster("add");});
  el("titleEdit").addEventListener("click",function(){openMaster("title");});
  el("storeFilter").addEventListener("change",renderList);
  el("masterCancel").addEventListener("click",closeMaster);
  masterDialog.addEventListener("cancel",function(e){e.preventDefault();closeMaster();});
  el("masterBack").addEventListener("click",function(){if (!busy) masterStage(false);});
  el("masterRefresh").addEventListener("click",function(){closeMaster();reload(false);});
  el("masterConfirm").addEventListener("click",function(){
    if (busy || !change || el("masterConfirm").hidden) return;
    var action=change.action, store=timeline.all.find(function(s){return s.id===change.id;});
    var id=change.id;
    if(action==="add") {
      id="new";
      while(timeline.all.some(function(s){return s.id===id;})) id+="_";
    }
    change.name=nameField.value;
    change.date=dayField.value;
    try {StoreTimeline.compile(master.rows.concat([[id,change.name,action,change.date,new Date().toISOString()]]));}
    catch(error) {message("masterError",error.message,true);return;}
    var title=timeline.titles[timeline.titles.length-1];
    var before=store ? store.name+(store.active ? "（有効）" : "（停止）") : action==="title" && title ? title.name : "未登録";
    var after=change.name+(action==="title" ? "" : action==="stop" || (action==="rename" && !store.active) ? "（停止）" : "（有効）");
    el("masterDiff").textContent=change.date+" から適用\n変更前　"+before+"\n変更後　"+after+"\n保存後に日報を再集計してください。";
    masterStage(true);
    el("masterCancel").focus();
  });
  el("masterSave").addEventListener("click",function(){
    if (busy || !change || el("masterSave").hidden) return;
    window.invalidateSalonReport();
    function failed(result) {
      el("masterSave").hidden=el("masterBack").hidden=true;
      el("masterRefresh").hidden=false;
      message("masterError",result && result.message || "保存結果が不明です。再操作の前に一覧を確認してください。",true);
    }
    call(change,function(result){
      if (!result || result.saved!==true) return failed(result);
      var success=change.action==="delete" ? "店舗を削除しました。日報を再集計してください。" :
        change.action==="add" && change.date>master.today ? "登録しました。「開始前」で確認できます。" : "保存しました。";
      closeMaster();
      reload(success);
    },failed);
  });


  function renderStore(store) {
    var row = add(list, "section", "", "store-row");
    add(row, "h3", store.currentName);
    var emails = add(row, "div", "", "emails");
    function action(parent, kind, label, email) {
      var button = add(parent, "button", label, kind);
      button.type = "button";
      button.setAttribute("aria-label", store.currentName + " " + (email ? email + " " : "") + label);
      button.addEventListener("click", function () { begin(store, kind, email); });
    }
    if (!store.emails.length) add(emails, "span", "未登録", "unregistered");
    store.emails.forEach(function (email) {
      var line = add(emails, "div", "", "email-row");
      add(line, "span", email);
      action(line, "edit", "編集", email);
      action(line, "remove", "解除", email);
    });
    action(row, "add", "＋ 登録", "");
    var controls = add(row,"div","","store-tools"), last = timeline.all.find(function (s) {return s.id===store.id;});
    add(controls,"strong",store.status);
    function editStore(action) {
      var button=add(controls,"button",labels[action]);
      button.type="button";
      button.addEventListener("click", function () { openMaster(action,last); });
    }
    editStore("rename");
    editStore(last.active ? "stop" : "resume");
    var remove=add(controls,"button","店舗削除","delete-store");
    remove.type="button";
    remove.setAttribute("aria-label",store.currentName+" 店舗削除");
    remove.disabled=store.deleteReason!=="";
    if (remove.disabled) add(controls,"span",store.deleteReason || "履歴の確認が必要です。","protected-store");
    remove.addEventListener("click",function(){prepareDelete(store);});
    var log=add(controls,"details","");
    add(log,"summary",last.last > master.today ? "予約あり・履歴" : "変更履歴");
    add(log,"p","店舗ID " + store.id);
    last.events.forEach(function (e) { add(log,"p",e.date+"　"+labels[e.action]+"　"+e.name); });
  }

  function reload(saved) {
    if (busy || draft) return;
    list.replaceChildren();
    stores = [];
    master=null;
    message("storeEmpty","");
    el("storeCount").textContent="";
    el("titleEvents").replaceChildren();
    message("accountNotice", saved ? "保存しました。最新の一覧を取得中です。" : "店舗一覧を取得中です。");
    function failed() {
      message("accountNotice", saved ? "保存は完了しました。最新の一覧を取得できません。再読み込みしてください。"
        : "店舗一覧を取得できません。シートの設定や通信を確認して再読み込みしてください。", true);
    }
    call(null, function (data) {
      var result=data && data.stores;
      try {
        timeline=StoreTimeline.compile(data.rows);
        StoreTimeline.date(data.today);
        if (!data.version || timeline.all.length!==result.length ||
            timeline.all.some(function(s,i){return !result[i] || s.id!==result[i].id;})) return failed();
      } catch (_) {return failed();}
      if (!Array.isArray(result) || new Set(result.map(function (s) { return s && s.id; })).size !== result.length ||
          result.some(function (s) { return !s || typeof s.id !== "string" || !s.id || typeof s.name !== "string" ||
            !s.name || typeof s.snapshot !== "string" || !/^[a-f0-9]{64}$/.test(s.snapshot) ||
            !Array.isArray(s.emails) || s.emails.some(function (v) { return typeof v !== "string" || !v; }); })) {
        failed(); return;
      }
      master = data;
      stores = result;
      renderList();
      message("accountNotice", typeof saved==="string" ? saved : saved ? "保存しました。" : "");
      if (!saved) restoreDraft();
    }, failed);
  }

  function stage(confirming, error) {
    var removing = draft.action === "remove";
    var verb = { add: "登録", edit: "変更", remove: "解除" }[draft.action];
    el("dialogTitle").textContent = "アカウントの" + verb + (confirming ? "確認" : "");
    el("accountDiff").hidden = !confirming && draft.action === "add";
    el("oldEmail").textContent = draft.previousEmail || "新規追加";
    el("newLine").hidden = !confirming;
    el("newEmail").textContent = removing ? "このアカウントを解除" : draft.email;
    el("emailEditor").hidden = confirming;
    el("accountBack").hidden = !confirming || removing;
    el("accountConfirm").hidden = confirming;
    el("accountRefresh").hidden = true;
    el("accountSave").hidden = !confirming;
    el("accountSave").textContent = removing ? "解除する" : "保存する";
    el("accountSave").className = removing ? "primary remove" : "primary";
    message("accountError", error || "", true);
    if (!dialog.open) dialog.showModal();
    if (confirming) el("accountCancel").focus();
    else input.focus();
  }

  function begin(store, action, previousEmail) {
    if (busy || draft) return;
    draft = { action: action, storeId: store.id, previousEmail: previousEmail, email: "", snapshot: store.snapshot };
    el("dialogStore").textContent = store.currentName;
    input.value = action === "edit" ? previousEmail : "";
    stage(action === "remove");
  }

  function closeEditor() {
    if (busy) return;
    draft = null;
    input.value = "";
    dialog.close();
    try { sessionStorage.removeItem(draftKey); } catch (error) { /* ストレージ制限時は離脱確認だけを使う。 */ }
  }

  function confirmChange() {
    if (busy || !draft || draft.action === "remove") return;
    draft.email = input.value;
    var error = SalonAccountInput.validateChange(draft, stores);
    if (error) { stage(false, error); return; }
    draft.email = SalonAccountInput.normalizeEmail(input.value);
    stage(true);
  }

  function save() {
    if (busy || !draft || el("accountSave").hidden || el("accountSave").disabled) return;
    var error = SalonAccountInput.validateChange(draft, stores);
    if (error) { message("accountError", error, true); return; }
    el("accountSave").textContent = "保存中…";
    function failed(result) {
      var uncertain = !result || result.saved !== false || result.uncertain || result.conflict;
      stage(true, result && result.message || "通信が途切れ、保存結果を確認できません。最新の一覧を確認してください。");
      if (uncertain) {
        el("accountSave").hidden = true;
        el("accountBack").hidden = true;
        el("accountRefresh").hidden = false;
      }
    }
    call(draft, function (result) {
      if (!result || result.saved !== true) { failed(result); return; }
      closeEditor();
      reload(true);
    }, function () { failed(null); });
  }

  // 再読み込みを選んだ場合も同じタブで入力を復元。古い確認や保存操作は復元しない。
  function restoreDraft() {
    var saved = pendingDraft;
    pendingDraft = null;
    if (!saved) {
      try { saved = JSON.parse(sessionStorage.getItem(draftKey)); } catch (error) { return; }
    }
    if (!saved || !["add", "edit"].includes(saved.action) || typeof saved.value !== "string") return;
    var store = stores.find(function (item) { return item.id === saved.storeId; });
    if (!store || store.snapshot !== saved.snapshot ||
        (saved.action === "edit" && !store.emails.includes(saved.previousEmail))) {
      message("accountNotice", "一覧が更新されています。前回の入力：" + saved.value + "（自動で再送していません）", true);
      try { sessionStorage.removeItem(draftKey); } catch (error) { /* 一時保存が利用できない場合 */ }
      return;
    }
    begin(store, saved.action, saved.previousEmail);
    input.value = saved.value;
  }

  el("chatworkTab").addEventListener("click", function () { selectPage(false, false, true); });
  el("reportTab").addEventListener("click", function () { selectPage(false); });
  el("historyTab").addEventListener("click", function () { selectPage(false, true); });
  el("accountTab").addEventListener("click", function () { selectPage(true); });
  el("accountReload").addEventListener("click", function () { reload(false); });
  el("accountCancel").addEventListener("click", closeEditor);
  dialog.addEventListener("cancel", function (event) { event.preventDefault(); closeEditor(); });
  el("accountBack").addEventListener("click", function () { if (!busy && !el("accountBack").hidden) stage(false); });
  el("accountRefresh").addEventListener("click", function () {
    if (busy || !draft || el("accountRefresh").hidden) return;
    if (draft.action !== "remove") pendingDraft = Object.assign({}, draft, { value: input.value });
    closeEditor();
    reload(false);
  });
  el("accountConfirm").addEventListener("click", confirmChange);
  el("accountSave").addEventListener("click", save);
  input.addEventListener("keydown", function (event) {
    if (event.key === "Enter" && !event.isComposing) { event.preventDefault(); confirmChange(); }
  });
  window.addEventListener("beforeunload", function (event) {
    if (draft || masterDialog.open) { event.preventDefault(); event.returnValue = true; }
  });
  window.addEventListener("pagehide", function () {
    var current = draft && draft.action !== "remove" ? Object.assign({}, draft, { value: input.value }) : pendingDraft;
    if (!current) return;
    try { sessionStorage.setItem(draftKey, JSON.stringify(current)); }
    catch (error) { /* 保存領域が使えない場合も送信はしない。 */ }
  });
})();
