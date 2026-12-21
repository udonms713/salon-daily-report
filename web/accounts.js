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
    if (draft || busy || el("historyDialog").open || el("historyTab").disabled) return;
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
    ["accountReload", "chatworkTab", "reportTab", "accountTab", "historyTab", "accountSave", "accountBack", "accountCancel", "accountConfirm", "accountRefresh"]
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
      if (request) runner.saveStoreAccount(request);
      else runner.getStoreAccounts();
    } catch (error) { finish(failure); }
  }

  function add(parent, tag, text, style) {
    var node = document.createElement(tag);
    node.textContent = text;
    if (style) node.className = style;
    parent.appendChild(node);
    return node;
  }

  function renderStore(store) {
    var row = add(list, "section", "", "store-row");
    add(row, "h3", store.name);
    var emails = add(row, "div", "", "emails");
    function action(parent, kind, label, email) {
      var button = add(parent, "button", label, kind);
      button.type = "button";
      button.setAttribute("aria-label", store.name + " " + (email ? email + " " : "") + label);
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
  }

  function reload(saved) {
    if (busy || draft) return;
    list.replaceChildren();
    stores = [];
    message("accountNotice", saved ? "保存しました。最新の一覧を取得中です。" : "店舗一覧を取得中です。");
    function failed() {
      message("accountNotice", saved ? "保存は完了しました。最新の一覧を取得できません。再読み込みしてください。"
        : "店舗一覧を取得できません。シートの設定や通信を確認して再読み込みしてください。", true);
    }
    call(null, function (result) {
      if (!Array.isArray(result) || result.length !== 12 || new Set(result.map(function (s) { return s && s.id; })).size !== 12 ||
          result.some(function (s) { return !s || typeof s.id !== "string" || !s.id || typeof s.name !== "string" ||
            !s.name || typeof s.snapshot !== "string" || !/^[a-f0-9]{64}$/.test(s.snapshot) ||
            !Array.isArray(s.emails) || s.emails.some(function (v) { return typeof v !== "string" || !v; }); })) {
        failed(); return;
      }
      stores = result;
      stores.forEach(renderStore);
      message("accountNotice", saved ? "保存しました。" : "");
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
    el("dialogStore").textContent = store.name;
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
    if (draft) { event.preventDefault(); event.returnValue = true; }
  });
  window.addEventListener("pagehide", function () {
    var current = draft && draft.action !== "remove" ? Object.assign({}, draft, { value: input.value }) : pendingDraft;
    if (!current) return;
    try { sessionStorage.setItem(draftKey, JSON.stringify(current)); }
    catch (error) { /* 保存領域が使えない場合も送信はしない。 */ }
  });
})();
