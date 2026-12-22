(function () {
  "use strict";
  var ids = ["previewPanel", "businessDate", "businessDateInput", "recalculateButton", "statusText", "generatedAt", "dateWarning", "notice", "reloadButton", "copyButton", "copyFeedback", "copySuccessIcon", "reportText", "sendStatus", "sendButton", "sendDialog", "sendDate", "sendText", "sendWarning", "sendPrevious", "sendCancel", "sendConfirm", "sendDetails"];
  var ui = {};
  ids.forEach(function (id) { ui[id] = document.getElementById(id); });
  var requestId = 0;
  var activeReport = "";
  var snapshot = "";
  var busy = false;
  var delivery;
  var sending = false;
  var timeoutId;
  var feedbackTimer;

  function clearCopyFeedback() {
    clearTimeout(feedbackTimer);
    ui.copyFeedback.textContent = "";
    ui.copySuccessIcon.hidden = true;
  }

  function showCopyFeedback(message, success) {
    clearCopyFeedback();
    ui.copyFeedback.textContent = message;
    ui.copySuccessIcon.hidden = !success;
    if (success) feedbackTimer = setTimeout(clearCopyFeedback, 2500);
  }

  function validDate(value) {
    if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
    var date = new Date(value + "T00:00:00Z");
    return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === value;
  }

  function clearReport(status, message, processing) {
    closeSend();
    delivery = null;
    sendState("");
    ui.sendButton.disabled = true;
    busy = processing;
    activeReport = "";
    ui.reportText.textContent = "";
    ui.businessDate.textContent = "—";
    ui.generatedAt.textContent = "—";
    ui.dateWarning.textContent = "";
    ui.dateWarning.hidden = true;
    ui.statusText.textContent = status;
    ui.notice.textContent = message;
    ui.notice.hidden = !message;
    clearCopyFeedback();
    ui.copyButton.disabled = true;
    ui.reloadButton.disabled = busy;
    ui.businessDateInput.disabled = busy && !changingDate;
    ui.recalculateButton.disabled = busy || !snapshot || !validDate(ui.businessDateInput.value);
    ui.previewPanel.setAttribute("aria-busy", String(busy));
    ui.previewPanel.setAttribute("data-state", busy ? "loading" : "error");
  }

  // 自動再集計は直列に実行。処理中の変更は最後の確定日だけを次の要求に使う。
  var savedPreview, dateTimer, queuedDate = "", changingDate = false, typing = false;

  function dateChanged(commit) {
    if (sending || (busy && !changingDate)) return;
    clearTimeout(dateTimer);
    var date = ui.businessDateInput.value;
    var valid = validDate(date);
    queuedDate = valid && commit ? date : "";
    if (changingDate) return;
    if (savedPreview && date === savedPreview.businessDate && valid) {
      if (!activeReport) displayPreview(savedPreview);
      return;
    }
    ++requestId;
    clearReport("日付変更・再集計待ち", valid
      ? (commit ? "対象営業日を変更しています。" : "日付を確定してください。")
      : "対象営業日は実在する日付を選択してください。", false);
    if (queuedDate && snapshot) dateTimer = setTimeout(function () {
      if (queuedDate && queuedDate === ui.businessDateInput.value && !busy) requestPreview(true, true);
    }, 250);
  }

  function displayPreview(data) {
    savedPreview = data;
    document.getElementById("brand").textContent=(data.label || "日報集計")+" · 本部用";
    ui.businessDateInput.value = data.businessDate;
    clearReport(data.status, data.message, false);
    ui.businessDate.textContent = data.businessDate || "未設定・不正";
    ui.dateWarning.textContent = data.warning;
    ui.dateWarning.hidden = !data.warning;
    ui.previewPanel.setAttribute("data-state", data.canCopy ? "ready" : "blocked");
    if (data.canCopy) {
      activeReport = data.report;
      ui.reportText.textContent = data.report;
      ui.generatedAt.textContent = data.generatedAt;
      ui.copyButton.disabled = false;
      delivery = data.chatwork;
      if (delivery) {
        sendState(delivery.status);
        ui.sendButton.disabled = !delivery.canSend;
      }
    }
  }

  function requestPreview(recalculate, fromDate) {
    clearTimeout(dateTimer);
    queuedDate = "";
    savedPreview = null;
    changingDate = !!fromDate;
    var current = ++requestId;
    var date = ui.businessDateInput.value;
    var request = { businessDate: date, snapshot: snapshot };
    snapshot = "";
    clearTimeout(timeoutId);
    clearReport(recalculate ? "集計中" : "取得中", recalculate
      ? "選択した営業日で集計しています。"
      : "保存済みの最新結果を取得しています。", true);
    function fail() {
      if (current !== requestId) return;
      ++requestId;
      changingDate = false;
      queuedDate = "";
      snapshot = "";
      clearTimeout(timeoutId);
      clearReport(recalculate ? "集計失敗" : "取得失敗", recalculate
        ? "再集計の結果を確認できません。再読み込みして状態を確認してください。自動で再送は行いません。"
        : "プレビューを取得できませんでした。時間をおいて再読み込みしてください。", false);
    }
    timeoutId = setTimeout(fail, 35000);
    try {
      var runner = google.script.run.withSuccessHandler(function (data) {
        if (current !== requestId) return;
        if (!data || ["businessDate", "yesterday", "status", "generatedAt", "report", "warning", "message", "snapshot"].some(function (key) {
          return typeof data[key] !== "string";
        }) || !/^[a-f0-9]{64}$/.test(data.snapshot) || typeof data.canCopy !== "boolean" ||
            (data.canCopy && (!data.report || !validDate(data.businessDate) || !data.generatedAt)) ||
            (recalculate && data.businessDate !== date)) {
          fail(); return;
        }
        clearTimeout(timeoutId);
        snapshot = data.snapshot;
        var changed = changingDate && ui.businessDateInput.value !== date;
        changingDate = false;
        if (changed) {
          busy = false;
          if (queuedDate && queuedDate === ui.businessDateInput.value) requestPreview(true, true);
          else { savedPreview = data; dateChanged(false); }
          return;
        }
        ++requestId;
        displayPreview(data);
      }).withFailureHandler(fail);
      if (recalculate) runner.recalculateHeadquartersReport(request);
      else runner.getHeadquartersPreview();
    } catch (error) { fail(); }
  }

  function loadPreview() { if (!busy && !sending) requestPreview(false); }

  // 履歴変更後は以前の通信結果を破棄して、保存された結果だけを再取得する。
  window.invalidateSalonReport = function () {
    ++requestId;
    clearTimeout(timeoutId);
    snapshot = "";
    savedPreview = null;
    changingDate = false;
    clearTimeout(dateTimer);
    clearReport("再読み込み待ち", "履歴を変更中です。", false);
  };
  window.reloadSalonReport = function () {
    if (changingDate) return;
    clearTimeout(timeoutId);
    busy = false;
    loadPreview();
  };
  document.addEventListener("visibilitychange", function () {
    if (!document.hidden && !document.getElementById("reportPage").hidden && !busy && activeReport) loadPreview();
  });

  function recalculate() {
    if (busy || sending) return;
    if (!validDate(ui.businessDateInput.value)) { dateChanged(); return; }
    if (!snapshot) {
      clearReport("再読み込みが必要", "最新の保存状態を再読み込みしてから再集計してください。", false);
      return;
    }
    requestPreview(true);
  }

  function sendState(text) {
    ui.sendStatus.textContent = text;
    ui.sendStatus.setAttribute("data-alert", String(/失敗|要確認|不備|再確認|変更あり/.test(text)));
  }

  function closeSend() {
    if (!sending && ui.sendDialog.open) ui.sendDialog.close();
  }

  function matchesPreview() {
    return !!(activeReport && delivery && delivery.canSend && snapshot &&
      ui.businessDateInput.value === ui.businessDate.textContent && ui.reportText.textContent === activeReport);
  }

  function openSend() {
    if (busy || sending || ui.sendDialog.open || ui.sendButton.disabled || !matchesPreview()) return;
    var warnings = [];
    if (/^提出店舗数：0／\d+店舗$/.test(activeReport.split(/\r\n?|\n/)[2])) warnings.push("提出店舗数が0店舗です。送信してよいか確認してください。");
    if (/\[[a-z/][^\]\r\n]*\]/i.test(activeReport)) warnings.push("Chatworkでメンションや装飾として解釈される可能性があります。");
    ui.sendWarning.textContent = warnings.join(" ");
    ui.sendWarning.hidden = !warnings.length;
    ui.sendDate.textContent = ui.businessDateInput.value;
    ui.sendPrevious.hidden = !delivery.previous;
    ui.sendPrevious.textContent = delivery.previous ? "前回送信済み　" + delivery.previous + "（日本時間）　訂正版を送信します。" : "";
    ui.sendText.textContent = (delivery.correction ? "【訂正版】\n" : "") + activeReport;
    ui.sendDialog.showModal();
    ui.sendDetails.scrollTop = 0;
  }

  function confirmSend() {
    if (sending || busy || !ui.sendDialog.open) return;
    if (!matchesPreview() || ui.sendDate.textContent !== ui.businessDateInput.value ||
        ui.sendText.textContent !== (delivery.correction ? "【訂正版】\n" : "") + activeReport) {
      closeSend();
      savedPreview = null;
      dateChanged(false);
      return;
    }
    var request = { businessDate: ui.sendDate.textContent, snapshot: snapshot, confirmation: delivery.confirmation };
    ++requestId;
    savedPreview = null;
    sending = true;
    ui.sendConfirm.disabled = ui.sendCancel.disabled = ui.sendButton.disabled = true;
    ui.sendConfirm.textContent = "送信中";
    sendState("送信中");
    function finish(result) {
      if (!sending || timer === null) return;
      clearTimeout(timer);
      timer = null;
      sending = false;
      ui.sendConfirm.disabled = ui.sendCancel.disabled = false;
      ui.sendConfirm.textContent = "送信する";
      closeSend();
      if (result && result.status === "送信済み") { loadPreview(); return; }
      var known = result && ["送信失敗", "再確認が必要", "送信結果要確認"].indexOf(result.status) >= 0;
      clearReport("再読み込み待ち", known ? result.message : "送信結果を確認できません。再送せず、再読み込みしてマイチャットを確認してください。", false);
      sendState(known ? result.status : "送信結果要確認");
    }
    var timer = setTimeout(function () { finish(null); }, 65000);
    try {
      google.script.run.withSuccessHandler(finish).withFailureHandler(function () { finish(null); }).sendChatworkReport(request);
    } catch (_) { finish(null); }
  }

  ui.sendButton.addEventListener("click", openSend);
  ui.sendCancel.addEventListener("click", closeSend);
  ui.sendConfirm.addEventListener("click", confirmSend);
  ui.sendDialog.addEventListener("cancel", function (event) { event.preventDefault(); closeSend(); });
  ui.sendDialog.addEventListener("click", function (event) {
    if (event.target !== ui.sendDialog) return;
    var rect = ui.sendDialog.getBoundingClientRect();
    if (event.clientX < rect.left || event.clientX > rect.right || event.clientY < rect.top || event.clientY > rect.bottom) closeSend();
  });

  function fallbackCopy(text) {
    var field = document.createElement("textarea");
    field.value = text;
    field.readOnly = true;
    field.setAttribute("aria-hidden", "true");
    field.style.position = "fixed";
    field.style.opacity = "0";
    function exactText(event) {
      if (event.clipboardData) { event.clipboardData.setData("text/plain", text); event.preventDefault(); }
    }
    document.body.appendChild(field);
    document.addEventListener("copy", exactText);
    try {
      field.focus(); field.select();
      if (!document.execCommand("copy")) throw new Error("copy failed");
    } finally {
      document.removeEventListener("copy", exactText);
      field.remove();
      ui.copyButton.focus();
    }
  }

  async function copyReport() {
    if (ui.copyButton.disabled || !activeReport) return;
    if (ui.reportText.textContent !== activeReport) {
      clearReport("取得失敗", "表示内容を確認できません。再読み込みしてください。", false);
      return;
    }
    var current = requestId;
    var text = ui.reportText.textContent;
    ui.copyButton.disabled = true;
    clearCopyFeedback();
    try {
      try {
        if (!navigator.clipboard || !navigator.clipboard.writeText) throw new Error("clipboard unavailable");
        await navigator.clipboard.writeText(text);
      } catch (error) {
        if (current !== requestId || activeReport !== text) return;
        fallbackCopy(text);
      }
      if (current === requestId && activeReport === text) showCopyFeedback("コピーしました", true);
    } catch (error) {
      if (current === requestId) showCopyFeedback("コピーできませんでした。ブラウザーの設定を確認して、もう一度お試しください。", false);
    } finally {
      if (current === requestId && activeReport === text) ui.copyButton.disabled = false;
    }
  }

  ui.reloadButton.addEventListener("click", loadPreview);
  ui.recalculateButton.addEventListener("click", recalculate);
  var input = ui.businessDateInput;
  input.addEventListener("pointerdown", function () { typing = false; });
  input.addEventListener("keydown", function (event) {
    if (event.key === "Enter") {
      typing = false;
      dateChanged(true);
    } else if (/^[0-9]$|^(Backspace|Delete|ArrowUp|ArrowDown)$/.test(event.key)) {
      typing = true;
      clearTimeout(dateTimer);
    }
  });
  input.addEventListener("input", function () { dateChanged(false); });
  input.addEventListener("change", function () { dateChanged(!typing); });
  input.addEventListener("blur", function () {
    if (typing) {
      typing = false;
      dateChanged(true);
    }
  });
  ui.copyButton.addEventListener("click", copyReport);
  // 戻る操作でページの実行状態が復元された場合も、保存済み画面をそのまま使わない。
  window.addEventListener("pageshow", function (event) { if (event.persisted) { busy = false; loadPreview(); } });
  loadPreview();
})();
