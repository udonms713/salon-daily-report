(function () {
  "use strict";
  function el(id) { return document.getElementById(id); }
  var settings, rows, revision = 0, detailId = 0, saving = false;
  var toggle = el("cwEnabled"), confirm = el("cwConfirm"), detail = el("cwDetail");

  function notice(text, error) {
    el("cwNotice").hidden = !text;
    el("cwNotice").textContent = text;
    el("cwNotice").setAttribute("data-error", String(!!error));
  }

  function changed() {
    el("cwMode").textContent = toggle.checked ? "ON" : "OFF";
    el("cwSave").disabled = saving || !settings || settings.enabled === toggle.checked;
  }

  function display(data) {
    settings = data;
    toggle.disabled = !data;
    toggle.checked = !!data && data.enabled;
    el("cwRoom").textContent = data ? data.destination : "—";
    el("cwTiming").textContent = data ? data.timing : "—";
    el("cwLast").textContent = data ? data.last : "—";
    changed();
  }

  function load() {
    if (saving) return;
    var current = ++revision;
    display(null);
    notice("設定を取得中");
    rows = null;
    el("cwRows").replaceChildren();
    el("cwListNotice").textContent = "履歴を取得中";
    google.script.run.withSuccessHandler(function (data) {
      if (current !== revision) return;
      display(data);
      notice("");
    }).withFailureHandler(function () {
      if (current === revision) notice("設定を取得できません。再読み込みしてください。", true);
    }).getChatworkSettings();
    google.script.run.withSuccessHandler(function (data) {
      if (current !== revision) return;
      rows = data;
      render();
    }).withFailureHandler(function () {
      if (current === revision) el("cwListNotice").textContent = "履歴を取得できません。再読み込みしてください。";
    }).getChatworkHistory();
  }

  function save() {
    if (!settings || saving || el("cwSave").disabled) return;
    var request = { enabled: toggle.checked, snapshot: settings.snapshot };
    saving = true;
    toggle.disabled = el("cwSave").disabled = el("cwReload").disabled = true;
    notice("保存中");
    function finish(data) {
      if (!saving || !timer) return;
      clearTimeout(timer);
      timer = null;
      saving = el("cwReload").disabled = false;
      display(data);
      notice(data ? "自動送信を" + el("cwMode").textContent + "で保存しました。" :
        "保存結果を確認できません。設定を再読み込みしてください。", !data);
    }
    var timer = setTimeout(function () { finish(null); }, 35000);
    google.script.run.withSuccessHandler(finish).withFailureHandler(function () { finish(null); }).saveChatworkSettings(request);
  }

  function render() {
    if (!rows) return;
    var list = el("cwRows");
    list.replaceChildren();
    rows.forEach(function (row) {
      if ((el("cwDay").value && row.date !== el("cwDay").value) ||
          (el("cwType").value && row.mode !== el("cwType").value) ||
          (el("cwStatus").value && row.status !== el("cwStatus").value)) return;
      var button = document.createElement("button");
      button.type = "button";
      button.className = "cw-row";
      var labels = ["対象営業日", "送信日時", "種別", "版", "送信先", "状態"];
      [row.date, row.time, row.mode, row.edition, row.destination, row.status].forEach(function (value, i) {
        var field = document.createElement(i === 5 ? "strong" : "span");
        field.textContent = value;
        field.setAttribute("data-label", labels[i]);
        if (i === 5) field.setAttribute("data-status", value);
        button.appendChild(field);
      });
      button.addEventListener("click", function () { openDetail(row.id); });
      list.appendChild(button);
    });
    el("cwListNotice").textContent = list.children.length ? "" : "該当する送信履歴はありません。";
  }

  function openDetail(id) {
    if (detail.open) return;
    var current = ++detailId;
    el("cwSummary").textContent = "詳細を取得中";
    el("cwError").hidden = true;
    el("cwBody").textContent = "";
    detail.showModal();
    function fail() {
      if (detail.open && current === detailId) el("cwSummary").textContent = "送信履歴の詳細を取得できません。";
    }
    google.script.run.withSuccessHandler(function (row) {
      if (!detail.open || current !== detailId) return;
      if (!row || row.id !== id) return fail();
      el("cwSummary").textContent = "対象営業日　" + row.date + "\n送信日時　" + row.time + "（日本時間）\n送信先　" +
        row.destination + "\n" + row.mode + "・" + row.edition + "　" + row.status;
      el("cwError").hidden = !row.error;
      el("cwError").textContent = row.error;
      el("cwBody").textContent = row.body;
    }).withFailureHandler(fail).getChatworkHistory({ id: id });
  }

  el("cwReload").addEventListener("click", load);
  toggle.addEventListener("change", function () { changed(); notice("設定を保存すると反映されます。"); });
  el("cwSave").addEventListener("click", function () {
    if (el("cwSave").disabled || confirm.open) return;
    if (!toggle.checked) return save();
    el("cwConfirmRoom").textContent = settings.destination + "　" + settings.timing;
    confirm.showModal();
  });
  el("cwAccept").addEventListener("click", function () {
    if (!confirm.open) return;
    confirm.close();
    save();
  });
  function cancel() { confirm.close(); display(settings); notice(""); }
  el("cwCancel").addEventListener("click", cancel);
  confirm.addEventListener("cancel", function (e) { e.preventDefault(); cancel(); });
  ["cwDay", "cwType", "cwStatus"].forEach(function (id) { el(id).addEventListener("change", render); });
  el("cwClose").addEventListener("click", function () { detail.close(); });
  detail.addEventListener("cancel", function (e) { e.preventDefault(); detail.close(); });
  detail.addEventListener("click", function (e) {
    if (e.target !== detail) return;
    var rect = detail.getBoundingClientRect();
    if (e.clientX < rect.left || e.clientX > rect.right || e.clientY < rect.top || e.clientY > rect.bottom) detail.close();
  });
  window.openChatwork = load;
})();
