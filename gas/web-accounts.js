/* 「店舗アカウント」専用。行・列・シートの指定はクライアントから受けない。 */
function salonAccountState_() {
  var properties = PropertiesService.getScriptProperties();
  var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
  var sheetId = properties.getProperty(SALON_KEYS_.accounts);
  if (!ssId || !sheetId) throw new Error("店舗アカウントの設定がありません。");
  var sheet = salonSheetById_(SpreadsheetApp.openById(ssId), sheetId);
  if (sheet.getName() !== "店舗アカウント") throw new Error("店舗アカウントのシート名が違います。");
  var range = sheet.getRange(1, 1, Math.max(2, sheet.getLastRow()), 3);
  var values = range.getValues();
  var formulas = range.getFormulas();
  if (JSON.stringify(values[0]) !== JSON.stringify(SalonAccounts.MASTER_HEADERS) ||
      formulas[0].some(Boolean) || formulas[1][1] !== salonAccountNameFormula_() || range.isPartOfMerge()) {
    throw new Error("店舗アカウントの列または店舗名の数式を確認してください。");
  }
  var master=salonMaster_();
  var stores = master.config.all.map(function (store) { return { id: store.id, name: store.name, emails: [] }; });
  var rows = [];
  values.slice(1).forEach(function (row, i) {
    if (formulas[i + 1][0] || formulas[i + 1][2] || (i && formulas[i + 1][1])) {
      throw new Error("登録欄に数式があります。");
    }
    if (row.every(function (cell) { return cell === ""; })) return;
    var store = stores.find(function (item) { return item.id === row[0]; });
    if (!store || (row[1] && !master.config.all.find(function (s) {return s.id===store.id;}).events.some(function (e) {return e.name===row[1];})) || typeof row[2] !== "string") {
      throw new Error("店舗アカウントの登録内容を確認してください。");
    }
    var email = SalonAccountInput.normalizeEmail(row[2]);
    if (email) store.emails.push(email);
    rows.push({ number: i + 2, id: store.id, email: email, raw: row[2] });
  });
  var version = salonDigest_([master.version,ssId, sheetId, properties.getProperty(SALON_KEYS_.accountsVersion), rows]);
  stores.forEach(function (store) { store.snapshot = salonDigest_([store.id, version]); });
  return { stores: stores, rows: rows, sheet: sheet, properties: properties };
}

function getStoreAccounts(manage) {
  try {
    return salonWithLock_(function () { return manage === true ? salonStoreView_() : salonAccountState_().stores; });
  } catch (error) {
    throw new Error("店舗アカウントを取得できません。シートの設定を確認して再読み込みしてください。");
  }
}

function saveStoreAccount(request) {
  var writing = false;
  try {
    return salonWithLock_(function () {
      var state = salonAccountState_();
      var store = state.stores.find(function (item) { return request && item.id === request.storeId; });
      var conflict = { saved: false, conflict: true, message: "登録内容が更新されています。最新の一覧を確認してください。" };
      if (store && store.snapshot !== request.snapshot) return conflict;
      var invalid = SalonAccountInput.validateChange(request, state.stores);
      if (invalid) return { saved: false, message: invalid };

      // 既存の同店舗の空き枠を優先。解除ではA列を残し、次の登録で再利用する。
      var target = state.rows.find(function (row) {
        return row.id === store.id && row.email === request.previousEmail &&
          (request.action !== "add" || row.raw === "");
      });
      if (!target && request.action !== "add") return conflict;
      var sheet = state.sheet;
      var number = target ? target.number : (state.rows.length ? state.rows[state.rows.length - 1].number + 1 : 2);
      if (number > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),100);
      var line = sheet.getRange(number, 1, 1, 3);
      if (line.isPartOfMerge()) return { saved: false, message: "登録欄のセル結合を確認してください。" };
      // ScriptLock の対象外である直接編集も、書込み直前に一覧と対象行を再確認する。
      var latest = salonAccountState_().stores.find(function (item) { return item.id === store.id; });
      var actual = line.getValues()[0], formulas = line.getFormulas()[0];
      if (latest.snapshot !== request.snapshot || formulas[0] || formulas[2] ||
          actual[0] !== (target ? store.id : "") || actual[2] !== (target ? target.raw : "")) return conflict;

      var email = SalonAccountInput.normalizeEmail(request.email);
      writing = true;
      // B2の配列数式と展開先は一切書き換えない。行は削除しない。
      if (!target) sheet.getRange(number, 1).setValue(store.id);
      sheet.getRange(number, 3).setValue(email);
      state.properties.setProperty(SALON_KEYS_.accountsVersion, Utilities.getUuid());
      SpreadsheetApp.flush();
      return { saved: true };
    });
  } catch (error) {
    return writing ? { saved: false, uncertain: true, message: "保存結果を確認できません。最新の一覧を確認してください。" }
      : { saved: false, message: "店舗アカウントを確認できず保存できませんでした。シートの設定と他の操作を確認してください。" };
  }
}
