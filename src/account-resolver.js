/* 回答者メールの店舗照合と保存行の変換。通信・実行者アカウントには依存しない。 */
(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    module.exports = factory(require("./report"), require("./sheet-adapter"), require("./account-input"));
  } else root.SalonAccounts = factory(root.SalonDailyReport, root.SalonSheetAdapter, root.SalonAccountInput);
})(typeof globalThis !== "undefined" ? globalThis : this, function (report, adapter, accountInput) {
  "use strict";
  var FORM_FIELDS = adapter.FIELDS.filter(function (field) { return field.key !== "storeId"; });
  var MASTER_HEADERS = ["店舗ID", "店舗名", "Googleアカウントのメールアドレス"];
  var SAVED_HEADERS = ["回答ID", "回答日時", "回答者メールアドレス", "店舗ID", "店舗名", "照合状態", "確認理由",
    "営業日", "税込売上金額", "来店客数", "当日キャンセル件数", "本部への連絡事項"];

  function columns(values, headers) {
    if (!Array.isArray(values) || !Array.isArray(values[0])) throw new TypeError("シートのヘッダーがありません。");
    return headers.map(function (header) {
      var matches = [];
      values[0].forEach(function (value, index) { if (value === header) matches.push(index); });
      if (matches.length !== 1) throw new TypeError("列が不足または重複しています：" + header);
      return matches[0];
    });
  }

  var normalizeEmail = accountInput.normalizeEmail;
  function review(reason) { return { status: "要確認", reason: reason, storeId: "", storeName: "" }; }

  function resolveStore(email, masterValues, stores) {
    var registered = report.validateStores(stores);
    var normalized = normalizeEmail(email);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalized)) return review("回答者メールアドレスを取得できません。");
    var index = columns(masterValues, MASTER_HEADERS);
    var matches = masterValues.slice(1).filter(function (row) { return normalizeEmail(row[index[2]]) === normalized; });
    if (!matches.length) return review("未登録のアカウントです。");
    var ids = new Set(matches.map(function (row) { return String(row[index[0]]).trim(); }));
    if (ids.size !== 1) return review("複数の店舗に登録されています。");
    var id = Array.from(ids)[0];
    var store = registered.filter(function (candidate) { return candidate.id === id; })[0];
    if (!store) return review("登録先の店舗IDが不正です。");
    // 店舗名は入力されたB列を信用せず、既存の店舗マスターから決定する。
    return { status: "照合済み", reason: "", storeId: store.id, storeName: store.name };
  }

  function createSavedRow(fields, metadata, masterValues, stores) {
    if (!metadata || typeof metadata.responseId !== "string" || !metadata.responseId) throw new TypeError("送信済み回答IDが必要です。");
    var matched;
    try {
      matched = metadata.emailSetupConfirmed === true ? resolveStore(metadata.email, masterValues, stores)
        : review(metadata.emailConfirmationError || "管理者によるメール収集設定の確認が必要です。");
    } catch (error) { matched = review("店舗アカウントの照合エラー：" + error.message); }
    var input = {};
    FORM_FIELDS.forEach(function (field) { input[field.key] = fields[field.key] == null ? "" : fields[field.key]; });
    if (matched.status === "照合済み") {
      try {
        input.businessDate = adapter.businessDateFromCell(input.businessDate);
        var entry = stores.find(function (s) { return s.id === matched.storeId; });
        if (entry.events) {
          var period = entry.events.filter(function (e) { return e.date <= input.businessDate; }).pop();
          if (!period || !period.active) throw Error("集計対象期間外です。");
          matched.storeName = period.name;
        }
        ["salesYen", "visitors", "sameDayCancellations"].forEach(function (key) { input[key] = adapter.integerFromCell(input[key]); });
        report.createSubmission(Object.assign({ storeId: matched.storeId }, input), {
          id: metadata.responseId, submittedAt: adapter.timestampFromCell(metadata.submittedAt)
        }, stores);
      } catch (error) {
        // 照合できた店舗IDを履歴保護のため保持する。要確認は集計・営業日訂正の対象外。
        matched.status="要確認";
        matched.reason="日報の入力エラー：" + error.message;
      }
    }
    return [metadata.responseId, metadata.submittedAt, normalizeEmail(metadata.email), matched.storeId, matched.storeName,
      matched.status, matched.reason].concat(FORM_FIELDS.map(function (field) { return input[field.key]; }));
  }

  function savedRowsToSubmissions(values, stores) {
    if (!values.length) return [];
    var index = columns(values, SAVED_HEADERS);
    var canonical = new Map(report.validateStores(stores).map(function (store) { return [store.id, store.name]; }));
    var records = [];
    values.slice(1).forEach(function (row, offset) {
      if (row.every(function (cell) { return cell === "" || cell == null; })) return;
      if (row[index[5]] === "要確認") return;
      try {
        if (row[index[5]] !== "照合済み") throw new TypeError("照合状態が不正です。");
        var storeId = row[index[3]];
        var original = stores.find(function (s) {return s.id === storeId;});
        if (!canonical.has(storeId) || (canonical.get(storeId) !== row[index[4]] &&
            !(original.events && original.events.some(function (e) {return e.name === row[index[4]];})))) throw new TypeError("店舗IDと店舗名が一致しません。");
        var fields = { storeId: storeId };
        FORM_FIELDS.forEach(function (field, position) { fields[field.key] = row[index[position + 7]]; });
        fields.businessDate = adapter.businessDateFromCell(fields.businessDate);
        ["salesYen", "visitors", "sameDayCancellations"].forEach(function (key) { fields[key] = adapter.integerFromCell(fields[key]); });
        records.push(report.createSubmission(fields, {
          id: "account:" + row[index[0]], submittedAt: adapter.timestampFromCell(row[index[1]])
        }, stores));
      } catch (error) { throw new TypeError("日報保存の" + (offset + 2) + "行目：" + error.message); }
    });
    return records;
  }

  return { FORM_FIELDS: FORM_FIELDS, MASTER_HEADERS: MASTER_HEADERS, SAVED_HEADERS: SAVED_HEADERS,
    resolveStore: resolveStore, createSavedRow: createSavedRow, savedRowsToSubmissions: savedRowsToSubmissions };
});
