/* Google Sheets getValues() の型を共通日報へ変換する。集計ルールは report.js に委譲。 */
(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    module.exports = factory(require("./report"));
  } else {
    root.SalonSheetAdapter = factory(root.SalonDailyReport);
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function (report) {
  "use strict";

  var TIME_ZONE = "Asia/Tokyo";
  var INTEGER_PATTERN = "^[0-9]+$";
  // 設問作成・回答列の対応は、この定義だけを使用する。
  var FIELDS = [
    { key: "storeId", title: "店舗名", kind: "LIST", required: true },
    { key: "businessDate", title: "営業日", kind: "DATE", required: true },
    { key: "salesYen", title: "税込売上金額", kind: "TEXT", required: true },
    { key: "visitors", title: "来店客数", kind: "TEXT", required: true },
    { key: "sameDayCancellations", title: "当日キャンセル件数", kind: "TEXT", required: true },
    { key: "notes", title: "本部への連絡事項", kind: "PARAGRAPH_TEXT", required: false }
  ];

  function isDate(value) {
    return Object.prototype.toString.call(value) === "[object Date]";
  }

  function businessDateFromCell(value) {
    if (isDate(value)) {
      if (!Number.isFinite(value.getTime())) throw new TypeError("営業日のセルが不正な日付です。");
      return report.validateBusinessDate(new Date(value.getTime() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10));
    }
    // 手入力のプレビュー対象日も、PCのローカル日付として解釈しない。
    if (typeof value === "string") {
      var match = value.trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
      if (match) {
        return report.validateBusinessDate(match[1] + "-" + match[2].padStart(2, "0") + "-" + match[3].padStart(2, "0"));
      }
    }
    throw new TypeError("営業日は日付セルまたはYYYY-MM-DDで指定してください。");
  }

  function timestampFromCell(value) {
    if (isDate(value)) {
      if (!Number.isFinite(value.getTime())) throw new TypeError("回答日時のセルが不正です。");
      return value.toISOString();
    }
    // ISOの検証は共通処理に任せる。時差なし文字列を勝手に解釈しない。
    return value;
  }

  function integerFromCell(value) {
    // Googleフォームの記述式数値は、シートで数値にも文字列にもなり得る。
    // 空文字・nullをNumber()で0に変換しない。
    if (typeof value === "string" && new RegExp(INTEGER_PATTERN).test(value)) return Number(value);
    return value;
  }


  function blank(value) { return value === "" || value === null || value === undefined; }

  function rowsToSubmissions(values, options) {
    var stores = report.validateStores(options.stores);
    if (!Array.isArray(values) || values.some(function (row) { return !Array.isArray(row); })) {
      throw new TypeError("シートの値はgetValues()形式の二次元配列にしてください。");
    }
    if (!values.length || values.every(function (row) { return row.every(blank); })) return [];
    var heading = values[0];
    var indices = {};
    FIELDS.forEach(function (field) {
      var positions = [];
      heading.forEach(function (cell, index) { if (cell === field.title) positions.push(index); });
      if (positions.length !== 1) throw new TypeError("回答列が不足または重複しています：" + field.title);
      indices[field.key] = positions[0];
    });
    var timestamps = [];
    heading.forEach(function (cell, index) {
      if (cell === "タイムスタンプ" || cell === "Timestamp") timestamps.push(index);
    });
    if (timestamps.length !== 1) throw new TypeError("回答日時列が不足または重複しています。");
    var storesByName = new Map(stores.map(function (store) { return [store.name, store.id]; }));
    var records = [];
    values.slice(1).forEach(function (row, index) {
      if (row.every(blank)) return;
      var rowNumber = index + 2;
      try {
        var fields = {};
        FIELDS.forEach(function (field) { fields[field.key] = row[indices[field.key]]; });
        if (!storesByName.has(fields.storeId)) throw new TypeError("未登録の店舗名です：" + fields.storeId);
        fields.storeId = storesByName.get(fields.storeId);
        fields.businessDate = businessDateFromCell(fields.businessDate);
        ["salesYen", "visitors", "sameDayCancellations"].forEach(function (key) {
          fields[key] = integerFromCell(fields[key]);
        });
        records.push(report.createSubmission(fields, {
          id: "sheet:" + String(options.sheetId || "responses") + ":row:" + rowNumber,
          submittedAt: timestampFromCell(row[timestamps[0]])
        }, stores));
      } catch (error) {
        throw new TypeError("回答シートの" + rowNumber + "行目：" + error.message);
      }
    });
    return records;
  }


  return {
    TIME_ZONE: TIME_ZONE,
    INTEGER_PATTERN: INTEGER_PATTERN,
    FIELDS: FIELDS,
    businessDateFromCell: businessDateFromCell,
    timestampFromCell: timestampFromCell,
    integerFromCell: integerFromCell,
    rowsToSubmissions: rowsToSubmissions
  };
});
