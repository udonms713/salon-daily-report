/* Node/GAS共用の検証補助。集計/変換は運用の共通処理に委譲する。 */
(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    module.exports = factory(require("./report"), require("./sheet-adapter"));
  } else root.SalonSheetVerification = factory(root.SalonDailyReport, root.SalonSheetAdapter);
})(typeof globalThis !== "undefined" ? globalThis : this, function (report, adapter) {
  "use strict";

  function headers() {
    return ["タイムスタンプ"].concat(adapter.FIELDS.map(function (field) { return field.title; }));
  }

  function previewFromRows(values, options) {
    var submissions = adapter.rowsToSubmissions(values, options);
    var result = report.aggregateDailyReports({
      label: options.label, stores: options.stores, submissions: submissions, targetDate: options.targetDate, now: options.now
    });
    return { result: result, message: report.formatReport(result) };
  }

  return { headers: headers, previewFromRows: previewFromRows };
});
