/* Node.js / Google Apps Script V8 共用。ファイル・通信・外部ライブラリには依存しない。 */
(function (root, factory) {
  "use strict";
  var api = factory();
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  } else {
    root.SalonDailyReport = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  var METRICS = ["salesYen", "visitors", "sameDayCancellations"];
  var LABELS = {
    salesYen: "売上金額",
    visitors: "来店客数",
    sameDayCancellations: "当日キャンセル件数"
  };

  function nonEmptyString(value, label) {
    if (typeof value !== "string" || value.trim() === "") {
      throw new TypeError(label + "は空でない文字列にしてください。");
    }
    return value;
  }

  function validateStores(stores) {
    if (!Array.isArray(stores)) {
      throw new TypeError("店舗マスターは配列で指定してください。");
    }
    var ids = new Set();
    var names = new Set();
    return stores.map(function (store) {
      if (!store || typeof store !== "object") throw new TypeError("店舗情報が不正です。");
      nonEmptyString(store.id, "店舗ID");
      nonEmptyString(store.name, "店舗名");
      if (ids.has(store.id) || names.has(store.name)) {
        throw new TypeError("店舗IDと店舗名はそれぞれ重複できません。");
      }
      ids.add(store.id);
      names.add(store.name);
      return { id: store.id, name: store.name };
    });
  }

  function validateBusinessDate(value) {
    if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
      throw new TypeError("営業日はYYYY-MM-DD形式にしてください。");
    }
    var date = new Date(value + "T00:00:00Z");
    if (!Number.isFinite(date.getTime()) || date.toISOString().slice(0, 10) !== value) {
      throw new TypeError("営業日が実在する日付ではありません。");
    }
    return value;
  }

  function timestampMillis(value) {
    // タイムゾーンのない日時は、実行するPCによって解釈が変わるため受け付けない。
    var match = typeof value === "string" && value.match(
      /^(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,3})?(Z|[+-]\d{2}:\d{2})$/
    );
    if (!match) throw new TypeError("回答日時はタイムゾーン付きのISO日時にしてください。");
    validateBusinessDate(match[1]);
    var zone = match[5];
    if (Number(match[2]) > 23 || Number(match[3]) > 59 || Number(match[4]) > 59 ||
        (zone !== "Z" && (Number(zone.slice(1, 3)) > 23 || Number(zone.slice(4, 6)) > 59))) {
      throw new TypeError("回答日時が不正です。");
    }
    var millis = Date.parse(value);
    if (!Number.isFinite(millis)) throw new TypeError("回答日時が不正です。");
    return millis;
  }

  function getYesterdayInJapan(now) {
    var instant = now === undefined ? new Date() : now;
    var millis = instant instanceof Date ? instant.getTime() : timestampMillis(instant);
    if (!Number.isFinite(millis)) throw new TypeError("現在日時が不正です。");
    // UTC基準で9時間進めてから1日戻す。PCのタイムゾーンと曜日には依存しない。
    return new Date(millis + 9 * 60 * 60 * 1000 - 24 * 60 * 60 * 1000)
      .toISOString().slice(0, 10);
  }

  function validateSubmission(record, storeIds) {
    if (!record || typeof record !== "object" || Array.isArray(record)) {
      throw new TypeError("日報はオブジェクトにしてください。");
    }
    nonEmptyString(record.id, "回答ID");
    if (!storeIds.has(record.storeId)) throw new TypeError("未登録の店舗です。");
    validateBusinessDate(record.businessDate);
    METRICS.forEach(function (key) {
      // Number()や真偽値による既定値化をせず、未入力と数値の0を区別する。
      if (!Number.isSafeInteger(record[key]) || record[key] < 0) {
        throw new TypeError(LABELS[key] + "は0以上の安全な整数を入力してください。未入力は不可です。");
      }
    });
    if (record.notes !== undefined && record.notes !== null && typeof record.notes !== "string") {
      throw new TypeError("本部への連絡事項は文字列にしてください。");
    }
    timestampMillis(record.submittedAt);
    return {
      id: record.id,
      storeId: record.storeId,
      businessDate: record.businessDate,
      salesYen: record.salesYen,
      visitors: record.visitors,
      sameDayCancellations: record.sameDayCancellations,
      notes: record.notes == null ? "" : record.notes,
      submittedAt: record.submittedAt
    };
  }

  function createSubmission(fields, systemMetadata, stores) {
    var registeredStores = validateStores(stores);
    if (!fields || typeof fields !== "object" || Array.isArray(fields)) {
      throw new TypeError("入力項目が不正です。");
    }
    var allowed = ["storeId", "businessDate", "salesYen", "visitors", "sameDayCancellations", "notes"];
    Object.keys(fields).forEach(function (key) {
      if (allowed.indexOf(key) === -1) {
        throw new TypeError("店舗の入力項目には指定できません：" + key);
      }
    });
    if (!systemMetadata) throw new TypeError("システム側の回答情報が必要です。");
    return validateSubmission(Object.assign({}, fields, {
      id: systemMetadata.id,
      submittedAt: systemMetadata.submittedAt
    }), new Set(registeredStores.map(function (store) { return store.id; })));
  }

  function aggregateDailyReports(options) {
    var stores = validateStores(options.stores);
    var targetDate = options.targetDate === undefined
      ? getYesterdayInJapan(options.now) : validateBusinessDate(options.targetDate);
    if (!Array.isArray(options.submissions)) throw new TypeError("日報一覧は配列にしてください。");
    var storeIds = new Set(stores.map(function (store) { return store.id; }));
    var recordIds = new Set();
    var latestByStore = new Map();

    options.submissions.forEach(function (source) {
      var record = validateSubmission(source, storeIds);
      if (recordIds.has(record.id)) throw new TypeError("回答IDが重複しています：" + record.id);
      recordIds.add(record.id);
      // 回答日時ではなく営業日で抽出する。元の配列も回答も変更しない。
      if (record.businessDate !== targetDate) return;
      var previous = latestByStore.get(record.storeId);
      // 同一時刻の場合は保存順で後の回答を採用し、結果を決定的にする。
      if (!previous || timestampMillis(record.submittedAt) >= timestampMillis(previous.submittedAt)) {
        latestByStore.set(record.storeId, record);
      }
    });

    var result = {
      targetDate: targetDate,
      label: options.label || "",
      totalStores: stores.length,
      submittedCount: latestByStore.size,
      missingStores: [],
      totals: { salesYen: 0, visitors: 0, sameDayCancellations: 0 },
      contacts: [],
      selectedSubmissions: []
    };
    stores.forEach(function (store) {
      var record = latestByStore.get(store.id);
      if (!record) {
        result.missingStores.push(store);
        return;
      }
      result.selectedSubmissions.push(record);
      METRICS.forEach(function (key) {
        var sum = result.totals[key] + record[key];
        if (!Number.isSafeInteger(sum)) throw new RangeError(LABELS[key] + "の合計が安全な整数の範囲を超えました。");
        result.totals[key] = sum;
      });
      if (record.notes.trim() !== "") {
        result.contacts.push({ storeId: store.id, storeName: store.name, text: record.notes.trim() });
      }
    });
    return result;
  }

  function formatReport(result) {
    function number(value) { return String(value).replace(/\B(?=(\d{3})+(?!\d))/g, ","); }
    var lines = [
      (result.label ? result.label + " " : "") + "日報集計",
      "対象日：" + result.targetDate,
      "提出店舗数：" + result.submittedCount + "／" + result.totalStores + "店舗",
      "未提出店舗：" + (result.missingStores.length
        ? result.missingStores.map(function (store) { return store.name; }).join("、") : "なし"),
      "",
      result.totalStores === 0 ? "集計対象店舗なし" : result.submittedCount === result.totalStores ? "全店合計" : "提出済み店舗の合計",
      "売上金額（税込）：" + number(result.totals.salesYen) + "円",
      "来店客数：" + number(result.totals.visitors) + "人",
      "当日キャンセル件数：" + number(result.totals.sameDayCancellations) + "件",
      "",
      "本部への連絡事項"
    ];
    if (!result.contacts.length) lines.push("記入なし");
    result.contacts.forEach(function (contact) {
      lines.push("・" + contact.storeName + "：" + contact.text.replace(/\r\n?/g, "\n").replace(/\n/g, "\n  "));
    });
    return lines.join("\n");
  }

  return {
    validateStores: validateStores,
    validateBusinessDate: validateBusinessDate,
    getYesterdayInJapan: getYesterdayInJapan,
    createSubmission: createSubmission,
    aggregateDailyReports: aggregateDailyReports,
    formatReport: formatReport
  };
});
