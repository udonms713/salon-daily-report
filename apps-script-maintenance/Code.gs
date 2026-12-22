// 保守・検証版：自動生成。直接編集せず npm run build:gas:maintenance を実行してください。

// 正本：src/report.js, src/sheet-adapter.js, src/account-input.js, src/account-resolver.js, src/store-timeline.js, gas/store-master.js, gas/store-delete.js, gas/runtime.js, gas/web.js, gas/web-accounts.js, gas/web-history.js, gas/web-chatwork.js, gas/business-date.js, gas/csv.js

// 追加正本：gas/store-setup.js, src/sheet-verification.js, gas/maintenance.js, gas/verification.js（サンプル・期待文は保守検証用だけ）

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


/* 登録画面とGASの共通規則。既存の回答照合は正規化だけを使用する。 */
var SalonAccountInput = (function () {
  "use strict";
  function normalizeEmail(value) { return typeof value === "string" ? value.trim().toLowerCase() : ""; }

  function validateChange(request, stores) {
    if (!request || typeof request !== "object" || Array.isArray(request) ||
        Object.keys(request).sort().join(",") !== "action,email,previousEmail,snapshot,storeId" ||
        Object.keys(request).some(function (key) { return typeof request[key] !== "string"; }) ||
        !["add", "edit", "remove"].includes(request.action) || !/^[a-f0-9]{64}$/.test(request.snapshot)) {
      return "操作内容を確認できません。";
    }
    var store = stores.find(function (item) { return item.id === request.storeId; });
    if (!store) return "指定された店舗がありません。";
    var previous = request.previousEmail;
    if (request.action === "add" ? previous !== "" :
        !previous || store.emails.filter(function (email) { return email === previous; }).length !== 1) {
      return "変更前の登録を一意に特定できません。店舗とメールアドレスを確認してください。";
    }
    if (request.action === "remove") return request.email === "" ? "" : "解除内容が不正です。";
    var email = normalizeEmail(request.email);
    if (!email) return "メールアドレスを入力してください。";
    var parts = email.split("@");
    if (email.length > 254 || parts.length !== 2 || parts[0].length > 64 ||
        /[\x00-\x1f\x7f]/.test(request.email) || !/^[a-z0-9_][a-z0-9._%+'-]*$/.test(parts[0]) ||
        parts[0].endsWith(".") || email.includes("..") || !parts[1].includes(".") ||
        parts[1].split(".").some(function (label) { return !/^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$/.test(label); })) {
      return "メールアドレスの形式を確認してください。";
    }
    if (email === previous) return "変更前と異なるメールアドレスを入力してください。";
    if (store.emails.includes(email)) return "この店舗に登録済みのメールアドレスです。";
    if (stores.some(function (item) { return item.emails.includes(email); })) {
      return "別の店舗に登録済みのメールアドレスです。";
    }
    return "";
  }
  return { normalizeEmail: normalizeEmail, validateChange: validateChange };
})();
if (typeof module === "object" && module.exports) module.exports = SalonAccountInput;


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


/* 店舗の変更履歴を営業日ごとの状態に変換する。Node、Web、GASで共用。 */
var StoreTimeline = (function () {
  "use strict";
  function businessDay(value) {
    if (typeof value !== "string" || !/^\d{4}-\d\d-\d\d$/.test(value) || value.startsWith("0000") ||
        !Number.isFinite(Date.parse(value)) || new Date(value).toISOString().slice(0,10) !== value) {
      throw Error("実在する適用日を指定してください。");
    }
    return value;
  }

  function displayName(value) {
    if (typeof value !== "string" || !value.trim() || value !== value.trim() ||
        /^[=+@'−-]|[\x00-\x1f\x7f-\x9f\u00ad\u061c\u180e\u200b-\u200f\u2028-\u202e\u2060-\u206f\ufeff<>\[\]]/u.test(value.normalize("NFKC"))) {
      throw Error("名称の空白、制御文字、記号、数式の開始文字を確認してください。");
    }
    return value;
  }

  function compileTimeline(rows) {
    var byId = new Map(), owners = new Map(), titles = [];
    rows.forEach(function (row) {
      if (!Array.isArray(row) || row.length !== 5 || row.some(function (v) { return typeof v !== "string"; })) throw Error("店舗履歴の形式が不正です。");
      var id = row[0], name = displayName(row[1]), action = row[2], date = businessDay(row[3]), time = row[4];
      if (!Number.isFinite(Date.parse(time))) throw Error("登録日時を確認してください。");
      if (action === "title") {
        if (id || (titles.length && date < titles[titles.length-1].date)) throw Error("表示名の適用日が前回より前です。");
        titles.push({date:date,name:name});
        return;
      }
      var store = byId.get(id);
      if (!/^[a-zA-Z0-9][a-zA-Z0-9_-]*$/.test(id)) throw Error("店舗IDを確認してください。");
      if (action === "add") {
        if (store) throw Error("登録済みの店舗です。");
        store = {id:id, events:[], registered:time, start:date, original:name};
        byId.set(id,store);
      } else {
        if (!store || !["rename","stop","resume"].includes(action)) throw Error("対象店舗または操作が不正です。");
        if (date < store.last || (action !== "rename" && date <= store.since)) throw Error("直近の適用日と営業期間を確認してください。");
        if (action === "rename" ? name === store.name : name !== store.name || (action === "stop") !== store.active) {
          throw Error("変更前後の名称または営業状態が不正です。");
        }
      }
      var key = name.normalize("NFKC").toLowerCase().replace(/\s/g,"");
      if (owners.has(key) && owners.get(key) !== id) throw Error("過去または現在の店舗名と重複しています。");
      owners.set(key,id);
      if (action !== "rename") {
        store.active = action !== "stop";
        store.since = date;
      }
      store.last = date;
      store.updated = time;
      store.name = name;
      store.events.push({date:date,action:action,name:name,active:store.active});
    });
    var all = Array.from(byId.values());
    function effective(list,date) {
      for (var i=list.length-1;i>=0;i--) if (list[i].date<=date) return list[i];
    }
    return {
      all:all, titles:titles,
      at:function (id,date) { var s=byId.get(id); return s && effective(s.events,date); },
      label:function (date) { var t=effective(titles,date); return t ? t.name : ""; },
      stores:function (date) {
        businessDay(date);
        var stores=[];
        all.forEach(function (s) {
          var e=effective(s.events,date);
          if (e && e.active) stores.push({id:s.id,name:e.name});
        });
        return stores;
      }
    };
  }
  // 全店に同じ接頭語がある場合だけ短縮する。個別名称中の空白は保持する。
  function shortName(store,stores) {
    var match=/^\S+\s+/.exec(store.name);
    if (!match || stores.length<2 || !stores.every(function(s){return s.name.startsWith(match[0]);})) return store.name;
    return store.name.slice(match[0].length);
  }
  return {compile:compileTimeline, date:businessDay, name:displayName, shortName:shortName};
})();
if (typeof module === "object" && module.exports) module.exports = StoreTimeline;


/* Google専用の入出力。店舗マスターと集計処理はビルド時に共通ソースから取り込む。 */
var SALON_KEYS_ = {
  form: "salon.formId", spreadsheet: "salon.spreadsheetId",
  responseSheet: "salon.responseSheetId", previewSheet: "salon.previewSheetId",
  items: "salon.itemIds", smoke: "salon.smoke",
  accounts: "salon.accountsSheetId", saved: "salon.savedSheetId",
  legacyForm: "salon.legacyFormId", legacyResponse: "salon.legacyResponseSheetId",
  emailApproval: "salon.emailApproval", previewVersion: "salon.previewVersion",
  sendSheet: "salon.chatworkHistorySheetId",
  accountsVersion: "salon.accountsVersion", history: "salon.historySheetId", dates: "salon.dateCorrectionSheetId"
};
var SALON_PREVIEW_NAME_ = "本部報告プレビュー";
// 日次トリガーの実行時間（日本時間のこの時刻から1時間の間）。
var SALON_DAILY_HOUR_ = 8;

function salonWithLock_(action) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  storeCache_=null;
  try { return action(); } finally { storeCache_=null; lock.releaseLock(); }
}


function salonSheetById_(ss, id) {
  var found = ss.getSheets().filter(function (sheet) { return String(sheet.getSheetId()) === String(id); });
  if (found.length !== 1) throw new Error("保存済みのシートが見つかりません。ID：" + id);
  return found[0];
}


function salonRequireJapan_(ss) {
  if (ss.getSpreadsheetTimeZone() !== SalonSheetAdapter.TIME_ZONE ||
      Session.getScriptTimeZone() !== SalonSheetAdapter.TIME_ZONE) {
    throw new Error("スプレッドシートとApps ScriptのタイムゾーンをAsia/Tokyoにしてください。");
  }
}


function salonDestinationId_(form) {
  try {
    return form.getDestinationId();
  } catch (error) {
    // Googleは未連携でも例外を返す。権限エラー等を未設定と誤認して付け替えない。
    if (/フォームに応答先がありません|form has no response destination/i.test(String(error.message))) return null;
    throw error;
  }
}


function salonInvalidateEmailApproval_(properties) {
  if (properties.getProperty(SALON_KEYS_.emailApproval) !== null) properties.deleteProperty(SALON_KEYS_.emailApproval);
}


// 表示タイトルではなく、保存済みフォームIDと設問ID・名称・型で対象を同定する。
function salonCheckCurrentForm_(form, properties, allowPartial) {
  var schema = SalonAccounts.FORM_FIELDS;
  var ids = JSON.parse(properties.getProperty(SALON_KEYS_.items) || "{}");
  var items = form.getItems();
  if (form.getId() !== properties.getProperty(SALON_KEYS_.form) ||
      form.getId() === properties.getProperty(SALON_KEYS_.legacyForm) || !ids || Array.isArray(ids)) {
    throw new Error("対象フォームを特定できません。既存データは変更しません。");
  }
  if (Object.keys(ids).some(function (key) { return !schema.some(function (field) { return field.key === key; }); }) ||
      !items.length || items.length > schema.length || !items.every(function (item) {
        return schema.some(function (field) {
          return String(ids[field.key]) === String(item.getId()) && item.getTitle() === field.title && item.getType() === FormApp.ItemType[field.kind];
        });
      }) || Object.keys(ids).length !== items.length || !Object.keys(ids).every(function (key) {
        var field = schema.filter(function (candidate) { return candidate.key === key; })[0];
        return items.filter(function (item) {
          return String(item.getId()) === String(ids[key]) && item.getTitle() === field.title && item.getType() === FormApp.ItemType[field.kind];
        }).length === 1;
      })) throw new Error("未管理の設問、または保存済み設問と対象フォームが一致しません。自動で作り直しません。");
  if (!allowPartial && (items.length !== schema.length || !schema.every(function (field) {
    return items.filter(function (item) { return String(item.getId()) === String(ids[field.key]) && item.getTitle() === field.title; }).length === 1;
  }))) throw new Error("保存済みの5設問を確認できません。");
}


function salonCheckDestination_(ss, form, properties) {
  var destination = salonDestinationId_(form);
  if (destination && destination !== ss.getId()) throw new Error("回答先が別ファイルに変更されています。付け替えません。");
  var saved = properties.getProperty(SALON_KEYS_.responseSheet);
  if (saved) {
    var sheet = salonSheetById_(ss, saved);
    if (!destination || !sheet.getFormUrl() || FormApp.openByUrl(sheet.getFormUrl()).getId() !== form.getId()) {
      throw new Error("保存済み回答先とフォームの対応を確認できません。");
    }
  }
  var matches = ss.getSheets().filter(function (sheet) {
    var url = sheet.getFormUrl(); return url && FormApp.openByUrl(url).getId() === form.getId();
  });
  if (matches.length > 1 || (!destination && matches.length)) throw new Error("回答先の連携状態が一意ではありません。");
}


function salonEmailApproval_(form, properties) {
  var reason = "管理者によるメール収集方式の確認が必要です。";
  try {
    salonCheckCurrentForm_(form, properties, false);
    // オン/オフを調べるだけであり、「確認済み」方式の本人確認証明には使わない。
    if (!form.collectsEmail()) {
      salonInvalidateEmailApproval_(properties);
      return { confirmed: false, collectionOn: false, reason: "メール収集が停止しています。設定後に管理者の再確認が必要です。" };
    }
    var saved;
    try { saved = JSON.parse(properties.getProperty(SALON_KEYS_.emailApproval) || "null"); }
    catch (error) { saved = null; }
    if (saved && saved.formId === form.getId() && typeof saved.confirmedAt === "string" &&
        Number.isFinite(Date.parse(saved.confirmedAt)) && new Date(saved.confirmedAt).toISOString() === saved.confirmedAt &&
        Date.parse(saved.confirmedAt) <= Date.now()) {
      return { confirmed: true, collectionOn: true, confirmedAt: saved.confirmedAt };
    }
    salonInvalidateEmailApproval_(properties);
    return { confirmed: false, collectionOn: true, reason: reason };
  } catch (error) {
    salonInvalidateEmailApproval_(properties);
    reason = "対象フォームまたはメール収集状態を確認できません。管理者の再確認が必要です。";
  }
  return { confirmed: false, collectionOn: false, reason: reason };
}


function salonResponseSheet_(ss, form, properties) {
  var saved = properties.getProperty(SALON_KEYS_.responseSheet);
  if (saved) {
    var existing = salonSheetById_(ss, saved);
    if (!existing.getFormUrl() || FormApp.openByUrl(existing.getFormUrl()).getId() !== form.getId()) {
      throw new Error("保存済み回答シートとフォームの対応が変更されています。");
    }
    return existing;
  }
  // 回答先の作成反映が遅くてもsetDestinationを繰り返さない。
  for (var attempt = 0; attempt < 8; attempt++) {
    var linked = ss.getSheets().filter(function (sheet) {
      var url = sheet.getFormUrl();
      return url && FormApp.openByUrl(url).getId() === form.getId();
    });
    if (linked.length > 1) throw new Error("同一フォームの回答シートが複数あります。自動で選びません。");
    if (linked.length === 1) {
      properties.setProperty(SALON_KEYS_.responseSheet, String(linked[0].getSheetId()));
      return linked[0];
    }
    SpreadsheetApp.flush();
    Utilities.sleep(250);
  }
  throw new Error("回答先シートの反映待ちです。少し待ってsetupTestEnvironmentを再実行してください。");
}


function salonEnvironment_() {
  var properties = PropertiesService.getScriptProperties();
  var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
  var formId = properties.getProperty(SALON_KEYS_.form);
  if (!ssId || !formId) throw new Error("先にsetupTestEnvironmentを実行してください。");
  var ss;
  var form;
  try {
    ss = SpreadsheetApp.openById(ssId);
    salonRequireJapan_(ss);
    form = FormApp.openById(formId);
    salonCheckCurrentForm_(form, properties, false);
    salonCheckDestination_(ss, form, properties);
    if (salonDestinationId_(form) !== ss.getId()) throw new Error("フォームの回答先が変更されています。");
  } catch (error) { salonInvalidateEmailApproval_(properties); throw error; }
  return { ss: ss, form: form, properties: properties,
    response: salonResponseSheet_(ss, form, properties),
    accounts: salonSheetById_(ss, properties.getProperty(SALON_KEYS_.accounts)),
    saved: salonSheetById_(ss, properties.getProperty(SALON_KEYS_.saved)),
    preview: salonSheetById_(ss, properties.getProperty(SALON_KEYS_.previewSheet)) };
}


/** フォーム送信トリガー専用。実行者ではなく、その回答のメールを使用する。 */
function onSalonFormSubmit_(event) {
  return salonWithLock_(function () {
    var properties = PropertiesService.getScriptProperties();
    if (!event || !event.source || event.source.getId() !== properties.getProperty(SALON_KEYS_.form) || !event.response) {
      throw new Error("対象フォームの送信イベントが必要です。手動実行では回答を作りません。");
    }
    // フォームやシートの生例外に回答内容が含まれても、トリガーには失敗箇所だけを返す。
    var phase = "対象の確認";
    try {
      var environment = salonEnvironment_();
      var approval = salonEmailApproval_(environment.form, properties);
      phase = "回答の取得・照合";
      var response = event.response;
      if (!response.getId()) throw new Error("送信済み回答IDがありません。");
      var responseId = environment.form.getId() + ":" + response.getId();
      var existing = environment.saved.getDataRange().getValues();
      if (existing.slice(1).some(function (row) { return row[0] === responseId; })) return;
      var ids = JSON.parse(environment.properties.getProperty(SALON_KEYS_.items));
      var fields = {};
      response.getItemResponses().forEach(function (answer) {
        SalonAccounts.FORM_FIELDS.forEach(function (field) {
          if (String(answer.getItem().getId()) === String(ids[field.key])) fields[field.key] = answer.getResponse();
        });
      });
      var metadata = { responseId: responseId, submittedAt: response.getTimestamp(), email: "",
        emailSetupConfirmed: approval.confirmed, emailConfirmationError: approval.reason };
      try { metadata.email = response.getRespondentEmail() || ""; }
      catch (error) {
        salonInvalidateEmailApproval_(properties);
        metadata.emailSetupConfirmed = false;
        metadata.emailConfirmationError = "回答者メールを取得できません。管理者の再確認が必要です。";
      }
      var submittedMillis = Date.parse(SalonSheetAdapter.timestampFromCell(metadata.submittedAt));
      if (approval.confirmed && (!Number.isFinite(submittedMillis) || submittedMillis <= Date.parse(approval.confirmedAt))) {
        metadata.emailSetupConfirmed = false;
        metadata.emailConfirmationError = "管理者の設定確認日時以前に送信された回答です。再回答してください。";
      }
      var row = SalonAccounts.createSavedRow(fields, metadata, environment.accounts.getDataRange().getValues(), salonMaster_().config.all);
      // setValuesは先頭=を数式として解釈するため、自由記述は文字列として保存する。
      var literal = row.map(function (value) { return typeof value === "string" && value.charAt(0) === "=" ? "'" + value : value; });
      phase = "書き込み範囲の確認";
      var rowNumber = environment.saved.getLastRow() + 1;
      // 履歴台帳と同じく、最終行を使い切った時だけロック内でまとめて拡張する。
      var maxRows = environment.saved.getMaxRows();
      if (rowNumber > maxRows) {
        phase = "行追加";
        environment.saved.insertRowsAfter(maxRows, 100);
      }
      phase = "書き込み";
      environment.saved.getRange(rowNumber, 1, 1, literal.length).setValues([literal]);
      environment.saved.getRange(rowNumber, 2).setNumberFormat("yyyy-MM-dd HH:mm:ss");
      SpreadsheetApp.flush();
      return row;
    } catch (_) {
      throw new Error("日報保存の" + phase + "に失敗しました。回答原本と保存状態を確認してください。");
    }
  });
}


function salonTouchPreview_() {
  PropertiesService.getScriptProperties().setProperty(SALON_KEYS_.previewVersion, Utilities.getUuid());
}

function salonPreviewFailure_(sheet, error) {
  // サービスの例外本文にはセル値等が含まれ得る。出力は診断に必要な分類と行番号に限る。
  var text = String(error && error.message || "");
  var row = text.match(/^(日報保存|回答シート)の[0-9]+行目/);
  var reason = "集計元のデータと設定を確認してください。";
  if (row) reason = row[0] + "を確認してください。";
  else if (/^営業日/.test(text)) reason = "営業日に実在する日付を指定してください。";
  else if (/unavailable/i.test(text)) reason = "集計元を開けません（unavailable）。";
  else if (/^日報保存/.test(text)) reason = "日報保存の内容を確認してください。";
  else if (/履歴/.test(text)) reason = "回答・訂正履歴を確認してください。";
  var message = "報告文を生成できませんでした。\n" + reason;
  if (sheet) {
    try {
      salonTouchPreview_();
      sheet.getRange("C5").setValue("集計失敗");
      sheet.getRange("C6").setValue("");
      sheet.getRange("B8").setValue(message);
    } catch (_) { return new Error("集計失敗。プレビューの状態を記録できませんでした。"); }
  }
  return new Error(message);
}


function salonDateChanged_(sheet) {
  salonTouchPreview_();
  sheet.getRange("C5").setValue("日付変更・再集計待ち");
  sheet.getRange("C6").setValue("");
  var message = "対象営業日を変更しました。C7をチェックして再集計してください。";
  try { SalonSheetAdapter.businessDateFromCell(sheet.getRange("C4").getValue()); }
  catch (_) { message = "対象営業日に実在する日付を指定してください。"; }
  sheet.getRange("B8").setValue(message);
}


// 呼出側でスクリプトロックを1回取得する。集計と報告文の生成は既存の共通処理だけを使う。
function salonPreview_(environment, targetDate, mode, calculated) {
  var sheet = environment.preview;
  try {
    var originalDate = String(sheet.getRange("C4").getValue());
    var originalCheckbox = sheet.getRange("C7").getValue();
    salonTouchPreview_();
    sheet.getRange("C5").setValue("集計中");
    sheet.getRange("C6").setValue("");
    sheet.getRange("B8").setValue("集計中です。");
    var date = targetDate === undefined ? SalonDailyReport.getYesterdayInJapan() : SalonSheetAdapter.businessDateFromCell(targetDate);
    // 営業日訂正の同一ロック内で両日を集計済みなら、選択日の結果をそのまま保存する。
    if (calculated && calculated.targetDate !== date) throw new Error("再集計対象の日付が一致しません。");
    var result = calculated || salonHistoryDay_(salonHistoryRecords_(environment).rows, date);
    var output = { result: result, message: SalonDailyReport.formatReport(result) };
    // ロックはユーザーのセル編集を止めない。集計中にC4が変わったら旧日付の結果を表示しない。
    if (String(sheet.getRange("C4").getValue()) !== originalDate || sheet.getRange("C7").getValue() !== originalCheckbox) {
      salonDateChanged_(sheet);
      return { cancelled: true, message: sheet.getRange("B8").getValue() };
    }
    sheet.getRange("C4").setNumberFormat("@").setValue(date);
    sheet.getRange("B8").setValue(output.message);
    environment.properties.setProperty("salon.previewMaster",salonMaster_().version);
    sheet.getRange("C6").setValue(Utilities.formatDate(new Date(), SalonSheetAdapter.TIME_ZONE, "yyyy-MM-dd HH:mm:ss"));
    sheet.getRange("C5").setValue("生成済み（" + (mode || "手動再集計") + "）");
    console.log((mode === "自動集計" ? "自動集計" : "手動再集計") + " " + date + " 提出" + result.submittedCount + "店舗");
    return output;
  } catch (error) {
    // 前回成功した報告が最新と誤認されないようにする。
    throw salonPreviewFailure_(sheet, error);
  }
}


// フォームや回答を変更せず、保存済みの対象だけを開く。シートIDの0も有効。
function salonDailyTarget_() {
  var properties = PropertiesService.getScriptProperties();
  var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
  var sheetId = properties.getProperty(SALON_KEYS_.previewSheet);
  if (ssId === null || ssId === "" || sheetId === null || sheetId === "") {
    throw new Error("既存のスプレッドシートとプレビューシートの設定が必要です。");
  }
  var ss = SpreadsheetApp.openById(ssId);
  salonRequireJapan_(ss);
  var sheet = salonSheetById_(ss, sheetId);
  if (sheet.getRange("B2").getValue() !== "本部向け報告文プレビュー") {
    throw new Error("対象の本部報告プレビューを確認できません。上書きしません。");
  }
  return { ss: ss, preview: sheet };
}


function salonDailyCheckbox_(range) {
  var rule = range.getDataValidation();
  if (!rule || rule.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.CHECKBOX) return false;
  var values = rule.getCriteriaValues();
  return values.length === 0 || (values.length === 2 && values[0] === true && values[1] === false);
}


function salonDailyPreview_(sheet, automatic) {
  try {
    var date = automatic ? SalonDailyReport.getYesterdayInJapan() : sheet.getRange("C4").getValue();
    if (automatic) sheet.getRange("C4").setNumberFormat("@").setValue(date);
    var originalDate = String(sheet.getRange("C4").getValue());
    var originalCheckbox = sheet.getRange("C7").getValue();
    var environment = salonEnvironment_();
    if (String(sheet.getRange("C4").getValue()) !== originalDate || sheet.getRange("C7").getValue() !== originalCheckbox) {
      salonDateChanged_(sheet);
      return { cancelled: true, message: sheet.getRange("B8").getValue() };
    }
  } catch (error) { throw salonPreviewFailure_(sheet, error); }
  return salonPreview_(environment, date, automatic ? "自動集計" : "手動再集計");
}


/** 時間主導型トリガー用。8時は締切ではなく、実行時点の保存回答を集計する。 */
function runDailyReports_() {
  return salonWithLock_(function () {
    var target, output;
    try {
      target = salonDailyTarget_();
      output = salonDailyPreview_(target.preview, true);
    } catch (error) {
      salonMorningDelivery_(target, null);
      throw target ? error : salonPreviewFailure_(null, error);
    }
    salonMorningDelivery_(target, output);
    return output.message;
  });
}


/** 対象スプレッドシートのインストール型編集トリガー専用。 */
function onDailyReportEdit_(event) {
  var properties = PropertiesService.getScriptProperties();
  if (!event || !event.source || !event.range ||
      event.source.getId() !== properties.getProperty(SALON_KEYS_.spreadsheet)) return;
  var sheet = event.range.getSheet();
  var previewId = properties.getProperty(SALON_KEYS_.previewSheet);
  if (previewId === null || previewId === "" || String(sheet.getSheetId()) !== previewId ||
      sheet.getParent().getId() !== event.source.getId()) return;
  var range = event.range;
  var dateEdited = range.getRow() <= 4 && range.getLastRow() >= 4 && range.getColumn() <= 3 && range.getLastColumn() >= 3;
  var checked = range.getRow() === 7 && range.getColumn() === 3 && range.getNumRows() === 1 && range.getNumColumns() === 1 &&
    event.value === "TRUE" && salonDailyCheckbox_(range) && range.isChecked() === true;
  if (!dateEdited && !checked) return;
  try {
    return salonWithLock_(function () {
      var target = salonDailyTarget_();
      if (dateEdited) { salonDateChanged_(target.preview); return; }
      if (target.preview.getRange("C7").isChecked() !== true) return;
      return salonDailyPreview_(target.preview, false).message;
    });
  } finally {
    if (checked) sheet.getRange("C7").setValue(false);
  }
}

function salonAccountNameFormula_() {
  // 最新の登録名を表示する。営業日の名称は履歴から別に解決する。
  return `=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,SORT('店舗マスター'!A2:B,ROW('店舗マスター'!A2:A),FALSE),2,FALSE),"未登録の店舗ID")))`;
}


/* 本部Webアプリ。保存済みプレビューの読取と指定日の再集計。 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Headquarters")
    .setTitle("本部向け日報プレビュー")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function salonWebGeneratedAt_(value) {
  if (Object.prototype.toString.call(value) === "[object Date]") {
    if (!Number.isFinite(value.getTime())) return "";
    return Utilities.formatDate(value, SalonSheetAdapter.TIME_ZONE, "yyyy-MM-dd HH:mm:ss");
  }
  if (typeof value !== "string") return "";
  var match = value.match(/^(\d{4}-\d{2}-\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
  if (!match || Number(match[2]) > 23 || Number(match[3]) > 59 || Number(match[4]) > 59) return "";
  try { SalonDailyReport.validateBusinessDate(match[1]); } catch (error) { return ""; }
  return value;
}

/** Web画面から呼ぶ読取専用入口。Date等を返さず、JSON転送可能な値だけを返す。 */
function salonReadHeadquartersPreview_(target, room, ledger) {
      // C4/C5/C6/B8を1回の読取で取得する。書込側と同じロックを使う。
      var master=salonMaster_();
      var values = target.preview.getRange("B4:C8").getValues();
      var result = { label:master.config.label(SalonSheetAdapter.businessDateFromCell(new Date())), businessDate: "", yesterday: SalonDailyReport.getYesterdayInJapan(),
        snapshot: salonWebSnapshot_(values),
        status: typeof values[1][1] === "string" ? values[1][1] : "状態不明",
        generatedAt: "", report: "", canCopy: false, warning: "", message: "" };
      if (!master.config.all.length) {
        result.businessDate=result.yesterday;
        result.status="店舗未登録"; result.message="店舗管理で最初の店舗を登録してください。";
        return result;
      }
      if (values[3][1] === true) {
        result.status = "日付変更・再集計待ち";
        result.message = "スプレッドシートの再集計待ちです。処理後に再読み込みしてください。";
      }
      try { result.businessDate = SalonSheetAdapter.businessDateFromCell(values[0][1]); }
      catch (error) {
        result.status = "対象日不一致";
        result.message = "対象営業日が空欄または不正です。本部報告プレビューのC4を確認してください。";
        return result;
      }
      if (result.businessDate !== result.yesterday) {
        result.warning = "対象営業日は日本時間の前日（" + result.yesterday + "）ではありません。日付を確認してください。";
      }
      if (["生成済み（自動集計）", "生成済み（手動再集計）"].indexOf(result.status) === -1) {
        result.message = "集計が正常に完了していないため、報告文を表示・コピーできません。状態を確認してから再読み込みしてください。";
        return result;
      }
      var report = values[4][0];
      var lines = typeof report === "string" ? report.split(/\r\n|\n|\r/) : [];
      var label = master.config.label(result.businessDate);
      result.label=label;
      var savedVersion=master.props.getProperty("salon.previewMaster");
      if ((savedVersion && savedVersion!==master.version) || lines[0] !== (label ? label+" " : "")+"日報集計" || lines[1] !== "対象日：" + result.businessDate) {
        result.status = "対象日不一致";
        result.message = "対象営業日と報告文の日付が一致しないか、報告文を確認できません。シートで再集計してください。";
        return result;
      }
      var generatedAt = salonWebGeneratedAt_(values[2][1]);
      if (!generatedAt) {
        result.status = "集計状態の確認が必要";
        result.message = "生成日時を確認できないため、報告文を表示・コピーできません。シートで再集計してください。";
        return result;
      }
      result.generatedAt = generatedAt;
      result.report = report; // 改行・空白を含めてシートの全文をそのまま渡す。
      result.canCopy = true;
      try {
        if (!salonStoresOn_(result.businessDate).length) {
          result.chatwork={status:"対象店舗なし",canSend:false};
          return result;
        }
        result.chatwork = salonSendStatus_(target.ss, result, room, ledger);
      } catch (_) {
        result.chatwork = { status: "送信履歴要確認", canSend: false };
      }
      return result;
}

// 同じロック下で読んだC4/C5/C6/B8を比較する。認証用の秘密値ではなく更新競合の検知用。
function salonWebSnapshot_(values) {
  var state = [values[0][1], values[1][1], values[2][1], values[3][1], values[4][0],
    PropertiesService.getScriptProperties().getProperty(SALON_KEYS_.previewVersion)];
  return salonDigest_(state);
}

function salonDigest_(state) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(state), Utilities.Charset.UTF_8)
    .map(function (byte) { return ("0" + (byte & 255).toString(16)).slice(-2); }).join("");
}

/** 保存済み結果の読取だけ。集計・書込は行わない。 */
function getHeadquartersPreview() {
  try {
    return salonWithLock_(function () { return salonReadHeadquartersPreview_(salonDailyTarget_()); });
  } catch (error) {
    throw new Error("プレビューを取得できませんでした。時間をおいて再読み込みしてください。");
  }
}

/** Webからの再集計専用。対象・モード・保存先はサーバー側で固定する。 */
function recalculateHeadquartersReport(request) {
  if (!request || Object.prototype.toString.call(request) !== "[object Object]" ||
      Object.keys(request).sort().join(",") !== "businessDate,snapshot" ||
      typeof request.snapshot !== "string" || !/^[a-f0-9]{64}$/.test(request.snapshot)) {
    throw new Error("再集計の指定を確認できません。再読み込みしてから操作してください。");
  }
  SalonDailyReport.validateBusinessDate(request.businessDate);
  var conflict = "別の操作で集計情報が更新されました。再読み込みしてから操作してください。";
  try {
    return salonWithLock_(function () {
      var target = salonDailyTarget_();
      var before = target.preview.getRange("B4:C8").getValues();
      if (before[3][1] === true || salonWebSnapshot_(before) !== request.snapshot) throw new Error(conflict);
      var environment = salonEnvironment_();
      if (salonWebSnapshot_(target.preview.getRange("B4:C8").getValues()) !== request.snapshot) throw new Error(conflict);
      salonPreview_(environment, request.businessDate, "手動再集計");
      return salonReadHeadquartersPreview_(target);
    });
  } catch (error) {
    if (error.message === conflict) throw new Error(conflict);
    throw new Error("再集計できませんでした。状態を確認するため再読み込みしてください。自動で再送は行いません。");
  }
}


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


/* 旧回答と照合時点の保存回答を読む。取消履歴は初回操作時だけ別シートに作る。 */
var SALON_HISTORY_NAME_ = "回答取消履歴";
var SALON_HISTORY_HEADERS_ = ["回答ID", "回答照合値", "操作", "操作日時"];

function salonHistoryRecords_(env, guard) {
  var master=salonMaster_().config;
  var legacyId = env.properties.getProperty(SALON_KEYS_.legacyResponse);
  var legacy = legacyId ? salonSheetById_(env.ss, legacyId) : env.response;
  var values = legacy.getDataRange().getValues();
  var rows = values[0].indexOf("店舗名") < 0 ? [] :
    SalonSheetAdapter.rowsToSubmissions(values, { stores: master.all.map(function (s) {return {id:s.id,name:s.original};}), sheetId: legacy.getSheetId() });
  var saved = env.saved.getDataRange().getValues();
  var accepted = SalonAccounts.savedRowsToSubmissions(saved, master.all);
  var columns = SalonAccounts.SAVED_HEADERS.map(function (name) { return saved[0].indexOf(name); });
  var byId = new Map(accepted.map(function (item) { return [item.id, item]; }));
  saved.slice(1).forEach(function (row) {
    if (row.every(function (v) { return v === "" || v == null; })) return;
    var v = columns.map(function (index) { return row[index]; });
    if (!v[0]) throw new Error("日報保存の回答IDがありません。");
    var id = "account:" + v[0];
    var item = byId.get(id);
    if (guard) guard(v);
    if (v[5] === "要確認") {
      // 正しい店舗が未確定のため、現在のアカウント表から推定しない。
      var date;
      try { date = SalonSheetAdapter.businessDateFromCell(v[7]); }
      catch (error) { date = String(v[7]); }
      item = { id: id, storeId: "", review: true, reason: String(v[6]), businessDate: date,
        submittedAt: SalonSheetAdapter.timestampFromCell(v[1]), salesYen: v[8], visitors: v[9],
        sameDayCancellations: v[10], notes: String(v[11]) };
    }
    item.email = String(v[2]);
    rows.push(item);
  });
  var index = new Map();
  rows.forEach(function (item, i) {
    if (index.has(item.id)) throw new Error("回答IDが重複しています。");
    index.set(item.id, item);
    item.order = i;
    item.cancelledAt = "";
    item.revision = 0;
  });
  var ledgerId = env.properties.getProperty(SALON_KEYS_.history);
  var sheet = ledgerId ? salonSheetById_(env.ss, ledgerId) : env.ss.getSheetByName(SALON_HISTORY_NAME_);
  if (sheet) {
    var log = sheet.getDataRange().getValues();
    if (!ledgerId || sheet.getName() !== SALON_HISTORY_NAME_ ||
        JSON.stringify(log[0]) !== JSON.stringify(SALON_HISTORY_HEADERS_)) {
      throw new Error("回答の除外履歴の設定を確認してください。");
    }
    log.slice(1).forEach(function (entry) {
      var item = index.get(entry[0]);
      if (!item || entry[1] !== salonHistoryKey_(item) ||
          entry[2] !== (item.cancelledAt ? "復元" : "取消") || !Number.isFinite(Date.parse(entry[3]))) {
        throw new Error("回答と除外履歴が一致しません。シートを確認してください。");
      }
      item.cancelledAt = entry[2] === "取消" ? entry[3] : "";
      item.revision++;
    });
  }
  return { rows: rows, sheet: sheet, dateSheet: salonDateLedger_(env, index) };
}

// 旧回答の行番号が同じでも、内容が変わっていれば別の回答に操作を適用しない。
function salonHistoryKey_(r) {
  return salonDigest_([r.id, r.storeId, r.originalDate || r.businessDate, r.submittedAt, r.email, r.salesYen,
    r.visitors, r.sameDayCancellations, r.notes, r.reason]);
}

function salonHistoryDay_(rows, date) {
  return SalonDailyReport.aggregateDailyReports({ stores: salonStoresOn_(date), label:salonMaster_().config.label(date), targetDate: date,
    submissions: salonDateCandidates_(rows, date) });
}

function salonHistoryWarning_(row) {
  // 回答時刻を日本の暦日に変換し、日付同士を同じ基準の午前0時で比較する。
  var sent = SalonSheetAdapter.businessDateFromCell(new Date(row.submittedAt));
  var business = row.businessDate;
  try { SalonDailyReport.validateBusinessDate(business); }
  catch (error) { return "営業日が未入力または不正です。入力内容を確認してください。"; }
  var days = (Date.parse(sent + "T00:00:00Z") - Date.parse(business + "T00:00:00Z")) / 86400000;
  if (days === 0 || days === 1) return "";
  return "回答日は" + sent.replace(/-/g, "/") + "ですが、営業日は" + business.replace(/-/g, "/") + "です。" +
    (days < 0 ? "未来の営業日が指定されています。" : "回答日の" + days + "日前が指定されています。");
}

function salonHistoryTime_(value) {
  return value ? Utilities.formatDate(new Date(value), SalonSheetAdapter.TIME_ZONE, "yyyy-MM-dd HH:mm:ss") : "";
}

function salonHistoryWeek_(rows, end) {
  var last = end === "" ? SalonDailyReport.getYesterdayInJapan() : SalonDailyReport.validateBusinessDate(end);
  var days = [];
  for (var i = 0; i < 7; i++) {
    var date = new Date(Date.parse(last + "T00:00:00Z") - i * 86400000).toISOString().slice(0, 10);
    var group = rows.filter(function (r) { return r.businessDate === date && !r.review; });
    var result = salonHistoryDay_(group, date);
    var cells = salonMaster_().config.all.map(function (store) {
      var at=salonMaster_().config.at(store.id,date);
      if (!at || !at.active) return {state:"outside",sales:null,count:0,warning:false};
      var records = group.filter(function (r) { return r.storeId === store.id; });
      var current = result.selectedSubmissions.find(function (r) { return r.storeId === store.id; });
      var warning = records.some(function (r) { return !r.cancelledAt && salonHistoryWarning_(r); });
      // 通信で null の項目が省略されても、採用結果を金額とは独立して伝える。
      var state = current ? "submitted" : records.length ? "cancelled" : "missing";
      var cell = { state: state, sales: current ? current.salesYen : null, count: records.length, warning: warning };
      if (at.name!==(salonMaster_().config.at(store.id,last)||{}).name) cell.name=at.name;
      if (records.some(function (r) { return r.dateStack && r.dateStack.length; })) cell.dateAdjusted = true;
      return cell;
    });
    // 日報本文と同じ採用済みの連絡事項だけを、店舗IDで参照できる形で渡す。
    var notes = {};
    result.contacts.forEach(function (contact) { notes[contact.storeId] = contact.text; });
    days.push({ date: date, cells: cells, total:result.totalStores, submitted: result.submittedCount, totals: result.totals, notes: notes });
  }
  var alerts = rows.filter(function (row) { return row.review || (!row.cancelledAt && salonHistoryWarning_(row)); })
    .map(function (r) { return { storeName:(salonMaster_().config.at(r.storeId,r.businessDate)||{}).name || "", storeId: r.storeId, date: r.businessDate, time: salonHistoryTime_(r.submittedAt),
      review: !!r.review, cancelled: !!r.cancelledAt, warning: !!salonHistoryWarning_(r) }; })
    .sort(function (a, b) { return b.time.localeCompare(a.time); });
  return { stores: salonMaster_().config.all.map(function (s) {
    var e=salonMaster_().config.at(s.id,last);
    return {id:s.id,name:e ? e.name : s.original};
  }), days: days, alerts: alerts };
}

function salonHistoryDetail_(rows, storeId, date) {
  var group = rows.filter(function (r) { return r.storeId === storeId && r.businessDate === date; });
  if (storeId) {
    if (!salonMaster_().config.all.some(function (s) { return s.id === storeId; })) throw new Error("店舗を確認してください。");
    SalonDailyReport.validateBusinessDate(date);
  } else if (storeId !== "" || !group.length) throw new Error("対象回答がありません。");
  var snapshot = salonDigest_([salonMaster_().version,storeId, date, group]);
  var current = storeId && salonHistoryDay_(group, date).selectedSubmissions[0];
  var preferred = current && group.some(function (r) { return r.choice === current.id; }) &&
    group.every(function (r) { return r.cancelledAt || r.choice === current.id; });
  var records = group.map(function (r) {
    // 操作後の採用回答も保存時と同じ判定。回答者メールと訂正前の連絡事項は詳細にだけ渡す。
    var changed = group.map(function (other) {
      return other === r ? Object.assign({}, r, { cancelledAt: r.cancelledAt ? "" : "取消" }) : other;
    });
    var next = storeId && salonHistoryDay_(changed, date).selectedSubmissions[0];
    var warningReason = salonHistoryWarning_(r);
    return Object.assign({}, r, { selected: !!current && current.id === r.id, compared: !!preferred && r.choice === current.id, warning: !!warningReason, warningReason: warningReason,
      time: salonHistoryTime_(r.submittedAt), cancelledAt: salonHistoryTime_(r.cancelledAt),
      next: next ? { id: next.id, time: salonHistoryTime_(next.submittedAt), sales: next.salesYen } : null });
  });
  records.sort(function (a, b) { return Date.parse(b.submittedAt) - Date.parse(a.submittedAt) || b.order - a.order; });
  return { storeName:(salonMaster_().config.at(storeId,date)||{}).name || "", storeId: storeId, date: date, snapshot: snapshot, records: records };
}

function salonHistoryEnvironment_() {
  var target = salonDailyTarget_();
  var props = PropertiesService.getScriptProperties();
  target.properties = props;
  target.saved = salonSheetById_(target.ss, props.getProperty(SALON_KEYS_.saved));
  target.response = salonSheetById_(target.ss, props.getProperty(SALON_KEYS_.responseSheet));
  return target;
}

function getResponseHistory(request) {
  return salonWithLock_(function () {
    var rows = salonHistoryRecords_(salonHistoryEnvironment_()).rows;
    if (request && Object.keys(request).sort().join() === "date,storeId") {
      return salonHistoryDetail_(rows, request.storeId, request.date);
    }
    if (!request || Object.keys(request).join() !== "end") throw new Error("表示期間を確認してください。");
    return salonHistoryWeek_(rows, request.end);
  });
}

function setResponseCancellation(request) {
  if (!request || Object.keys(request).sort().join() !== "cancel,date,id,snapshot,storeId" ||
      typeof request.cancel !== "boolean" || typeof request.id !== "string") {
    throw new Error("集計から除外する回答、または集計に戻す回答を確認してください。");
  }
  return salonWithLock_(function () {
    var env = salonHistoryEnvironment_();
    var state = salonHistoryRecords_(env);
    var detail = salonHistoryDetail_(state.rows, request.storeId, request.date);
    var item = detail.records.find(function (r) { return r.id === request.id; });
    if (!item || request.snapshot !== detail.snapshot || !!item.cancelledAt === request.cancel) {
      return { saved: false, message: "回答が更新されました。再読み込みしてから確認してください。" };
    }
    var sheet = state.sheet;
    if (!sheet) {
      sheet = env.ss.insertSheet(SALON_HISTORY_NAME_);
      sheet.getRange(1, 1, 1, 4).setValues([SALON_HISTORY_HEADERS_]);
      env.properties.setProperty(SALON_KEYS_.history, String(sheet.getSheetId()));
    }
    var row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(row - 1, 100);
    var preview = env.preview, previewDate;
    try { previewDate = SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()); }
    catch (error) { previewDate = null; }
    var refresh = !item.review && previewDate === request.date;
    // 書込途中や再集計失敗でも、過去の成功結果をコピー可能な状態に残さない。
    if (refresh) {
      salonDateChanged_(preview);
      SpreadsheetApp.flush();
    }
    sheet.getRange(row, 1, 1, 4).setNumberFormat("@").setValues([[
      item.id, salonHistoryKey_(item), request.cancel ? "取消" : "復元", new Date().toISOString()
    ]]);
    SpreadsheetApp.flush();
    var completed = request.cancel ? "集計から除外しました。" : "集計に戻しました。";
    if (refresh) {
      try {
        if (preview.getRange("C7").getValue() === true ||
            SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()) !== previewDate ||
            salonPreview_(env, previewDate, "手動再集計").cancelled) {
          return { saved: true, message: completed + "プレビューの再集計を確認してください。" };
        }
        SpreadsheetApp.flush();
      } catch (error) {
        return { saved: true, message: completed + "日報を再集計できません。プレビューを確認してください。" };
      }
    }
    return { saved: true, message: completed };
  });
}


// 読み取り時にシートを作らない。全操作はプレビューと同じスクリプトロック内で行う。
var SALON_SEND_SHEET_ = "Chatwork送信履歴";
var SALON_SEND_HEADERS_ = ["送信管理ID", "営業日", "開始日時（日本時間）", "ルームID", "送信種別",
  "版", "送信本文", "原文SHA-256", "送信状態", "確定日時（日本時間）", "メッセージID", "エラー"];

// 既存ブックのIDは移行前に管理者が原本と照合して登録する。未登録では作成も送信もしない。
function salonSendRows_(ss, headerOnly) {
  try {
    var id = PropertiesService.getScriptProperties().getProperty(SALON_KEYS_.sendSheet);
    if (id === "NEW" && !ss.getSheetByName(SALON_SEND_SHEET_)) return {id:id, rows:[]};
    if (!id || !/^\d+$/.test(id)) return {error:"送信履歴要確認（シートID未登録・設定不一致）"};
    var sheet = salonSheetById_(ss, id);
    if (sheet.getName() !== SALON_SEND_SHEET_) return {error:"送信履歴要確認（シート名不一致）"};
    var range = sheet.getDataRange();
    var rows = headerOnly ? sheet.getRange(1, 1, 1, range.getLastColumn()).getValues() : range.getValues();
    if (JSON.stringify(rows.shift()) !== JSON.stringify(SALON_SEND_HEADERS_)) {
      return {error:"送信履歴要確認（見出し不一致）"};
    }
    if (!headerOnly && !rows.length) return {error:"送信履歴要確認（記録なし）"};
    return {id:id, sheet:sheet, rows:rows};
  } catch (_) {
    return {error:"送信履歴要確認（シート消失・取得失敗）"};
  }
}

function salonSendStatus_(ss, preview, room, history) {
  if (room === undefined) room = PropertiesService.getScriptProperties().getProperty("CHATWORK_ROOM_ID");
  if (!room || !/^[1-9][0-9]*$/.test(room) || !Number.isSafeInteger(Number(room))) {
    return { status: "送信先の設定不備", canSend: false };
  }
  var ledger = history || salonSendRows_(ss);
  if (ledger.error) return {status:ledger.error, canSend:false};
  var rows = ledger.rows;
  var latest, sent, blocked;
  for (var i = rows.length - 1; i >= 0; i--) {
    var row = rows[i];
    if (row[1] !== preview.businessDate || String(row[3]) !== room) continue;
    // 未確定行は処理中断・確定書込失敗の可能性がある。別実行からの再送を止める。
    if (!row[0] || (row[8] !== "送信済み" && row[8] !== "送信失敗")) {
      blocked = true;
      continue;
    }
    if (!latest) latest = row;
    if (!sent && row[8] === "送信済み") sent = row;
  }
  var digest = salonDigest_(preview.report);
  var changed = !!sent && sent[7] !== digest;
  var previous = sent ? sent[9] : "";
  if (blocked) return { status: "送信結果要確認", canSend: false, previous: previous, correction: changed };
  var status = sent ? "送信済み " + previous.slice(0, 16).replace(/-/g, "/") : "未送信";
  if (changed) status = "送信後に内容変更あり";
  if (latest && latest[8] === "送信失敗" && latest[7] === digest) status = "送信失敗";
  return {
    status: status, attempted: !!latest, canSend: !sent || changed, previous: previous, correction: changed,
    confirmation: salonDigest_([preview.snapshot, room, ledger.id, latest ? latest[0] : "", changed])
  };
}

function salonSendTime_() {
  return Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss");
}

// 通信前に永続化し、確定時もこの行の結果欄だけを更新する。
function salonDeliverReport_(target, preview, config, automatic, ledger) {
  var targetMaster=salonMaster_().version;
  var sheet = ledger.sheet;
  if (ledger.id === "NEW") {
    sheet = target.ss.insertSheet(SALON_SEND_SHEET_);
    sheet.getRange(1, 1, 1, SALON_SEND_HEADERS_.length).setValues([SALON_SEND_HEADERS_]);
    sheet.setFrozenRows(1);
    PropertiesService.getScriptProperties().setProperty(SALON_KEYS_.sendSheet, String(sheet.getSheetId()));
  }
  var n = sheet.getLastRow() + 1;
  if (n > sheet.getMaxRows()) sheet.insertRowsAfter(n - 1, 100);
  var correction = preview.chatwork.correction;
  var body = (correction ? "【訂正版】\n" : "") + preview.report;
  var id = Utilities.getUuid();
  var row = [id, preview.businessDate, salonSendTime_(), config.room, automatic ? "自動" : "手動", correction ? "訂正版" : "初回",
    body, salonDigest_(preview.report), "送信中", "", "", ""];
  sheet.getRange(n, 1, 1, row.length).setNumberFormat("@").setValues([row]);
  SpreadsheetApp.flush();

  // シートの直接編集にはスクリプトロックが効かない。本人照合とPOSTの直前に再確認する。
  var checked = salonSendRows_(target.ss, true);
  if (checked.error || checked.id !== String(sheet.getSheetId()) || sheet.getRange(n, 1).getValue() !== id) {
    throw new Error("送信履歴の変更");
  }
  var error = config.error || salonCheckMyChat_(config);
  var post;
  if (!error) {
    var now = salonChatworkConfig_();
    checked = salonSendRows_(target.ss, true);
    if (checked.error || checked.id !== String(sheet.getSheetId())) throw new Error("送信履歴の変更");
    if (salonMaster_(true).version !== targetMaster || (automatic && (PropertiesService.getScriptProperties().getProperty(SALON_AUTO_KEY_) !== "ON" ||
        preview.businessDate !== SalonDailyReport.getYesterdayInJapan())) || now.room !== config.room || now.token !== config.token ||
        sheet.getRange(n, 1).getValue() !== id ||
        salonWebSnapshot_(target.preview.getRange("B4:C8").getValues()) !== preview.snapshot) {
      error = "確認後に日報または送信設定が変わりました。再読み込みしてください。";
    } else {
      post = salonSendChatworkMessage_(config.token, config.room, body);
    }
  }
  var success = !!(post && post.messageId);
  var unknown = !error && !success && !post.refused;
  var status = success ? "送信済み" : unknown ? "送信結果要確認" : "送信失敗";
  if (unknown) error = "マイチャットを確認してください。自動再送しません。";
  if (!success && !error) error = post.error;
  if (sheet.getRange(n, 1).getValue() !== id) throw new Error("送信履歴の変更");
  sheet.getRange(n, 9, 1, 4).setValues([[status, unknown ? "" : salonSendTime_(), success ? post.messageId : "", error || ""]]);
  SpreadsheetApp.flush();
  return { status: status, message: success ? "Chatworkに送信しました。" : error };
}


// 呼出元が既存のスクリプトロックを保持する。自動は今回の集計結果、手動は確認値を照合する。
function salonSendReport_(target, request, output) {
  var automatic = !!output;
  var conflict = { status: "再確認が必要", message: "日報・送信先・送信履歴を再読み込みして確認してください。" };
  var config = salonChatworkConfig_();
  if (!config.room) return { status: "送信失敗", message: config.error };
  var ledger = salonSendRows_(target.ss);
  if (ledger.error) return {status:automatic ? "見送り（" + ledger.error + "）" : "再確認が必要", message:ledger.error};
  var preview = salonReadHeadquartersPreview_(target, config.room, ledger);
  if (automatic) {
    if (!preview.canCopy || preview.status !== "生成済み（自動集計）" ||
        preview.businessDate !== preview.yesterday || preview.businessDate !== output.result.targetDate ||
        preview.report !== output.message) return { status: "見送り（日報更新・日付不一致）" };
    if (preview.chatwork.previous || preview.chatwork.correction) return { status: "見送り（送信済み）" };
    if (preview.chatwork.attempted) return { status: "見送り（送信失敗後の再送禁止）" };
    if (!preview.chatwork.canSend) return { status: "見送り（送信履歴要確認）" };
  } else if (!preview.canCopy || preview.businessDate !== request.businessDate || preview.snapshot !== request.snapshot ||
      !preview.chatwork.canSend || preview.chatwork.confirmation !== request.confirmation) {
    return conflict;
  }
  return salonDeliverReport_(target, preview, config, automatic, ledger);
}

// 本文・ルームID・送信種別はWebから受け取らない。
function sendChatworkReport(request) {
  if (!request || Object.keys(request).sort().join() !== "businessDate,confirmation,snapshot" ||
      typeof request.confirmation !== "string" || !/^[a-f0-9]{64}$/.test(request.confirmation)) {
    return { status: "再確認が必要", message: "送信内容を再確認してください。" };
  }
  try {
    return salonWithLock_(function () { return salonSendReport_(salonDailyTarget_(), request, null); });
  } catch (_) {
    return { status: "送信結果要確認", message: "送信状態を確定できません。再送せず履歴とマイチャットを確認してください。" };
  }
}

var SALON_AUTO_KEY_ = "salon.chatworkAuto";
var SALON_AUTO_RESULT_ = "salon.chatworkAutoResult";

// 集計の成否を送信や結果記録の成否で上書きしない。外部のエラー本文は記録しない。
function salonMorningDelivery_(target, output) {
  var result;
  try {
    if (PropertiesService.getScriptProperties().getProperty(SALON_AUTO_KEY_) !== "ON") return;
  } catch (_) { result = "見送り（設定取得失敗）"; }
  if (!result) {
    try {
      if (!output || !output.result || output.cancelled) result = "見送り（集計失敗・中断）";
      else if (output.result.targetDate !== SalonDailyReport.getYesterdayInJapan()) result = "見送り（日付不一致）";
      else if (!(output.result.submittedCount > 0)) result = "見送り（提出0店舗）";
      else result = salonSendReport_(target, null, output).status;
    } catch (_) {
      result = "送信結果要確認";
    }
  }
  try {
    PropertiesService.getScriptProperties().setProperty(SALON_AUTO_RESULT_,
      salonSendTime_() + "　" + (output && output.result ? output.result.targetDate : SalonDailyReport.getYesterdayInJapan()) + "分　" + result);
  } catch (_) { console.log("自動送信結果を保存できません。送信履歴を確認してください。"); }
}

function salonRoomLabel_(room) {
  return /^[1-9][0-9]*$/.test(String(room)) && Number.isSafeInteger(Number(room))
    ? "マイチャット（末尾 " + String(room).slice(-4) + "）" : "送信先未設定・要確認";
}

function salonChatworkSettings_() {
  var props = PropertiesService.getScriptProperties();
  var setting = props.getProperty(SALON_AUTO_KEY_);
  var room = props.getProperty("CHATWORK_ROOM_ID");
  var last = props.getProperty(SALON_AUTO_RESULT_);
  return {
    enabled: setting === "ON", snapshot: salonDigest_([setting, room]),
    destination: salonRoomLabel_(room), timing: "毎朝 " + SALON_DAILY_HOUR_ + "時台（日本時間）の前日分集計後",
    last: last || "実行記録なし"
  };
}

function getChatworkSettings() {
  try { return salonChatworkSettings_(); }
  catch (_) { throw new Error("設定を取得できません。再読み込みしてください。"); }
}

function saveChatworkSettings(request) {
  if (!request || Object.keys(request).sort().join() !== "enabled,snapshot" || typeof request.enabled !== "boolean") {
    throw new Error("設定内容を確認してください。");
  }
  try {
    return salonWithLock_(function () {
      var current = salonChatworkSettings_();
      if (current.snapshot !== request.snapshot) throw new Error("競合");
      PropertiesService.getScriptProperties().setProperty(SALON_AUTO_KEY_, request.enabled ? "ON" : "OFF");
      return salonChatworkSettings_();
    });
  } catch (_) { throw new Error("保存結果を確認できません。設定を再読み込みしてください。"); }
}

// 過去の行に含まれる任意のエラー文字列をクライアントに渡さない。
function salonSendErrorLabel_(row) {
  if (row[8] === "送信済み") return "";
  if (row[8] === "送信中" || row[8] === "送信結果要確認") return "再送せずマイチャットを確認してください。";
  var error = String(row[11]);
  var match = error.match(/設定不備|送信先不一致|認証失敗|権限不足|送信制限|通信失敗|リクエスト不正|日報または送信設定が変わりました/);
  return match ? match[0] : "送信先と設定を確認してください。";
}

// 引数なしは一覧。管理ID指定時だけ保存済みの送信本文を返す。
function getChatworkHistory(request) {
  var detail = request != null;
  if (detail && (Object.keys(request).join() !== "id" || typeof request.id !== "string" || !request.id)) {
    throw new Error("送信管理IDを確認してください。");
  }
  try {
    var ledger = salonSendRows_(salonDailyTarget_().ss);
    if (ledger.error) throw new Error(ledger.error);
    var rows = ledger.rows;
    var result = [];
    for (var i = rows.length - 1; i >= 0; i--) {
      var row = rows[i];
      if (!row[0] || (detail && row[0] !== request.id)) continue;
      var item = { id: row[0], date: row[1], time: row[9] || row[2], destination: salonRoomLabel_(row[3]),
        mode: row[4], edition: row[5], status: row[8] };
      if (detail) {
        item.body = row[6];
        item.error = salonSendErrorLabel_(row);
        return item;
      }
      result.push(item);
    }
    // 同秒の記録はシートへの追記が新しい行を先にする。
    if (!detail) return result.sort(function (a, b) { return b.time.localeCompare(a.time); });
  } catch (_) { throw new Error("送信履歴を取得できませんでした。"); }
  throw new Error("該当する送信履歴がありません。");
}


// 回答原本と除外履歴は書き換えず、営業日の移動とその時点の採用判断を追記する。
var SALON_DATE_SHEET_ = "営業日訂正履歴";
var SALON_DATE_HEADERS_ = ["訂正管理ID","回答ID","回答照合値","店舗ID","回答日時（日本時間）","元の営業日",
  "変更前","変更後","操作日時（日本時間）","訂正理由（JSON文字列）","操作種別","採用回答ID","比較時の回答（JSON）","取り消す訂正ID"];

function salonDateLedger_(env, index) {
  var id = env.properties.getProperty(SALON_KEYS_.dates);
  var sheet = id ? salonSheetById_(env.ss, id) : env.ss.getSheetByName(SALON_DATE_SHEET_);
  if (!sheet) return null;
  var log = sheet.getDataRange().getValues();
  if (!id || sheet.getName() !== SALON_DATE_SHEET_ || JSON.stringify(log.shift()) !== JSON.stringify(SALON_DATE_HEADERS_)) {
    throw new Error("営業日訂正履歴の設定を確認してください。");
  }
  var ids = new Set();
  log.forEach(function (entry) {
    if (!entry[0] || ids.has(entry[0])) throw new Error("営業日訂正の管理IDを確認してください。");
    ids.add(entry[0]);
    salonApplyDateMove_(index, entry);
  });
  return sheet;
}

// 保存記録の再生と確定前の予測に同じ処理を使う。履歴の時刻順は追記順。
function salonApplyDateMove_(index, entry) {
  var r = index.get(entry[1]), undo = entry[10] === "取り消し";
  var reason = JSON.parse(entry[9]), members = JSON.parse(entry[12]);
  function requireValid(ok) { if (!ok) throw new Error("営業日訂正履歴と原本が一致しません。"); }
  requireValid(r && !r.review && salonHistoryKey_(r) === entry[2] && r.storeId === entry[3] &&
    salonHistoryTime_(r.submittedAt) === entry[4] && (r.originalDate || r.businessDate) === entry[5] &&
    r.businessDate === entry[6] && entry[7] !== entry[6] && Number.isFinite(Date.parse(entry[8])) &&
    typeof reason === "string" && Array.isArray(members));
  SalonDailyReport.validateBusinessDate(entry[7]);
  var stack = (r.dateStack || []).slice();
  if (undo) {
    var last = stack.pop();
    requireValid(last && last.id === entry[13] && last.from === entry[7]);
  } else {
    requireValid(entry[10] === "訂正" && !entry[13]);
    stack.push({id:entry[0], from:entry[6]});
  }
  r.originalDate = entry[5];
  r.businessDate = entry[7];
  r.dateStack = stack;
  r.dateLog = (r.dateLog || []).concat([{from:entry[6], to:entry[7], at:salonHistoryTime_(entry[8]),
    action:entry[10], reason:reason, choice:entry[11] ? (entry[11] === r.id ? "移動回答を採用" : "既存回答を採用") : ""}]);
  delete r.choice;
  if (entry[11]) {
    requireValid(members.length >= 2 && members.some(function (v) { return v[0] === r.id; }) &&
      members.some(function (v) { return v[0] === entry[11]; }));
    members.forEach(function (v) {
      var member = index.get(v[0]);
      requireValid(member && member.businessDate === r.businessDate && member.storeId === r.storeId &&
        salonHistoryKey_(member) === v[1]);
      member.choice = entry[11];
    });
  } else requireValid(members.length === 0);
}

// 新たな有効回答があれば通常の最新優先。指定回答が不在・除外中でも残りから選び直す。
function salonDateCandidates_(rows, date) {
  var active = rows.filter(function (r) { return !r.review && !r.cancelledAt && r.businessDate === date; });
  var choices = new Map();
  active.forEach(function (r) {
    if (r.choice === r.id) choices.set(r.storeId, r.id);
  });
  active.forEach(function (r) {
    if (choices.get(r.storeId) !== r.choice) choices.delete(r.storeId);
  });
  return active.filter(function (r) { return !choices.has(r.storeId) || choices.get(r.storeId) === r.id; });
}

function salonDateImpact_(env, result, storeId, room, history) {
  var date = result.targetDate;
  var current = result.selectedSubmissions.find(function (r) { return r.storeId === storeId; });
  var report = SalonDailyReport.formatReport(result);
  var send = salonSendStatus_(env.ss, {businessDate:date, report:report}, room, history);
  return { date:date, storeName:salonMaster_().config.at(storeId,date).name, total:result.totalStores, submitted:result.submittedCount, totals:result.totals,
    selected:current ? {id:current.id, time:salonHistoryTime_(current.submittedAt), sales:current.salesYen} : null,
    status:send.status, sent:!!send.previous, changed:!!send.correction, digest:salonDigest_(report) };
}

function salonDatePlan_(env, request, commit) {
  var keys = "date,id,reason,snapshot,storeId,to,undo";
  if (commit) keys = "choice,confirmation," + keys;
  if (!request || Object.keys(request).sort().join() !== keys || typeof request.id !== "string" ||
      !request.storeId || typeof request.undo !== "boolean" || typeof request.reason !== "string" ||
      request.reason.length > 1000 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(request.reason)) {
    throw new Error("訂正内容を確認してください。");
  }
  SalonDailyReport.validateBusinessDate(request.to);
  if (request.to.slice(0,4) === "0000") throw new Error("営業日を確認してください。");
  var state = salonHistoryRecords_(env);
  var source = salonHistoryDetail_(state.rows, request.storeId, request.date);
  var row = state.rows.find(function (r) { return r.id === request.id && r.storeId === request.storeId && r.businessDate === request.date; });
  var last = row && row.dateStack && row.dateStack[row.dateStack.length - 1];
  if (!row || row.review || source.snapshot !== request.snapshot || request.date === request.to ||
      (request.undo && (!last || last.from !== request.to))) throw new Error("営業日か回答が変わりました。詳細を開き直してください。");
  var eligible=salonMaster_().config.at(request.storeId,request.to);
  if (!eligible || !eligible.active) throw Error("変更先は店舗の集計対象外です。");
  var dest = salonHistoryDetail_(state.rows, row.storeId, request.to);
  var existing = dest.records.find(function (r) { return r.selected; });
  var compare = !row.cancelledAt && !!existing;
  var dates = [request.date, request.to];
  var rows = state.rows.filter(function (r) { return dates.includes(r.businessDate); });
  var room = env.properties.getProperty("CHATWORK_ROOM_ID");
  var ledger = salonSendRows_(env.ss);
  // 台帳不明時も訂正は可能。確認値に送信状態を含め、復旧などで変わったら再確認する。
  var history = ledger.error ? ledger : { id:ledger.id, rows:ledger.rows.filter(function (v) {
    return dates.includes(v[1]) && String(v[3]) === room;
  }) };
  var values = env.preview.getRange("B4:C8").getValues();
  var today = SalonSheetAdapter.businessDateFromCell(new Date());
  var confirmation = salonDigest_([request.id, dates, request.undo, request.reason, rows, room, history, today, salonWebSnapshot_(values)]);
  var choices = compare ? [existing.id, row.id] : [""];
  if (commit && (confirmation !== request.confirmation || !choices.includes(request.choice))) {
    throw new Error("候補・集計・送信状態が変わりました。内容を再確認してください。");
  }
  var members = compare ? rows.filter(function (r) {
    return r.storeId === row.storeId && (r.businessDate === request.to || r.id === row.id);
  }).map(function (r) { return [r.id, salonHistoryKey_(r)]; }) : [];
  // 理由は引用符で始まるJSON文字列。先頭の = や改行、引用符も原文のまま往復させる。
  var entry = [commit ? Utilities.getUuid() : "preview", row.id, salonHistoryKey_(row), row.storeId,
    salonHistoryTime_(row.submittedAt), row.originalDate || row.businessDate, request.date, request.to,
    salonHistoryTime_(new Date()).replace(" ", "T") + "+09:00",
    JSON.stringify(request.reason), request.undo ? "取り消し" : "訂正", commit ? request.choice : "",
    JSON.stringify(members), request.undo ? last.id : ""];
  var previewDate;
  try { previewDate = SalonSheetAdapter.businessDateFromCell(values[0][1]); } catch (_) { previewDate = ""; }
  if (dates.includes(previewDate) && values[3][1] === true) throw new Error("再集計の終了後に確認してください。");
  if (commit) return {entry:entry, sheet:state.dateSheet, refresh:dates.includes(previewDate) ? previewDate : ""};
  function impacts(group) {
    return dates.map(function (day) { return salonDateImpact_(env, salonHistoryDay_(group, day), row.storeId, room, history); });
  }
  var options = choices.map(function (choice) {
    var copy = rows.map(function (r) { return Object.assign({}, r); });
    entry[11] = choice;
    salonApplyDateMove_(new Map(copy.map(function (r) { return [r.id,r]; })), entry);
    return {choice:choice, after:impacts(copy)};
  });
  return { confirmation:confirmation, before:impacts(rows), options:options, records:dest.records,
    future:request.to > today, warning:salonHistoryWarning_(Object.assign({},row,{businessDate:request.to})) };
}

function previewBusinessDateChange(request) {
  return salonWithLock_(function () { return salonDatePlan_(salonHistoryEnvironment_(), request, false); });
}

function saveBusinessDateChange(request) {
  return salonWithLock_(function () {
    var env = salonHistoryEnvironment_(), plan;
    try { plan = salonDatePlan_(env, request, true); }
    catch (_) { return {saved:false, message:"回答・集計・送信状態を再確認してください。訂正は保存していません。"}; }
    var sheet = plan.sheet, preview = env.preview;
    if (!sheet) {
      sheet = env.ss.insertSheet(SALON_DATE_SHEET_);
      sheet.getRange(1,1,1,SALON_DATE_HEADERS_.length).setValues([SALON_DATE_HEADERS_]);
      env.properties.setProperty(SALON_KEYS_.dates, String(sheet.getSheetId()));
    }
    var n = sheet.getLastRow() + 1;
    if (n > sheet.getMaxRows()) sheet.insertRowsAfter(n - 1, 100);
    if (plan.refresh) {
      if (preview.getRange("C7").getValue() === true ||
          SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()) !== plan.refresh) {
        return {saved:false, message:"営業日が変更されました。再確認してください。"};
      }
      salonDateChanged_(preview);
      SpreadsheetApp.flush();
    }
    // setValues だけでは確定とみなさない。ここで失敗した場合は再送せず、結果不明を通知する。
    try {
      var range = sheet.getRange(n,1,1,plan.entry.length);
      range.setNumberFormat("@").setValues([plan.entry]);
      SpreadsheetApp.flush();
      if (JSON.stringify(range.getValues()[0]) !== JSON.stringify(plan.entry)) throw new Error("照合不一致");
    } catch (_) {
      throw new Error("営業日訂正の保存結果を確認できません。再操作せず履歴を確認してください。");
    }
    var message = request.undo ? "営業日の訂正を取り消しました。" : "営業日を訂正しました。";
    try {
      var rows = salonHistoryRecords_(env).rows;
      var room = env.properties.getProperty("CHATWORK_ROOM_ID"), history = salonSendRows_(env.ss);
      var selectedDay;
      var days = [request.date, request.to].map(function (date) {
        var result = salonHistoryDay_(rows, date);
        if (date === plan.refresh) selectedDay = result;
        return salonDateImpact_(env, result, request.storeId, room, history);
      });
      // 保存枠は一つ。対象外のC4には触れず、両日の結果は履歴と操作結果にも返す。
      if (plan.refresh) {
        if (preview.getRange("C7").getValue() === true ||
            SalonSheetAdapter.businessDateFromCell(preview.getRange("C4").getValue()) !== plan.refresh ||
            salonPreview_(env, plan.refresh, "手動再集計", selectedDay).cancelled) throw new Error("再集計中断");
        SpreadsheetApp.flush();
      }
      return {saved:true, days:days, message:message + days.map(function (d) {
        return d.date + "　" + (d.selected ? d.selected.sales.toLocaleString("ja-JP") + "円" : "未提出") + "・" + d.status;
      }).join(" ／ ")};
    } catch (_) {
      return {saved:true, message:message + "両日の再集計を確認できません。再訂正せず日報を確認してください。"};
    }
  });
}


// 履歴を一括で読み、営業日訂正適用後のデータを日ごとにまとめる。
// 採用・除外・手動選択・連絡事項は回答履歴と同じ日報集計結果を使う。
function salonCsvDays_(rows, start, end, stores) {
  var ids = new Set(stores.map(function (s) { return s.id; }));
  var groups = new Map();
  rows.forEach(function (r) {
    if (r.review || !ids.has(r.storeId) || r.businessDate < start || r.businessDate > end) return;
    if (!groups.has(r.businessDate)) groups.set(r.businessDate, []);
    groups.get(r.businessDate).push(r);
  });
  var days = [];
  var last = Date.parse(end + "T00:00:00Z");
  for (var t = Date.parse(start + "T00:00:00Z"); t <= last; t += 86400000) {
    var date = new Date(t).toISOString().slice(0, 10);
    var group = groups.get(date) || [];
    var active=salonStoresOn_(date).filter(function (s) {return ids.has(s.id);});
    var result = SalonDailyReport.aggregateDailyReports({stores:active, targetDate:date,
      submissions:salonDateCandidates_(group,date)});
    var selected = new Map(result.selectedSubmissions.map(function (r) { return [r.storeId, r]; }));
    var adjusted = new Set(group.filter(function (r) { return r.dateStack && r.dateStack.length; })
      .map(function (r) { return r.id; }));
    days.push({date:date,stores:active, totals:result.totals, selected:selected, contacts:result.contacts,
      adjusted:adjusted, answered:new Set(group.map(function (r) { return r.storeId; }))});
  }
  return days;
}

function salonCsvMonthly_(days, stores) {
  var months = [], month;
  days.forEach(function (day) {
    var key = day.date.slice(0, 7);
    if (!month || month.key !== key) {
      month = {key:key, start:day.date, stores:stores.map(function (store) {
        return {store:store, eligible:false, count:0, salesYen:0, visitors:0, sameDayCancellations:0};
      })};
      months.push(month);
    }
    month.end = day.date;
    var eligible=new Map(day.stores.map(function (s) {return [s.id,s];}));
    month.stores.forEach(function (total) {
      if (!eligible.has(total.store.id)) return;
      total.eligible=true;
      total.store=eligible.get(total.store.id);
      var r = day.selected.get(total.store.id);
      if (!r) return;
      total.count++;
      ["salesYen","visitors","sameDayCancellations"].forEach(function (field) {
        total[field] += r[field];
        if (!Number.isSafeInteger(total[field])) throw new Error("月別合計が集計範囲を超えました。");
      });
    });
  });
  return months;
}

function salonCsvContacts_(days) {
  var list = [];
  days.forEach(function (day) {
    day.contacts.forEach(function (contact) {
      list.push({date:day.date, storeId:contact.storeId, storeName:contact.storeName,
        submittedAt:day.selected.get(contact.storeId).submittedAt, text:contact.text});
    });
  });
  return list;
}

function salonCsvTotals_(t) {
  return [t.salesYen, t.visitors, t.sameDayCancellations, t.visitors ? Math.round(t.salesYen / t.visitors) : ""];
}

function salonCsvRows_(format, days, stores) {
  var rows = [];
  if (format === "店舗別明細") {
    rows.push(["営業日","店舗ID","店舗名","提出状態","売上金額（税込）","来店客数","当日キャンセル件数",
      "本部への連絡事項","回答日時","営業日要確認","営業日訂正の有無"]);
    days.forEach(function (day) {
      day.stores.forEach(function (s) {
        var r = day.selected.get(s.id);
        var fields = r ? ["提出済み", r.salesYen, r.visitors, r.sameDayCancellations, r.notes,
          salonHistoryTime_(r.submittedAt), salonHistoryWarning_(r) ? "要確認" : "なし", day.adjusted.has(r.id) ? "あり" : "なし"]
          : [day.answered.has(s.id) ? "除外済み" : "未提出", "", "", "", "", "", "", ""];
        rows.push([day.date, s.id, s.name].concat(fields));
      });
    });
  } else if (format === "日別集計") {
    rows.push(["営業日","対象店舗数","提出店舗数","未提出店舗数","売上金額合計（税込）","来店客数合計","当日キャンセル件数合計","客単価"]);
    days.forEach(function (day) {
      rows.push([day.date, day.stores.length, day.selected.size, day.stores.length - day.selected.size].concat(salonCsvTotals_(day.totals)));
    });
  } else if (format === "月別集計") {
    rows.push(["対象年月","店舗ID","店舗名","集計開始日","集計終了日","提出日数","売上金額合計（税込）","来店客数合計","当日キャンセル件数合計","客単価"]);
    salonCsvMonthly_(days, stores).forEach(function (month) {
      month.stores.forEach(function (t) {
        if (!t.eligible) return;
        rows.push([month.key,t.store.id,t.store.name,month.start,month.end,t.count].concat(salonCsvTotals_(t)));
      });
    });
  } else {
    rows.push(["営業日","店舗ID","店舗名","回答日時","連絡事項"]);
    salonCsvContacts_(days).forEach(function (entry) {
      rows.push([entry.date,entry.storeId,entry.storeName,salonHistoryTime_(entry.submittedAt),entry.text]);
    });
  }
  return rows;
}

function salonCsvField_(value) {
  if (typeof value === "number") return String(value);
  var text = value.replace(/\r\n?|\n/g, "\r\n");
  // 引用符だけではExcelの数式解釈を止められない。先頭の制御文字・空白・不可視文字も考慮する。
  if (/^[\s\u200b-\u200f\u2060]*[=+\-@＝＋－＠\x00-\x1f\x7f-\x9f]/.test(text)) text = "'" + text;
  return /[",\r\n]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text;
}

function exportHistoryCsv(request) {
  if (!request || Object.keys(request).sort().join() !== "end,format,start,storeId" ||
      !["店舗別明細","日別集計","月別集計","連絡事項一覧"].includes(request.format)) {
    throw new Error("CSVの出力条件を確認してください。");
  }
  var start = SalonDailyReport.validateBusinessDate(request.start);
  var end = SalonDailyReport.validateBusinessDate(request.end);
  if (start < "0001-01-01" || start > end) throw new Error("出力期間を確認してください。");
  return salonWithLock_(function () {
  var stores = salonMaster_().config.all.filter(function (s) { return request.storeId === "" || request.storeId === s.id; });
  if (!stores.length && request.storeId!=="") throw new Error("対象店舗を確認してください。");
  var records = salonHistoryRecords_(salonHistoryEnvironment_()).rows;
  var days = salonCsvDays_(records, start, end, stores);
  var rows = salonCsvRows_(request.format, days, stores);
  if (rows.length === 1) return {message:request.format==="連絡事項一覧" ? "指定期間・店舗に連絡事項はありません。" : "集計対象店舗なし"};
  var name = request.storeId ? "_" + StoreTimeline.shortName(salonMaster_().config.at(request.storeId,end)||{name:stores[0].original},salonMaster_().config.all).replace(/[\\/:*?"<>|\x00-\x1f]/g, "_") : "";
  return {
    filename:request.format + name + "_" + start.replace(/-/g, "") + "_" + end.replace(/-/g, "") + ".csv",
    csv:"\uFEFF" + rows.map(function (row) { return row.map(salonCsvField_).join(","); }).join("\r\n") + "\r\n",
    message:days.some(function (day) { return day.selected.size; }) ? "" : "指定期間・店舗の提出は0件です。"
  };
  });
}


// 1行1変更。台帳のIDと全行の照合値を別に保持し、空の新規環境と欠損を区別する。
var STORE_HEADER_ = ["店舗ID","名称","操作","適用日","記録日時（UTC）"];
var STORE_KEY_ = "salon.storeMaster";
var storeCache_ = null;
var storeMigrating_ = false;

function salonMaster_(refresh) {
  if (!refresh && storeCache_) return storeCache_;
  var props=PropertiesService.getScriptProperties();
  if (!storeMigrating_ && props.getProperty("salon.storeMigrating")) throw Error("店舗マスターの移行を再開してください。");
  var ss=SpreadsheetApp.openById(props.getProperty(SALON_KEYS_.spreadsheet));
  var meta=JSON.parse(props.getProperty(STORE_KEY_) || "null");
  if (!meta || typeof meta.id !== "string") throw Error("店舗マスターの初期設定または移行が必要です。");
  var sheet=salonSheetById_(ss,meta.id);
  var range=sheet.getDataRange(), values=range.getValues();
  var version=salonDigest_(values);
  if (range.isPartOfMerge() || sheet.getName() !== "店舗マスター" || JSON.stringify(values[0]) !== JSON.stringify(STORE_HEADER_) ||
      range.getFormulas().some(function (row) {return row.some(Boolean);}) ||
      (version !== meta.digest && version !== meta.pending)) throw Error("店舗マスターが一致しません。復旧してください。");
  var rows=values.slice(1), timeline=StoreTimeline.compile(rows);
  // 前の保存が確定直前で中断した場合、検証できた新しい版に限定する。
  if (meta.pending===version) props.setProperty(STORE_KEY_,JSON.stringify({id:meta.id,digest:version}));
  storeCache_={sheet:sheet,rows:rows,version:version,config:timeline,props:props,id:meta.id};
  return storeCache_;
}

function salonStoresOn_(date) {
  return salonMaster_().config.stores(date);
}

function salonWriteChanges_(master,rows) {
  StoreTimeline.compile(master.rows.concat(rows));
  var current=salonMaster_(true);
  if (current.version !== master.version || current.id !== master.id) throw Error("店舗一覧を再読み込みしてください。");
  var expected=salonDigest_([STORE_HEADER_].concat(master.rows,rows));
  var sheet=master.sheet, last=sheet.getLastRow(), max=sheet.getMaxRows();
  if (last+rows.length>max) sheet.insertRowsAfter(max,Math.max(100,last+rows.length-max));
  master.props.setProperty(STORE_KEY_,JSON.stringify({id:master.id,digest:master.version,pending:expected}));
  sheet.getRange(last+1,1,rows.length,STORE_HEADER_.length).setNumberFormat("@").setValues(rows);
  SpreadsheetApp.flush();
  if (salonMaster_(true).version!==expected) throw Error("店舗マスターの書き込みを確認してください。");

}

function salonStoreView_() {
  var master=salonMaster_(), config=master.config;
  var today=SalonSheetAdapter.businessDateFromCell(new Date());
  var stores=salonAccountState_().stores;
  var protectedIds;
  try { protectedIds=salonProtectedStores_(salonHistoryEnvironment_(),stores); }
  catch (_) { protectedIds=null; }
  stores.forEach(function (s) {
    var at=config.at(s.id,today);
    s.status=!at ? "開始前" : at.active ? "有効" : "停止";
    s.currentName=at ? at.name : s.name;
    s.deleteReason=!protectedIds ? "履歴を確認できないため削除できません。" :
      protectedIds.has(s.id) ? "回答履歴があるため削除できません。集計停止をご利用ください。" : "";
  });
  return {stores:stores,today:today,version:salonEditorVersion_(master),title:config.label(today),rows:master.rows};
}

function salonEditorVersion_(master) {
  return salonDigest_([master.version,master.props.getProperty("salon.storeSequence")]);
}

function salonInvalidateStores_(env) {
  salonDateChanged_(env.preview);
  env.preview.getRange("C5").setValue("店舗変更・再集計待ち");
  env.preview.getRange("B8").setValue("店舗構成を確認し、再集計してください。");
  SpreadsheetApp.flush();
}

function saveStoreChange(request) {
  return salonWithLock_(function () {
    var master=salonMaster_(), config=master.config;
    if (request && (request.action==="prepareDelete" || request.action==="delete")) {
      return salonDeleteStore_(master,request);
    }
    if (!request || Object.keys(request).sort().join()!=="action,date,id,name,version" ||
        Object.keys(request).some(function (k) {return typeof request[k]!=="string";}) ||
        salonEditorVersion_(master)!==request.version) return {saved:false,message:"一覧を再読み込みしてください。"};
    var action=request.action, id=request.id;
    if ((action==="add" || action==="title") !== (id==="")) return {saved:false,message:"店舗を確認してください。"};
    var serial;
    if (action==="add") {
      serial=Number(master.props.getProperty("salon.storeSequence") || "0")+1;
      if (!Number.isSafeInteger(serial) || serial<1) throw Error("店舗採番を確認してください。");
      id="store-"+serial+"-"+Utilities.getUuid();
    }
    var event=[id,request.name,action,request.date,new Date().toISOString()];
    try { StoreTimeline.compile(master.rows.concat([event])); }
    catch (err) {return {saved:false,message:err.message};}
    var env=salonHistoryEnvironment_();
    var records=salonHistoryRecords_(env).rows;
    if (action==="stop" && records.some(function (r) {
      return r.storeId===id && [r.originalDate,r.businessDate].concat((r.dateLog||[]).map(function (e) {return e.to;}))
        .some(function (day) {return day && day>=request.date;});
    })) return {saved:false,message:"停止日以降に回答または営業日訂正があります。停止日を変更してください。"};
    // 書込失敗時も古い画面からの送信を拒否する。店舗操作から送信処理は呼ばない。
    salonInvalidateStores_(env);
    // 店舗がゼロに戻っても採番・編集版を巻き戻さない。
    if (serial) master.props.setProperty("salon.storeSequence",String(serial));
    salonWriteChanges_(master,[event]);
    return {saved:true,id:id};
  });
}


// 日報の採用結果ではなく、元の保存行・旧回答・取消と訂正の全履歴を照合する。
function salonProtectedStores_(env,stores) {
  var blocked=new Set(), emails=new Map(), names=new Map();
  var remember=function (email) {
    var ids=emails.get(SalonAccountInput.normalizeEmail(email));
    if (ids) ids.forEach(function (id) {blocked.add(id);});
  };
  stores.forEach(function (s) {
    s.emails.forEach(function (email) {
      if (!emails.has(email)) emails.set(email,[]);
      emails.get(email).push(s.id);
    });
  });
  salonMaster_().config.all.forEach(function (s) {
    s.events.forEach(function (e) {names.set(e.name,s.id);});
  });
  var state=salonHistoryRecords_(env,function (v) {
    if (v[3]) blocked.add(v[3]);
    else if (names.has(v[4])) blocked.add(names.get(v[4]));
    else remember(v[2]);
  });
  state.rows.forEach(function (r) {if (r.storeId) blocked.add(r.storeId);});

  // トリガー処理待ちの原本も確認。既に別店へ照合済みの回答は現在の所属で読み替えない。
  var raw=env.response.getDataRange().getValues(), headers=raw[0];
  var nameColumn=headers.indexOf("店舗名"), emailColumn=headers.findIndex(function (h) {
    return /^(メールアドレス|email address)$/i.test(String(h).replace(/　/g," "));
  });
  var saved=new Set(state.rows.filter(function(r){return r.storeId && r.email;}).map(function(r){
    return JSON.stringify([r.email,Date.parse(r.submittedAt)]);
  }));
  raw.slice(1).forEach(function (r) {
    if (nameColumn>=0) {
      if (names.has(r[nameColumn])) blocked.add(names.get(r[nameColumn]));
      return;
    }
    var email=SalonAccountInput.normalizeEmail(r[emailColumn<0 ? 1 : emailColumn]);
    if (emails.has(email) && !saved.has(JSON.stringify([email,new Date(r[0]).getTime()]))) remember(email);
  });
  return blocked;
}

// Sheets APIの単一バッチでマスターと該当するA・C列のみを更新する。
// 行を物理移動しないので、店舗アカウントB2の配列数式と他店の登録位置を維持できる。
function salonBatchMaster_(master,rows,requests) {
  StoreTimeline.compile(rows);
  var current=salonMaster_(true);
  if (current.version!==master.version || current.id!==master.id) throw Error("店舗一覧が変更されました。");
  var expected=salonDigest_([STORE_HEADER_].concat(rows));
  var end=1+Math.max(rows.length,master.rows.length);
  if (end>master.sheet.getMaxRows()) master.sheet.insertRowsAfter(master.sheet.getMaxRows(),100);
  requests.push({updateCells:{
    range:{sheetId:Number(master.id),startRowIndex:1,endRowIndex:end,startColumnIndex:0,endColumnIndex:STORE_HEADER_.length},
    fields:"userEnteredValue",
    rows:rows.map(function (row) {
      return {values:row.map(function (v) {return {userEnteredValue:{stringValue:v}};})};
    })
  }});
  SpreadsheetApp.flush();
  master.props.setProperty(STORE_KEY_,JSON.stringify({id:master.id,digest:master.version,pending:expected}));
  // 応答喪失時は再送しない。次の取得で旧版または確定新版の照合値が合う場合だけ続行。
  storeCache_=null;
  Sheets.Spreadsheets.batchUpdate({requests:requests},master.sheet.getParent().getId());
  master.props.setProperty(STORE_KEY_,JSON.stringify({id:master.id,digest:expected}));
}

function salonDeleteStore_(master,request) {
  var commit=request.action==="delete";
  var keys=commit ? "action,confirmation,id,snapshot,version" : "action,id,snapshot,version";
  var conflict={saved:false,message:"登録内容が変わりました。一覧を再取得して確認してください。"};
  if (Array.isArray(request) || Object.keys(request).sort().join()!==keys ||
      Object.keys(request).some(function(k){return typeof request[k]!=="string";}) ||
      request.version!==salonEditorVersion_(master) || !request.id) return conflict;
  var env=salonHistoryEnvironment_();
  var accounts=salonAccountState_(), id=request.id;
  var store=accounts.stores.find(function(s){return s.id===id;});
  if (!store || store.snapshot!==request.snapshot) return conflict;
  var today=SalonSheetAdapter.businessDateFromCell(new Date());
  var key="salon.deleteConfirmation";
  var confirmation=commit ? request.confirmation : Utilities.getUuid();
  var proof=salonDigest_(["店舗削除",id,today,request.version,store.snapshot,confirmation]);
  if (commit && (!confirmation || master.props.getProperty(key)!==proof)) return conflict;
  if (salonProtectedStores_(env,accounts.stores).has(id)) {
    return {saved:false,message:"回答履歴があるため削除できません。集計停止をご利用ください。"};
  }
  var entry=master.config.all.find(function (s) {return s.id===id;});
  if (!commit) {
    // 同じ管理者が別タブで次の確認を始めた場合は先の確認を無効にする。
    master.props.setProperty(key,proof);
    var at=master.config.at(id,today);
    return {confirmation:confirmation, name:at ? at.name : entry.name, emails:store.emails,
      historyCount:entry.events.length, start:entry.start, affectsPast:entry.start<=today};
  }
  var requests=[];
  accounts.rows.filter(function(r){return r.id===id;}).forEach(function (r) {
    [0,2].forEach(function (column) {
      requests.push({updateCells:{fields:"userEnteredValue",rows:[],range:{
        sheetId:accounts.sheet.getSheetId(),startRowIndex:r.number-1,endRowIndex:r.number,
        startColumnIndex:column,endColumnIndex:column+1
      }}});
    });
  });
  var keep=master.rows.filter(function (r) {return r[0]!==id;});
  master.props.deleteProperty(key);
  salonInvalidateStores_(env);
  var latest=salonAccountState_();
  if (!latest.stores.some(function(s){return s.id===id && s.snapshot===request.snapshot;})) return conflict;
  if (salonProtectedStores_(env,latest.stores).has(id)) return {saved:false,message:"回答が追加されたため削除できません。"};
  salonBatchMaster_(master,keep,requests);
  return {saved:true,id:id};
}


var SalonDemo = {"stores":[{"id":"salon-01","name":"サロンこもれび 青葉店"},{"id":"salon-02","name":"サロンこもれび 桜台店"},{"id":"salon-03","name":"サロンこもれび 若葉店"},{"id":"salon-04","name":"サロンこもれび ひばり店"},{"id":"salon-05","name":"サロンこもれび 花丘店"},{"id":"salon-06","name":"サロンこもれび 月見店"},{"id":"salon-07","name":"サロンこもれび 星川店"},{"id":"salon-08","name":"サロンこもれび 森野店"},{"id":"salon-09","name":"サロンこもれび 風町店"},{"id":"salon-10","name":"サロンこもれび 陽向店"},{"id":"salon-11","name":"サロンこもれび 水辺店"},{"id":"salon-12","name":"サロンこもれび 虹坂店"}],"label":"サロン"};

// 保守版限定。中断後は作成中の台帳のみを再利用し、任意の既存シートを初期化しない。
function salonInitMaster_(ss,props,kind) {
  if (props.getProperty(STORE_KEY_)) return salonMaster_(true);
  var key="salon.storeBootstrap", state=JSON.parse(props.getProperty(key)||"null");
  var sheet=ss.getSheetByName("店舗マスター");
  if (!state) {
    if (!kind || sheet) throw Error("店舗マスターの状態を確認し、既存環境では移行を実行してください。");
    state={book:ss.getId(),kind:kind};
    props.setProperty(key,JSON.stringify(state));
  }
  if (state.book!==ss.getId() || (kind && kind!==state.kind)) throw Error("店舗マスターの移行先が異なります。");
  if (!sheet && state.id) throw Error("作成途中の店舗マスターがありません。");
  if (!sheet) sheet=ss.insertSheet("店舗マスター");
  if (state.id && state.id!==String(sheet.getSheetId())) throw Error("作成先が一致しません。");
  if (!state.id && sheet.getLastRow()) throw Error("既存の店舗マスターを確認してください。");
  state.id=String(sheet.getSheetId());
  props.setProperty(key,JSON.stringify(state));
  if (!sheet.getLastRow()) sheet.getRange(1,1,1,STORE_HEADER_.length).setValues([STORE_HEADER_]);
  SpreadsheetApp.flush();
  var rows=[STORE_HEADER_];
  if (JSON.stringify(sheet.getDataRange().getValues())!==JSON.stringify(rows)) throw Error("店舗マスターの見出しが不正です。");
  sheet.setFrozenRows(1);
  props.setProperty(STORE_KEY_,JSON.stringify({id:state.id,digest:salonDigest_(rows)}));
  props.deleteProperty(key);
  return salonMaster_(true);
}

function salonSeedStores_(master,stores,title) {
  var stamp=new Date().toISOString();
  var rows=[["",title,"title","0001-01-01",stamp]].concat(stores.map(function (s) {
    return [s.id,s.name,"add","0001-01-01",stamp];
  }));
  if (master.rows.length) {
    if (rows.some(function (r,i) {return JSON.stringify(r.slice(0,4))!==JSON.stringify((master.rows[i]||[]).slice(0,4));})) {
      throw Error("既存の店舗登録を上書きできません。");
    }
    return;
  }
  salonWriteChanges_(master,rows);
}

function installSampleStores() {
  return salonWithLock_(function () {
    var master=salonMaster_(), props=master.props;
    var ss=master.sheet.getParent();
    var account=salonSheetById_(ss,props.getProperty(SALON_KEYS_.accounts));
    if (!master.rows.length && (account.getLastRow()>2 ||
        account.getRange("A2").getValue() || account.getRange("C2").getValue() ||
        salonSheetById_(ss,props.getProperty(SALON_KEYS_.saved)).getLastRow()>1)) throw Error("新規環境専用です。");
    salonSeedStores_(master,SalonDemo.stores,SalonDemo.label);
    if (!account.getRange("A2").getValue() && account.getLastRow()<=2) {
      account.getRange(2,1,SalonDemo.stores.length,1).setValues(SalonDemo.stores.map(function (s) {return [s.id];}));
    }
  });
}

function migrateStoreMaster() {
  return salonWithLock_(function () {
    storeMigrating_=true;
    try { return salonMigrateStores_(); }
    finally { storeMigrating_=false; }
  });
}

// 旧版で同時作成された初期行だけを識別。文字列単独で利用者入力を変更しない。
var STORE_OLD_LABEL_ = "サロン12店舗";
function salonUpgradeLabel_(master) {
  var rows=master.rows, seed=rows[0], first=rows[1];
  if (!seed || !first || seed[2]!=="title" || seed[1]!==STORE_OLD_LABEL_ ||
      seed[3]!=="0001-01-01" || first[2]!=="add" || first[3]!==seed[3] || first[4]!==seed[4]) return;
  var date=SalonSheetAdapter.businessDateFromCell(new Date());
  if (rows.slice(1).some(function (r) {return r[2]==="title" && r[3]<=date;})) return;
  var change=["",SalonDemo.label,"title",date,new Date().toISOString()];
  var next=rows.findIndex(function (r) {return r[2]==="title" && r[3]>date;});
  if (next<0) salonWriteChanges_(master,[change]);
  else {
    // 予約済みの利用者指定を残し、今日の既定名をその前に挿入する。
    var updated=rows.slice();
    updated.splice(next,0,change);
    salonBatchMaster_(master,updated,[]);
  }
}

function salonMigrateStores_() {
    var env=salonHistoryEnvironment_(), props=env.properties;
    var key="salon.storeMigrating", previous=props.getProperty(key);
    var sheet=salonSheetById_(env.ss,props.getProperty(SALON_KEYS_.accounts));
    var formula=sheet.getRange("B2").getFormula();
    if (formula===salonAccountNameFormula_()) {
      var restored=salonMaster_(true);
      if (previous && (!restored.rows.length || previous!==salonDigest_([env.ss.getId(),String(sheet.getSheetId())]))) {
        throw Error("移行元の照合が必要です。");
      }
      salonAccountState_();
      salonHistoryRecords_(env);
      salonUpgradeLabel_(restored);
      if (previous) props.deleteProperty(key);
      return "移行済み";
    }
    // 旧版の表示用配列からIDと正式名称をそのまま抽出する。
    var match=/^=ARRAYFORMULA\(IF\(A2:A="","",IFNA\(VLOOKUP\(A2:A,\{(.*)\},2,FALSE\),"未登録の店舗ID"\)\)\)$/.exec(formula);
    if (!match || sheet.getName()!=="店舗アカウント") throw Error("旧店舗対応表の式を確認してください。");
    var stores=match[1].split(";").map(function (part) {
      var pair=/^"([a-zA-Z0-9_-]+)","([^"]+)"$/.exec(part);
      if (!pair) throw Error("旧店舗の名称とIDを確認してください。");
      return {id:pair[1],name:pair[2]};
    });
    SalonDailyReport.validateStores(stores);
    var account=sheet.getRange(1,1,sheet.getLastRow(),3).getValues();
    if (JSON.stringify(account[0])!==JSON.stringify(SalonAccounts.MASTER_HEADERS) ||
        stores.some(function (s) {return !account.some(function (r) {return r[0]===s.id;});}) ||
        account.slice(1).some(function (r) {
          return r.some(Boolean) && !stores.some(function (s) {return r[0]===s.id && (!r[1] || r[1]===s.name);});
        })) throw Error("旧店舗の登録と対応表が一致しません。");
    var formulas=sheet.getRange(1,1,sheet.getLastRow(),3).getFormulas();
    if (formulas.some(function (r,i) { return r[0] || r[2] || (i!==1 && r[1]); })) {
      throw Error("旧店舗対応表に想定外の数式があります。");
    }
    var identity=salonDigest_([env.ss.getId(),String(sheet.getSheetId())]);
    if (previous && previous!==identity || !previous && props.getProperty(STORE_KEY_)) throw Error("移行先が一致しません。");
    props.setProperty(key,identity);
    var master=salonInitMaster_(env.ss,props,"migration");
    // 旧版の日付で再集計したときの送信済み本文を保つ。
    salonSeedStores_(master,stores,STORE_OLD_LABEL_);
    salonUpgradeLabel_(salonMaster_(true));
    salonHistoryRecords_(env);
    sheet.getRange("B2").setFormula(salonAccountNameFormula_());
    SpreadsheetApp.flush();
    salonAccountState_();
    props.deleteProperty(key);
    return "移行完了";
}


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


// 検証データと期待文は既存のサンプル・期待文から自動生成する。

var SalonVerificationCases = [
  {
    "number": 1,
    "targetDate": "2026-12-10",
    "rows": [
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 青葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "タオルの在庫が少ないため、補充をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 桜台店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 若葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび ひばり店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 花丘店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 月見店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 星川店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "シャンプー台1台の点検をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 森野店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 風町店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 陽向店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 水辺店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 虹坂店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ]
    ],
    "expectedReport": "サロン 日報集計\n対象日：2026-12-10\n提出店舗数：12／12店舗\n未提出店舗：なし\n\n全店合計\n売上金額（税込）：120,000円\n来店客数：240人\n当日キャンセル件数：12件\n\n本部への連絡事項\n・サロンこもれび 青葉店：タオルの在庫が少ないため、補充をお願いします。\n・サロンこもれび 星川店：シャンプー台1台の点検をお願いします。\n"
  },
  {
    "number": 2,
    "targetDate": "2026-12-10",
    "rows": [
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 青葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "タオルの在庫が少ないため、補充をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 桜台店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 若葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび ひばり店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 花丘店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 月見店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 星川店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "シャンプー台1台の点検をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 森野店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 風町店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 陽向店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 水辺店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ]
    ],
    "expectedReport": "サロン 日報集計\n対象日：2026-12-10\n提出店舗数：11／12店舗\n未提出店舗：サロンこもれび 虹坂店\n\n提出済み店舗の合計\n売上金額（税込）：110,000円\n来店客数：220人\n当日キャンセル件数：11件\n\n本部への連絡事項\n・サロンこもれび 青葉店：タオルの在庫が少ないため、補充をお願いします。\n・サロンこもれび 星川店：シャンプー台1台の点検をお願いします。\n"
  },
  {
    "number": 3,
    "targetDate": "2026-12-10",
    "rows": [
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 青葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "タオルの在庫が少ないため、補充をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 桜台店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 若葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび ひばり店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 花丘店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 月見店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 星川店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "シャンプー台1台の点検をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 森野店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 風町店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 陽向店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 水辺店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 虹坂店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        0,
        0,
        0,
        ""
      ]
    ],
    "expectedReport": "サロン 日報集計\n対象日：2026-12-10\n提出店舗数：12／12店舗\n未提出店舗：なし\n\n全店合計\n売上金額（税込）：110,000円\n来店客数：220人\n当日キャンセル件数：11件\n\n本部への連絡事項\n・サロンこもれび 青葉店：タオルの在庫が少ないため、補充をお願いします。\n・サロンこもれび 星川店：シャンプー台1台の点検をお願いします。\n"
  },
  {
    "number": 4,
    "targetDate": "2026-12-10",
    "rows": [
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 青葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "タオルの在庫が少ないため、補充をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 桜台店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 若葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび ひばり店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 花丘店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 月見店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 星川店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        "シャンプー台1台の点検をお願いします。"
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 森野店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 風町店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 陽向店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 水辺店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T11:00:00.000Z"
        },
        "サロンこもれび 虹坂店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        10000,
        20,
        1,
        ""
      ],
      [
        {
          "date": "2026-12-10T23:00:00.000Z"
        },
        "サロンこもれび 青葉店",
        {
          "date": "2026-12-09T15:00:00.000Z"
        },
        12000,
        22,
        0,
        "タオルの補充をお願いします。売上と来店客数を訂正しました。"
      ]
    ],
    "expectedReport": "サロン 日報集計\n対象日：2026-12-10\n提出店舗数：12／12店舗\n未提出店舗：なし\n\n全店合計\n売上金額（税込）：122,000円\n来店客数：242人\n当日キャンセル件数：11件\n\n本部への連絡事項\n・サロンこもれび 青葉店：タオルの補充をお願いします。売上と来店客数を訂正しました。\n・サロンこもれび 星川店：シャンプー台1台の点検をお願いします。\n"
  }
];

/* 初期構築・設定変更・復旧。運用版には含めない。共通処理はruntime.jsを利用する。 */


function salonPreviewSheet_(ss, properties) {
  var saved = properties.getProperty(SALON_KEYS_.previewSheet);
  if (saved) return salonSheetById_(ss, saved);
  var sheet = ss.getSheetByName(SALON_PREVIEW_NAME_);
  if (!sheet) {
    var empty = ss.getSheets().filter(function (candidate) {
      return candidate.getLastRow() === 0 && !candidate.getFormUrl();
    });
    sheet = empty.length ? empty[0].setName(SALON_PREVIEW_NAME_) : ss.insertSheet(SALON_PREVIEW_NAME_);
  }
  if (sheet.getLastRow() !== 0) {
    throw new Error("同名の未管理シートがあるため、上書きしません：" + SALON_PREVIEW_NAME_);
  }
  // 作成済みIDは、初期化が途中で止まっても再利用する。
  properties.setProperty(SALON_KEYS_.previewSheet, String(sheet.getSheetId()));
  return sheet;
}


function salonInitializePreview_(sheet) {
  if (sheet.getRange("B2").getValue() === "本部向け報告文プレビュー") return;
  if (sheet.getLastRow() !== 0) throw new Error("プレビューシートに未管理の内容があるため上書きしません。");
  sheet.getRange("B2").setValue("本部向け報告文プレビュー").setFontSize(14);
  sheet.getRange("B3").setValue(SALON_PREVIEW_NAME_);
  sheet.getRange("B4").setValue("対象営業日（日本時間）");
  sheet.getRange("C4").setNumberFormat("@").setValue(SalonDailyReport.getYesterdayInJapan()).setBackground("#fff2cc");
  sheet.getRange("B5").setValue("状態");
  sheet.getRange("C5").setValue("未生成：previewFromSheetを実行してください。");
  sheet.getRange("B6").setValue("生成日時（日本時間）");
  sheet.getRange("B8:D30").merge().setWrap(true).setVerticalAlignment("top");
  sheet.getRange("B8").setValue("フォーム回答後、C4で営業日を指定しpreviewFromSheetを実行してください。");
  sheet.getRange("B3:D30").setFontSize(10);
  sheet.setColumnWidth(1, 16);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(3, 540);
  sheet.setColumnWidth(4, 40);
  sheet.setFrozenRows(6);
}


function salonEnsureItems_(form, properties) {
  var schema = SalonAccounts.FORM_FIELDS;
  var ids = JSON.parse(properties.getProperty(SALON_KEYS_.items) || "{}");
  // 想定外の質問を勝手に削除しない。
  form.getItems().forEach(function (item) {
    var known = schema.some(function (field) {
      return String(ids[field.key]) === String(item.getId()) || field.title === item.getTitle();
    });
    if (!known) throw new Error("未管理の設問があるため変更を停止しました：" + item.getTitle());
  });
  schema.forEach(function (field) {
    var matches = form.getItems().filter(function (item) { return item.getTitle() === field.title; });
    if (matches.length > 1) throw new Error("設問が重複しています：" + field.title);
    var item;
    if (ids[field.key] !== undefined) {
      item = form.getItemById(Number(ids[field.key]));
      if (!item) throw new Error("保存済み設問が見つかりません。自動で作り直しません：" + field.title);
      if (matches.length && matches[0].getId() !== item.getId()) throw new Error("設問名が重複しています：" + field.title);
    } else if (matches.length) {
      item = matches[0];
    } else {
      var add = { LIST: "addListItem", DATE: "addDateItem", TEXT: "addTextItem", PARAGRAPH_TEXT: "addParagraphTextItem" }[field.kind];
      item = form[add]().setTitle(field.title);
    }
    if (item.getType() !== FormApp.ItemType[field.kind]) throw new Error("設問の種類が違います：" + field.title);
    ids[field.key] = item.getId();
    properties.setProperty(SALON_KEYS_.items, JSON.stringify(ids));
    // addListItem等は専用型を返し、asListItem等を持たない。IDから汎用Itemを取得して統一する。
    var genericItem = form.getItemById(item.getId());
    var typed = genericItem[{ LIST: "asListItem", DATE: "asDateItem", TEXT: "asTextItem", PARAGRAPH_TEXT: "asParagraphTextItem" }[field.kind]]();
    typed.setTitle(field.title).setRequired(field.required);
    if (field.kind === "LIST") typed.setChoiceValues(salonMaster_().config.all.map(function (store) { return store.name; }));
    if (field.kind === "DATE") typed.setIncludesYear(true).setHelpText("日報の対象営業日を日本時間で選択してください。");
    if (field.kind === "TEXT") {
      typed.setValidation(FormApp.createTextValidation()
        .requireTextMatchesPattern(SalonSheetAdapter.INTEGER_PATTERN)
        .setHelpText("0以上の整数を半角数字で入力してください。空欄・負数・小数は不可です。")
        .build());
    }
  });
  if (form.getItems().length !== schema.length) throw new Error("設問数が5問ではありません。");
  return ids;
}


function salonEmailInstructions_(form) {
  return "対象フォームの編集URL：" + form.getEditUrl() +
    "\n設定\n→ 回答\n→ メールアドレスを収集する\n→ 確認済み" +
    "\n管理者が画面で『確認済み』を確認した後、confirmEmailCollectionSetup を明示実行してください。" +
    "\ncollectsEmail()だけでは確認済み方式と手入力方式を区別できません。" +
    "\n収集方式を変更する前は resetEmailCollectionConfirmation を実行し、変更後に再確認してください。";
}


function salonManagedSheet_(ss, properties, key, name, headers) {
  var saved = properties.getProperty(key);
  var sheet = saved ? salonSheetById_(ss, saved) : ss.getSheetByName(name);
  if (!saved && sheet && sheet.getLastRow() !== 0) throw new Error("未管理のシートを上書きしません：" + name);
  if (!sheet) sheet = ss.insertSheet(name);
  properties.setProperty(key, String(sheet.getSheetId()));
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  var actual = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (JSON.stringify(actual) !== JSON.stringify(headers)) throw new Error("保存列が変更されています：" + name);
  sheet.setFrozenRows(1);
  return sheet;
}


function salonAccountsSheet_(ss, properties) {
  var sheet = salonManagedSheet_(ss, properties, SALON_KEYS_.accounts, "店舗アカウント", SalonAccounts.MASTER_HEADERS);
  var formula = salonAccountNameFormula_();
  // A列の店舗IDとC列のアカウント登録は再実行時も触らない。B列は正本からの表示用。
  var current = sheet.getRange("B2").getFormula();
  if (!current && sheet.getRange("B2").getValue() !== "") throw new Error("店舗名の自動表示列に手入力があります。");
  sheet.getRange("B2").setFormula(formula);
  sheet.setColumnWidth(1, 120); sheet.setColumnWidth(2, 230); sheet.setColumnWidth(3, 340);
  return sheet;
}


function salonMigrateLegacyForm_(form, ss, properties) {
  if (!form.getItems().some(function (item) { return item.getTitle() === "店舗名"; })) return form;
  // 旧6項目フォームの設問・回答を削除せず、新しい5項目フォームへ切り替える。
  var items = form.getItems();
  if (items.length !== SalonSheetAdapter.FIELDS.length || !SalonSheetAdapter.FIELDS.every(function (field) {
    return items.filter(function (item) { return item.getTitle() === field.title && item.getType() === FormApp.ItemType[field.kind]; }).length === 1;
  })) throw new Error("旧フォームに未管理の設問があります。移行を停止しました。");
  if (properties.getProperty(SALON_KEYS_.legacyForm)) throw new Error("保管済み旧フォームと現在のフォームを確認してください。");
  if (salonDestinationId_(form) !== ss.getId()) throw new Error("旧フォームの回答先が別ファイルに変更されています。");
  var oldResponse = salonResponseSheet_(ss, form, properties);
  var replacement = FormApp.create("日報（アカウント照合）", false);
  var update = {};
  update[SALON_KEYS_.legacyForm] = form.getId();
  update[SALON_KEYS_.legacyResponse] = String(oldResponse.getSheetId());
  update[SALON_KEYS_.form] = replacement.getId();
  update[SALON_KEYS_.items] = "{}";
  update[SALON_KEYS_.responseSheet] = "";
  properties.setProperties(update);
  return replacement;
}


function salonEnsureSubmitTrigger_(form) {
  if (ScriptApp.getProjectTriggers().some(function (trigger) { return trigger.getHandlerFunction() === "onSalonFormSubmit" && trigger.getTriggerSourceId() === form.getId(); })) {
    throw new Error("旧名のフォーム送信トリガーがあります。保全済みの移行手順を先に実施してください。重複登録しません。");
  }
  var matches = ScriptApp.getProjectTriggers().filter(function (trigger) {
    return trigger.getHandlerFunction() === "onSalonFormSubmit_" && trigger.getTriggerSourceId() === form.getId();
  });
  if (matches.length > 1) throw new Error("フォーム送信トリガーが重複しています。");
  if (!matches.length) ScriptApp.newTrigger("onSalonFormSubmit_").forForm(form).onFormSubmit().create();
}


/** 初回のみ専用フォームと専用スプレッドシートを作る。再実行で回答を消さない。 */
function setupTestEnvironment() {
  return salonWithLock_(salonSetup_);
}


function salonSetup_() {

    if (Session.getScriptTimeZone() !== SalonSheetAdapter.TIME_ZONE) throw new Error("Apps ScriptのタイムゾーンをAsia/Tokyoにしてください。");
    var properties = PropertiesService.getScriptProperties();
    var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
    var formId = properties.getProperty(SALON_KEYS_.form);
    var form;
    var ss;
    // 保存済み対象は、他のシート・設問を書き換える前に読み取りだけで確認する。
    try {
      if (!formId && (properties.getProperty(SALON_KEYS_.items) || properties.getProperty(SALON_KEYS_.legacyForm) ||
          properties.getProperty(SALON_KEYS_.responseSheet) || properties.getProperty(SALON_KEYS_.saved))) {
        throw new Error("既存環境のフォームIDがありません。自動で作り直しません。");
      }
      if (formId) {
        if (!ssId) throw new Error("保存済みフォームのSpreadsheet IDがありません。");
        form = FormApp.openById(formId);
        var legacy = form.getItems().some(function (item) { return item.getTitle() === "店舗名"; });
        if (!legacy) salonCheckCurrentForm_(form, properties, true);
        else if (properties.getProperty(SALON_KEYS_.legacyForm)) throw new Error("保管済み旧フォームと現行フォームを確認してください。");
      }
      if (ssId) {
        ss = SpreadsheetApp.openById(ssId);
        salonRequireJapan_(ss);
        if (form) salonCheckDestination_(ss, form, properties);
      }
    } catch (error) {
      salonInvalidateEmailApproval_(properties);
      throw error;
    }
    if (!ssId) {
      ss = SpreadsheetApp.create("日報回答");
      properties.setProperty(SALON_KEYS_.spreadsheet, ss.getId());
      // この処理で新規作成したブックに限り、初送信時の台帳作成を許可する。
      properties.setProperty(SALON_KEYS_.sendSheet, "NEW");
      // Spreadsheetの設定APIの戻り値には依存せず、個別に呼び出す。
      ss.setSpreadsheetTimeZone(SalonSheetAdapter.TIME_ZONE);
      ss.setSpreadsheetLocale("ja_JP");
    }
    salonRequireJapan_(ss);
    var earlySetup=(legacy || properties.getProperty(SALON_KEYS_.legacyForm)) &&
      !properties.getProperty(SALON_KEYS_.accounts) && !properties.getProperty(SALON_KEYS_.saved) &&
      !ss.getSheetByName("店舗アカウント") && !ss.getSheetByName("日報保存");
    salonInitMaster_(ss,properties,!ssId ? "new" : earlySetup ? "legacy" : null);
    if (!formId) {
      form = FormApp.create("日報（アカウント照合）", false);
      properties.setProperty(SALON_KEYS_.form, form.getId());
    }
    try {
      form = salonMigrateLegacyForm_(form, ss, properties);
      salonEnsureItems_(form, properties);
      salonCheckCurrentForm_(form, properties, false);
    } catch (error) { salonInvalidateEmailApproval_(properties); throw error; }
    form.setDescription("店舗は確認済みGoogleアカウントから自動特定します。訂正は同じ営業日で再回答してください。回答日時は自動記録されます。")
      .setLimitOneResponsePerUser(false).setAllowResponseEdits(false)
      .setPublishingSummary(false).setShowLinkToRespondAgain(true).setShuffleQuestions(false);
    var destination = salonDestinationId_(form);
    if (!destination) form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    else if (destination !== ss.getId()) throw new Error("回答先が別ファイルに変更されています。付け替えません。");
    var responseSheet = salonResponseSheet_(ss, form, properties);
    var preview = salonPreviewSheet_(ss, properties);
    salonInitializePreview_(preview);
    var accounts = salonAccountsSheet_(ss, properties);
    var saved = salonManagedSheet_(ss, properties, SALON_KEYS_.saved, "日報保存", SalonAccounts.SAVED_HEADERS);
    var approval = salonEmailApproval_(form, properties);
    if (approval.confirmed) {
      salonEnsureSubmitTrigger_(form);
      if (form.supportsAdvancedResponderPermissions()) form.setPublished(true);
      form.setAcceptingResponses(true);
      var legacyFormId = properties.getProperty(SALON_KEYS_.legacyForm);
      if (legacyFormId) FormApp.openById(legacyFormId).setAcceptingResponses(false);
    }
    var info = {
      status: approval.confirmed ? "READY" : "AWAITING_EMAIL_CONFIRMATION",
      formUrl: form.getPublishedUrl(), formEditUrl: form.getEditUrl(),
      spreadsheetUrl: ss.getUrl(), previewUrl: ss.getUrl() + "#gid=" + preview.getSheetId(),
      responseSheetId: responseSheet.getSheetId(), questionCount: form.getItems().length,
      emailConfirmedAt: approval.confirmed ? approval.confirmedAt : null,
      accountsUrl: ss.getUrl() + "#gid=" + accounts.getSheetId(),
      savedUrl: ss.getUrl() + "#gid=" + saved.getSheetId()
    };
    console.log(JSON.stringify(info, null, 2));
    if (!approval.confirmed) console.log(salonEmailInstructions_(form));
    return info;
}


/** 管理者が画面で「確認済み」を選んだ後だけ明示実行する。オンだけを本人確認の証明にしない。 */
function confirmEmailCollectionSetup() {
  return salonWithLock_(function () {
    var properties = PropertiesService.getScriptProperties();
    var form;
    try {
      var formId = properties.getProperty(SALON_KEYS_.form);
      var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
      if (!formId || !ssId) throw new Error("先にsetupTestEnvironmentを実行してください。");
      form = FormApp.openById(formId);
      salonCheckCurrentForm_(form, properties, false);
      var ss = SpreadsheetApp.openById(ssId);
      salonRequireJapan_(ss);
      salonCheckDestination_(ss, form, properties);
    } catch (error) {
      salonInvalidateEmailApproval_(properties);
      throw error;
    }
    var approval = salonEmailApproval_(form, properties);
    if (!approval.collectionOn) throw new Error("メール収集がオフまたは確認不能です。画面で『確認済み』を設定してから再確認してください。");
    if (!approval.confirmed) {
      properties.setProperty(SALON_KEYS_.emailApproval, JSON.stringify({ formId: form.getId(), confirmedAt: new Date().toISOString() }));
    }
    return salonSetup_();
  });
}


/** 収集方式を変更する前の無効化。変更後は管理者が画面を確認し、確認用関数を再実行する。 */
function resetEmailCollectionConfirmation() {
  return salonWithLock_(function () {
    salonInvalidateEmailApproval_(PropertiesService.getScriptProperties());
    console.log("メール収集設定の確認を無効化しました。方式変更後、『確認済み』を画面で確認しconfirmEmailCollectionSetupを実行してください。");
  });
}


/** 引数なしは日本時間の昨日。例：previewReport('2026-12-10')。 */
function previewReport(targetDate) {
  return salonWithLock_(function () { return salonPreview_(salonEnvironment_(), targetDate).message; });
}


/** Apps Scriptエディターで実行。対象日はプレビューシートのC4から読む。 */
function previewFromSheet() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    return salonPreview_(environment, environment.preview.getRange("C4").getValue()).message;
  });
}


/** 管理者が初回に実行。日次・編集トリガーだけを追加し、フォーム送信トリガーには触らない。 */
function setupDailyReports() {
  return salonWithLock_(function () {
    var target = salonDailyTarget_();
    var label = target.preview.getRange("B7");
    var checkbox = target.preview.getRange("C7");
    var fresh = label.getValue() === "" && checkbox.getValue() === "" &&
      !label.getDataValidation() && !checkbox.getDataValidation();
    var existing = label.getValue() === "再集計" && salonDailyCheckbox_(checkbox) &&
      (checkbox.getValue() === false || checkbox.getValue() === true);
    if (label.getFormula() || checkbox.getFormula() || label.isPartOfMerge() || checkbox.isPartOfMerge() || (!fresh && !existing)) {
      throw new Error("B7またはC7が別用途で使用されています。上書きしません。");
    }
    if (!Number.isInteger(SALON_DAILY_HOUR_) || SALON_DAILY_HOUR_ < 0 || SALON_DAILY_HOUR_ > 23) {
      throw new Error("日次実行時刻は0から23の整数で指定してください。");
    }
    var triggers = ScriptApp.getProjectTriggers();
    if (triggers.some(function (trigger) { return ["runDailyReports", "onDailyReportEdit"].indexOf(trigger.getHandlerFunction()) !== -1; })) {
      throw new Error("旧名の日次トリガーがあります。移行手順を先に実施してください。既存の登録を変更しません。");
    }
    var daily = triggers.filter(function (trigger) { return trigger.getHandlerFunction() === "runDailyReports_"; });
    var edits = triggers.filter(function (trigger) { return trigger.getHandlerFunction() === "onDailyReportEdit_"; });
    if (daily.length > 1 || edits.length > 1 ||
        daily.some(function (trigger) { return trigger.getEventType() !== ScriptApp.EventType.CLOCK || trigger.getTriggerSource() !== ScriptApp.TriggerSource.CLOCK; }) ||
        edits.some(function (trigger) { return trigger.getEventType() !== ScriptApp.EventType.ON_EDIT ||
          trigger.getTriggerSource() !== ScriptApp.TriggerSource.SPREADSHEETS || trigger.getTriggerSourceId() !== target.ss.getId(); })) {
      throw new Error("日次集計用トリガーの対象または件数が不正です。既存トリガーは変更しません。");
    }
    if (fresh) { label.setValue("再集計"); checkbox.insertCheckboxes(); }
    if (!daily.length) ScriptApp.newTrigger("runDailyReports_").timeBased()
      .atHour(SALON_DAILY_HOUR_).everyDays(1).inTimezone(SalonSheetAdapter.TIME_ZONE).create();
    if (!edits.length) ScriptApp.newTrigger("onDailyReportEdit_").forSpreadsheet(target.ss).onEdit().create();
    var info = { previewUrl: target.ss.getUrl() + "#gid=" + target.preview.getSheetId(),
      timeZone: SalonSheetAdapter.TIME_ZONE, dailyHour: SALON_DAILY_HOUR_,
      instructions: "C4で営業日を指定し、C7をチェックすると再集計します。毎朝の自動集計では日本時間の前日分に戻ります。" };
    console.log(JSON.stringify(info, null, 2));
    return info;
  });
}


/* 実シート・実フォームの動作検証。保守・検証版だけに含める。 */


/** Google上の実シートに4ケースを置き、getValues()経由で既存期待文と照合する。 */
function verifySheetScenarios() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    var results = [];
    SalonVerificationCases.forEach(function (scenario) {
      var name = "検証_ケース" + scenario.number;
      var sheet = environment.ss.getSheetByName(name) || environment.ss.insertSheet(name);
      if (sheet.getFormUrl()) throw new Error("回答先シートを検証データで上書きしません。");
      if (sheet.getLastRow() === 0) {
        var rows = [SalonSheetVerification.headers()].concat(scenario.rows.map(function (row) {
          return row.map(function (cell) { return cell && cell.date ? new Date(cell.date) : cell; });
        }));
        sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
        sheet.getRange(2, 1, rows.length - 1, 1).setNumberFormat("yyyy-MM-dd HH:mm:ss");
        sheet.getRange(2, 3, rows.length - 1, 1).setNumberFormat("yyyy-MM-dd");
        sheet.setFrozenRows(1);
      }
      // 既存の検証データも書き換えず読み直す。差異があれば失敗する。
      var values = sheet.getDataRange().getValues();
      if (values.length !== scenario.rows.length + 1) throw new Error(name + "の回答行数が一致しません。");
      var output = SalonSheetVerification.previewFromRows(values, {
        stores: SalonDemo.stores, label:SalonDemo.label, sheetId: sheet.getSheetId(), targetDate: scenario.targetDate
      });
      if (output.message + "\n" !== scenario.expectedReport) throw new Error(name + "の報告文が既存期待値と一致しません。");
      results.push({ caseNumber: scenario.number, matched: true, message: output.message });
      console.log("ケース" + scenario.number + "：実シート読込・既存期待文と全文一致\n" + output.message);
    });
    return results;
  });
}


/** 実フォームの送信確認用URLを作る。回答自体は送信せず、履歴も消さない。 */
function prepareSmokeTest() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    var smoke = { date: SalonDailyReport.getYesterdayInJapan(),
      marker: "動作確認 " + Utilities.getUuid() };
    var ids = JSON.parse(environment.properties.getProperty(SALON_KEYS_.items));
    var response = environment.form.createResponse();
    SalonAccounts.FORM_FIELDS.forEach(function (field) {
      var item = environment.form.getItemById(Number(ids[field.key]));
      var answer;
      if (field.kind === "DATE") answer = item.asDateItem().createResponse(new Date(smoke.date + "T12:00:00+09:00"));
      else if (field.kind === "TEXT") answer = item.asTextItem().createResponse("0");
      else answer = item.asParagraphTextItem().createResponse(smoke.marker);
      response.withItemResponse(answer);
    });
    environment.properties.setProperty(SALON_KEYS_.smoke, JSON.stringify(smoke));
    var url = response.toPrefilledUrl();
    console.log("実機確認用です。店舗アカウントに自分のメールを登録してから、このURLで送信しverifySmokeTestを実行してください。\n" + url);
    return url;
  });
}


/** 実フォーム回答がシートに入り、最新回答としてプレビューに出たことを照合する。 */
function verifySmokeTest() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    var saved = environment.properties.getProperty(SALON_KEYS_.smoke);
    if (!saved) throw new Error("先にprepareSmokeTestを実行してください。");
    var smoke = JSON.parse(saved);
    var records = SalonAccounts.savedRowsToSubmissions(environment.saved.getDataRange().getValues(), salonMaster_().config.all);
    var found = records.filter(function (record) {
      return record.businessDate === smoke.date && record.notes === smoke.marker;
    });
    if (!found.length) throw new Error("照合済みの検証回答がまだシートにありません。日報保存の要確認・トリガーの実行結果と反映待ちを確認してください。");
    if (found.some(function (record) { return record.salesYen !== 0 || record.visitors !== 0 || record.sameDayCancellations !== 0; })) {
      throw new Error("検証回答の数値が0ではありません。");
    }
    var output = salonPreview_(environment, smoke.date);
    if (!output.result.selectedSubmissions.some(function (record) { return record.notes === smoke.marker; }) ||
        output.message.indexOf(smoke.marker) === -1) throw new Error("検証回答が最新回答としてプレビューに採用されていません。");
    console.log("実フォーム回答 → 回答シート → プレビューへの反映を確認しました。");
    return output.message;
  });
}

