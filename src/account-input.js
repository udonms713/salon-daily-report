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
