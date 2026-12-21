"use strict";

const stores = require("../config/stores.json");
const adapter = require("../src/sheet-adapter");
const verification = require("../src/sheet-verification");
const { createScenario, SAMPLE_DATE } = require("./scenarios");

// 実シート同様、日時・営業日はDate、数値はnumberとして扱う。
function submissionsToRows(records) {
  const byId = new Map(stores.map((store) => [store.id, store.name]));
  return [verification.headers(), ...records.map((record) => [
    new Date(record.submittedAt),
    ...adapter.FIELDS.map((field) => {
      if (field.key === "storeId") return byId.get(record.storeId);
      if (field.key === "businessDate") return new Date(`${record.businessDate}T00:00:00+09:00`);
      return record[field.key];
    })
  ])];
}

function createSheetScenario(caseNumber, date = SAMPLE_DATE) {
  return submissionsToRows(createScenario(caseNumber, date));
}

module.exports = { submissionsToRows, createSheetScenario };
