"use strict";

const stores = require("../config/stores.json");
const { createSubmission, validateBusinessDate } = require("../src/report");
const SAMPLE_DATE = "2026-12-10";

function createScenario(caseNumber, businessDate = SAMPLE_DATE) {
  validateBusinessDate(businessDate);
  if (![1, 2, 3, 4].includes(caseNumber)) throw new Error("ケースは1〜4を指定してください。");
  const records = stores.map((store, index) => createSubmission({
    storeId: store.id,
    businessDate,
    salesYen: 10000,
    visitors: 20,
    sameDayCancellations: 1,
    notes: index === 0 ? "タオルの在庫が少ないため、補充をお願いします。"
      : index === 6 ? "シャンプー台1台の点検をお願いします。" : ""
  }, {
    id: `sample-${businessDate}-${store.id}`,
    submittedAt: `${businessDate}T20:00:00+09:00`
  }, stores));

  if (caseNumber === 2) return records.slice(0, 11);
  if (caseNumber === 3) {
    records[11] = { ...records[11], salesYen: 0, visitors: 0, sameDayCancellations: 0 };
  }
  if (caseNumber === 4) {
    const nextDay = new Date(`${businessDate}T00:00:00Z`);
    nextDay.setUTCDate(nextDay.getUTCDate() + 1);
    records.push(createSubmission({
      storeId: stores[0].id,
      businessDate,
      salesYen: 12000,
      visitors: 22,
      sameDayCancellations: 0,
      notes: "タオルの補充をお願いします。売上と来店客数を訂正しました。"
    }, {
      id: `sample-${businessDate}-${stores[0].id}-correction`,
      submittedAt: `${nextDay.toISOString().slice(0, 10)}T08:00:00+09:00`
    }, stores));
  }
  return records;
}

module.exports = { createScenario, SAMPLE_DATE };
