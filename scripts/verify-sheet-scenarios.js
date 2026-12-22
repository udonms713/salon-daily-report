"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { spawnSync } = require("node:child_process");
const stores = require("../config/stores.json");
const { createSheetScenario } = require("../samples/sheet-scenarios");
const { buildArtifacts } = require("./build-gas");
const ROOT = path.resolve(__dirname, "..");
// 運用版は検証用のpreviewFromRowsを持たない。外部試験から共通変換・集計・整形を呼ぶ。
const contexts = [false, true].map(maintenance => {
  const directory = maintenance ? "apps-script-maintenance" : "apps-script";
  const source = fs.readFileSync(path.join(ROOT, directory, "Code.gs"), "utf8");
  assert.equal(source, buildArtifacts({ maintenance })["Code.gs"], directory + "の生成物が古い状態です。");
  const context = vm.createContext({});
  vm.runInContext(source, context, { filename: directory + "/Code.gs" });
  return { directory, context, maintenance };
});

for (let caseNumber = 1; caseNumber <= 4; caseNumber++) {
  const rows = createSheetScenario(caseNumber);
  const original = JSON.stringify(rows);
  const node = spawnSync(process.execPath, [path.join(ROOT, "src/cli.js"), "--date", "2026-12-10", "--case", String(caseNumber)], {
    cwd: ROOT, encoding: "utf8", windowsHide: true, timeout: 10000
  });
  assert.equal(node.error, undefined);
  assert.equal(node.status, 0, node.stderr);
  const expected = fs.readFileSync(path.join(ROOT, `test/expected/case-${caseNumber}.txt`), "utf8").replace(/\r\n/g, "\n");
  let message;
  for (const { context, maintenance } of contexts) {
    const options = { stores, label: require("../samples/demo.json").label, sheetId: "local-verification", targetDate: "2026-12-10" };
    const submissions = context.SalonSheetAdapter.rowsToSubmissions(rows, options);
    const result = context.SalonDailyReport.aggregateDailyReports({ ...options, submissions });
    message = context.SalonDailyReport.formatReport(result);
    assert.equal(message + "\n", expected);
    assert.equal(message + "\n", node.stdout.replace(/\r\n/g, "\n"));
    if (maintenance) assert.equal(context.SalonSheetVerification.previewFromRows(rows, options).message, message);
  }
  assert.equal(JSON.stringify(rows), original);
  console.log(`【シート形式ケース${caseNumber}：運用版・保守検証版・Node CLI・既存期待文の全文一致】`);
  console.log(message + "\n");
}
console.log("ローカル検証完了：4ケース一致。Googleサービスへの実接続は、このコマンドでは検証していません。");
