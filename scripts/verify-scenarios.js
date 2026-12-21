"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");
const ROOT = path.resolve(__dirname, "..");
const descriptions = ["全12店が提出", "虹坂店が未提出", "虹坂店が3項目とも0で提出", "青葉店が翌朝に訂正・旧回答を保持"];

for (let caseNumber = 1; caseNumber <= 4; caseNumber++) {
  const actual = spawnSync(process.execPath, [path.join(ROOT, "src/cli.js"), "--date", "2026-12-10", "--case", String(caseNumber)], {
    cwd: ROOT, encoding: "utf8", timeout: 10000, windowsHide: true
  });
  assert.equal(actual.error, undefined);
  assert.equal(actual.status, 0, actual.stderr);
  assert.equal(actual.stderr, "");
  // 期待値は実装から生成せず、要求から独立に記述した全文を使用する。
  const expected = fs.readFileSync(path.join(ROOT, `test/expected/case-${caseNumber}.txt`), "utf8");
  assert.equal(actual.stdout.replace(/\r\n/g, "\n"), expected.replace(/\r\n/g, "\n"));
  console.log(`【ケース${caseNumber}：${descriptions[caseNumber - 1]}／全文一致】`);
  process.stdout.write(actual.stdout + "\n");
}
console.log("検証完了：4ケースすべてで、実行した報告文の全文が期待値と一致しました。");
