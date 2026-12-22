"use strict";

const fs = require("node:fs");
const path = require("node:path");
const ROOT = path.resolve(__dirname, "..");

function buildArtifacts({ maintenance = false } = {}) {
  const read = (file) => fs.readFileSync(path.join(ROOT, file), "utf8").replace(/\r\n/g, "\n");

  // 運用版は検証モジュール・サンプル・期待文を読み込まない。
  const maintenanceSources = [];
  if (maintenance) {
    const { createSheetScenario } = require("../samples/sheet-scenarios");
    const { SAMPLE_DATE } = require("../samples/scenarios");
    const fixtures = [1, 2, 3, 4].map((number) => ({
      number, targetDate: SAMPLE_DATE,
      rows: createSheetScenario(number).slice(1).map((row) => row.map((cell) => cell instanceof Date ? { date: cell.toISOString() } : cell)),
      expectedReport: read(`test/expected/case-${number}.txt`)
    }));
    maintenanceSources.push("var SalonDemo = "+JSON.stringify({stores:JSON.parse(read("config/stores.json")),label:JSON.parse(read("samples/demo.json")).label})+";", read("gas/store-setup.js"),read("src/sheet-verification.js"),
      "// 検証データと期待文は既存のサンプル・期待文から自動生成する。",
      "var SalonVerificationCases = " + JSON.stringify(fixtures, null, 2) + ";",
      read("gas/maintenance.js"), read("gas/verification.js"));
  }
  const code = [
    maintenance
      ? "// 保守・検証版：自動生成。直接編集せず npm run build:gas:maintenance を実行してください。"
      : "// 運用版：自動生成。直接編集せず npm run build:gas を実行してください。",
    "// 正本：src/report.js, src/sheet-adapter.js, src/account-input.js, src/account-resolver.js, src/store-timeline.js, gas/store-master.js, gas/store-delete.js, gas/runtime.js, gas/web.js, gas/web-accounts.js, gas/web-history.js, gas/web-chatwork.js, gas/business-date.js, gas/csv.js",
    maintenance
      ? "// 追加正本：gas/store-setup.js, src/sheet-verification.js, gas/maintenance.js, gas/verification.js（サンプル・期待文は保守検証用だけ）"
      : "// 初期構築・保守・検証用ソースと検証データは含みません。",
    read("src/report.js"),
    read("src/sheet-adapter.js"),
    read("src/account-input.js"),
    read("src/account-resolver.js"),
    read("src/store-timeline.js"),
    read("gas/runtime.js"),
    read("gas/web.js"),
    read("gas/web-accounts.js"),
    read("gas/web-history.js"),
    read("gas/web-chatwork.js"),
    read("gas/business-date.js"),
    read("gas/csv.js"), read("gas/store-master.js"), read("gas/store-delete.js"),
    ...maintenanceSources
  ].join("\n\n") + "\n";
  var html = read("web/index.html")
    .replace("<!-- STYLES -->", () => "<style>\n" + read("web/styles.css") + "</style>")
    .replace("<!-- HISTORY_CSS -->", () => "<style>\n" + read("web/history.css") + "</style>")
    .replace("<!-- CHATWORK_CSS -->", () => "<style>\n" + read("web/chatwork.css") + "</style>")
    .replace("<!-- CHATWORK -->", () => "<script>\n" + read("web/chatwork.js") + "</script>")
    .replace("<!-- HISTORY -->", () => "<script>\n" + read("web/history.js") + "</script>")
    .replace("<!-- SCRIPT -->", () => "<script>\n" + read("web/client.js") + "</script>")
    .replace("<!-- ACCOUNTS -->", () => "<script>\n" + read("src/account-input.js") + "</script>\n<script>\n" + read("src/store-timeline.js") + "\n" + read("web/accounts.js") + "</script>");
  const files = { "Code.gs": code, "appsscript.json": read("gas/appsscript.json"), "Headquarters.html": html };
  files["Chatwork.gs"] = read("gas/chatwork.js");
  if (maintenance) files["Chatwork.gs"] += "\n" + read("gas/chatwork-test.js");
  return files;
}

function main(argv) {
  if (argv.some((arg) => !["--check", "--maintenance"].includes(arg))) throw new Error("引数は--check、--maintenanceのみ指定できます。");
  const check = argv.includes("--check");
  const maintenance = argv.includes("--maintenance");
  const files = buildArtifacts({ maintenance });
  const directory = path.join(ROOT, maintenance ? "apps-script-maintenance" : "apps-script");
  if (!check) fs.mkdirSync(directory, { recursive: true });
  for (const [name, source] of Object.entries(files)) {
    const file = path.join(directory, name);
    if (check) {
      if (!fs.existsSync(file) || fs.readFileSync(file, "utf8") !== source) {
        throw new Error(`${directory}/${name}が共通ソースと一致しません。npm run ${maintenance ? "build:gas:maintenance" : "build:gas"}を実行してください。`);
      }
    } else fs.writeFileSync(file, source, "utf8");
  }
  console.log(`${maintenance ? "保守・検証版" : "運用版"}：${check ? "生成物は共通ソースと一致しています。" : Object.keys(files).join("・") + "を正本から生成しました。"}`);
}

if (require.main === module) {
  try { main(process.argv.slice(2)); }
  catch (error) { console.error(error.message); process.exitCode = 1; }
}

module.exports = { buildArtifacts };
