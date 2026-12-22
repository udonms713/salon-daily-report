#!/usr/bin/env node
"use strict";

const fs = require("node:fs");
const path = require("node:path");
const readline = require("node:readline");
const { randomUUID } = require("node:crypto");
const report = require("./report");
const demoStores = require("../config/stores.json");
const timeline = require("./store-timeline");
const { createScenario } = require("../samples/scenarios");
const SAMPLE_DATA = path.resolve(__dirname, "../samples/submissions.jsonl");
const DEFAULT_DATA = path.resolve(__dirname, "../data/submissions.jsonl");

function parseOptions(argv) {
  const args = [...argv];
  const command = args[0] === "submit" || args[0] === "report" ? args.shift() : "report";
  const options = { command };
  while (args.length) {
    const flag = args.shift();
    if (flag === "--help" || flag === "-h") { options.help = true; continue; }
    const key = { "--date": "date", "--case": "caseNumber", "--data": "data", "--master":"master" }[flag];
    if (!key) throw new Error(`不明な引数です：${flag}`);
    if (options[key] !== undefined) throw new Error(`引数が重複しています：${flag}`);
    if (!args.length || args[0].startsWith("--")) throw new Error(`${flag}の値が必要です。`);
    options[key] = args.shift();
  }
  if (options.date !== undefined) report.validateBusinessDate(options.date);
  if (options.caseNumber !== undefined) {
    if (!/^[1-4]$/.test(options.caseNumber)) throw new Error("--caseには1〜4を指定してください。");
    options.caseNumber = Number(options.caseNumber);
    if (options.data !== undefined || options.master !== undefined) throw new Error("--caseと--dataは同時に指定できません。");
  }
  if (command === "submit" && (options.date !== undefined || options.caseNumber !== undefined)) {
    throw new Error("submitでは--dataと--masterを指定できます。営業日は入力画面で指定してください。");
  }
  return options;
}

function readSubmissions(file) {
  const source = fs.readFileSync(file, "utf8").replace(/^\uFEFF/, "");
  return source.split(/\r?\n/).flatMap((line, index) => {
    if (!line.trim()) return [];
    try { return [JSON.parse(line)]; }
    catch { throw new Error(`日報ファイルの${index + 1}行目が不正なJSONです。`); }
  });
}

function appendSubmission(file, fields, stores = demoStores, registry) {
  // 回答ID・回答日時は必ずシステム側で生成する。過去の行は書き換えない。
  const record = report.createSubmission(fields, {
    id: randomUUID(), submittedAt: new Date().toISOString()
  }, stores);
  const exists = fs.existsSync(file);
  const previous = exists ? readSubmissions(file) : [];
  report.aggregateDailyReports({ stores, submissions: [...previous, record].filter(r=>!registry || r.businessDate===fields.businessDate), targetDate: fields.businessDate });
  const source = exists ? fs.readFileSync(file, "utf8") : "";
  const separator = source && !source.endsWith("\n") ? "\n" : "";
  fs.appendFileSync(file, separator + JSON.stringify(record) + "\n", "utf8");
  return record;
}

async function promptSubmission(stores,registry) {
  // 非同期イテレーターを使い、対話入力とパイプ入力の両方で行を失わない。
  const rl = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
  const input = rl[Symbol.asyncIterator]();
  async function ask(label, validate) {
    while (true) {
      process.stdout.write(label);
      const answer = await input.next();
      if (answer.done) throw new Error("入力が途中で終了しました。保存していません。");
      try { return validate(answer.value.trim()); }
      catch (error) { process.stdout.write(`${error.message}\n`); }
    }
  }
  function integer(label) {
    return (text) => {
      if (!/^\d+$/.test(text) || !Number.isSafeInteger(Number(text))) {
        throw new Error(`${label}は0以上の整数を入力してください。0の場合も0を入力します。`);
      }
      return Number(text);
    };
  }
  try {
    console.log("店舗日報（入力は6項目、回答日時は自動記録）");
    stores.forEach((store, index) => console.log(`${index + 1}. ${store.name}`));
    const storeId = await ask("1. 店舗の番号（1〜"+stores.length+"）：", (text) => {
      if (!/^[1-9][0-9]*$/.test(text) || Number(text)>stores.length) throw new Error("登録済み店舗の番号を選択してください。");
      return stores[Number(text) - 1].id;
    });
    const businessDate = await ask("2. 営業日（YYYY-MM-DD）：", text => {
      report.validateBusinessDate(text);
      if (registry && !registry.stores(text).some(s=>s.id===storeId)) throw Error("集計対象外の日付です。");
      return text;
    });
    const salesYen = await ask("3. 売上金額（税込・円）：", integer("売上金額"));
    const visitors = await ask("4. 来店客数（人）：", integer("来店客数"));
    const sameDayCancellations = await ask("5. 当日キャンセル件数（件）：", integer("当日キャンセル件数"));
    const notes = await ask("6. 本部への連絡事項（任意・空欄可）：", (text) => text);
    return { storeId, businessDate, salesYen, visitors, sameDayCancellations, notes };
  } finally {
    rl.close();
  }
}

async function main(argv) {
  const options = parseOptions(argv);
  if (options.help) {
    console.log([
      "店舗日報集計（外部接続なし）",
      "node .\\src\\cli.js                         日本時間の昨日分を集計",
      "node .\\src\\cli.js --date 2026-12-10       対象日を指定",
      "node .\\src\\cli.js --date 2026-12-10 --case 2  検証ケース1〜4",
      "node .\\src\\cli.js submit                  6項目を入力して追記",
      "--master <JSON>                            店舗履歴（専用の--dataと併用）",
      "--data <JSONLファイル>                      保存先／読込先を指定",
      "npm test                                   自動テスト",
      "npm run verify                             4ケースの実報告文を照合・表示"
    ].join("\n"));
    return;
  }
  const registry=options.master ? timeline.compile(JSON.parse(fs.readFileSync(options.master,"utf8"))) : null;
  if (registry && !options.data) throw Error("--masterには専用の--dataも指定してください。");
  // 配布用の架空回答は固定し、個別の入力は公開対象外の data/ に保存する。
  const file = options.data === undefined
    ? (options.command === "submit" || fs.existsSync(DEFAULT_DATA) ? DEFAULT_DATA : SAMPLE_DATA)
    : path.resolve(options.data);
  if (options.command === "submit") {
    if (file.toLowerCase() === SAMPLE_DATA.toLowerCase()) throw new Error("配布サンプルへの追記はできません。別の保存先を指定してください。");
    const stores=registry ? registry.all : demoStores;
    if(!stores.length) throw Error("先に店舗を登録してください。");
    const fields = await promptSubmission(stores,registry);
    if (options.data === undefined && !fs.existsSync(file)) {
      fs.mkdirSync(path.dirname(file), { recursive: true });
      fs.copyFileSync(SAMPLE_DATA, file, fs.constants.COPYFILE_EXCL);
    }
    const record = appendSubmission(file, fields, registry ? registry.stores(fields.businessDate) : stores,registry);
    console.log(`\n日報を保存しました。\n店舗：${registry ? registry.at(record.storeId,record.businessDate).name : stores.find((store) => store.id === record.storeId).name}\n営業日：${record.businessDate}\n回答日時（システム）：${record.submittedAt}`);
    return;
  }
  const targetDate = options.date === undefined ? report.getYesterdayInJapan() : options.date;
  const submissions = options.caseNumber === undefined
    ? readSubmissions(file) : createScenario(options.caseNumber, targetDate);
  const stores=registry ? registry.stores(targetDate) : demoStores;
  const label=registry ? registry.label(targetDate) : require("../samples/demo.json").label;
  const selected=registry ? submissions.filter(r=>r.businessDate===targetDate) : submissions;
  console.log(report.formatReport(report.aggregateDailyReports({ stores, label, submissions:selected, targetDate })));
}

if (require.main === module) {
  main(process.argv.slice(2)).catch((error) => {
    console.error(`エラー：${error.message}`);
    process.exitCode = 1;
  });
}

module.exports = { parseOptions, readSubmissions, appendSubmission, main };
