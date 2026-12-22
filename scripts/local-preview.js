"use strict";
// ローカル確認専用。すべてメモリ内の模擬Google環境で、終了時に変更を破棄する。
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");
const { createFakeGoogle } = require("../test/helpers/fake-google");
const { getYesterdayInJapan } = require("../src/report");
const stores = require("../config/stores.json");

function demo(now = Date.now(), dates = false) {
  const setup = createFakeGoogle();
  setup.state.now = now - 35 * 86400000;
  setup.setupReady();
  setup.context.setupDailyReports();
  const email = i => "staff" + (i + 1) + "@example.test";
  stores.forEach((s, i) => setup.accountsSheet().getRange(i + 2, 3).setValue(email(i)));
  setup.accountsSheet().getRange(stores.length+2, 1, 1, 3).setValues([[stores[0].id, stores[0].name, "sub@example.test"]]);
  const env = createFakeGoogle({ maintenance: false, persisted: setup.exportPersistentState() });
  env.state.now = now;
  const c = env.context, day = n => getYesterdayInJapan(new Date(now - n * 86400000));
  function submit(n, i, salesYen, notes = "", date = day(n), extra = 0, address = email(i), submittedAt) {
    const submitted = submittedAt ? Date.parse(submittedAt + "+09:00")
      : Date.parse(day(n - 1) + "T00:00:00+09:00") + (i + extra) * 1000;
    env.submitForm({ businessDate: date, salesYen, visitors: salesYen ? 14 + i : 0,
      sameDayCancellations: salesYen ? i % 3 : 0, notes }, address, new Date(submitted));
  }
  for (let n = 13; n >= 0; n--) {
    for (let i = 0; i < stores.length; i++) {
      // 営業日訂正の確認用に青葉店・月見店の移動先を空ける。
      if (dates && ((n === 3 && i === 0) || (n === 1 && i === 5))) continue;
      if (n === 0 ? i === 2 : (n + i) % 9 === 0 && n !== 3) continue;
      const amount = n === 0 ? [78000,130000,0,0,82000,51000,890,12345678,26350,98500,17000,80000][i]
        : (i + n + 1) * 6170;
      // 青葉店は通常の翌日送信。ほかの3例も直近7日間で比較できる。
      let submittedAt;
      if (n === 0 && i === 1) submittedAt = day(0) + "T22:00:00"; // 桜台店・当日
      if (n === 0 && i === 5) submittedAt = day(1) + "T23:59:59"; // 月見店・翌日を誤入力
      if (n === 2 && i === 8) submittedAt = day(-1) + "T00:00:20"; // 風町店・3日前
      let notes = "";
      if (n === 0 && i === 1) notes = "備品の確認をお願いします。\n" + "週末の予約状況と各担当の出勤予定を確認しました。".repeat(12);
      if (n === 0 && i === 3) notes = "設備点検のため本日は休業しました。";
      if (n === 0 && i === 4) notes = "除外中の連絡事項です。";
      if (n === 0 && i === 5) notes = "営業日の確認をお願いします。\n受付 <A> & <B>";
      if (n === 6 && i === 11) notes = "入口の照明を交換しました。";
      submit(n, i, amount, notes, day(n), 0, email(i), submittedAt);
    }
  }
  if (dates) submit(3, 6, 61000, "人数を訂正しました。", day(3), 25);
  submit(0, 0, 85000, "訂正後の売上です。", day(0), 35, "sub@example.test");
  submit(0, 6, 15000, "営業日を確認してください。", day(-90), 50);
  submit(0, 8, 10500, "過去分の訂正です。", day(80), 60);
  submit(0, 2, 22000, "店舗未確定の例", day(0), 70, "unknown@example.test");
  const detail = c.getResponseHistory({ storeId: stores[4].id, date: day(0) });
  const saved = c.setResponseCancellation({ storeId: detail.storeId, date: detail.date,
    snapshot: detail.snapshot, id: detail.records[0].id, cancel: true });
  if (!saved.saved) throw Error("検証データの初期化失敗");
  c.runDailyReports_();
  return env;
}

// 実際の設定を読まず、外部通信はこのVM内の固定応答だけで完結する。
function deliveryDemo(now = Date.now(), dates = false) {
  const env = demo(now, dates), c = env.context;
  const day = n => getYesterdayInJapan(new Date(now - n * 86400000));
  env.properties.setProperty("CHATWORK_API_TOKEN", "local-mock").setProperty("CHATWORK_ROOM_ID", "322");
  let count = 0, uncertain = false, reject = false;
  c.UrlFetchApp.fetch = (url, options) => {
    const me = url === "https://api.chatwork.com/v2/me" && options.method === "get";
    if (!me && (url !== "https://api.chatwork.com/v2/rooms/322/messages" || options.method !== "post" || uncertain)) {
      throw new Error("模擬応答なし");
    }
    const data = me ? { room_id: 322 } : { message_id: String(++count) };
    return { getResponseCode: () => reject && !me ? 403 : 200, getContentText: () => JSON.stringify(data) };
  };
  function manual(n) {
    const businessDate = day(n);
    const preview = c.recalculateHeadquartersReport({ businessDate, snapshot: c.getHeadquartersPreview().snapshot });
    const result = c.sendChatworkReport({ businessDate, snapshot: preview.snapshot, confirmation: preview.chatwork.confirmation });
    if (result.status !== (uncertain ? "送信結果要確認" : reject ? "送信失敗" : "送信済み")) throw Error("模擬送信の初期化失敗");
  }
  env.properties.setProperty("salon.chatworkAuto", "ON");
  env.state.now = now - 6 * 86400000;
  c.runDailyReports_();
  env.state.now += 86400000;
  manual(5);
  env.state.now += 1000;
  env.submitForm({ businessDate: day(5), salesYen: 99000, visitors: 21, sameDayCancellations: 0,
    notes: "売上と来店客数を訂正しました。" }, "staff1@example.test", new Date(env.state.now));
  manual(5);
  for (const n of [4, 3, 2, 1]) {
    env.state.now = now - n * 86400000;
    uncertain = n === 3;
    reject = n === 4;
    manual(n);
  }
  // 直近の朝は手動送信済みのため見送り。利用者の確認開始時にはOFFに戻す。
  c.runDailyReports_();
  env.properties.setProperty("salon.chatworkAuto", "OFF");
  env.state.now = now;
  env.submitForm({ businessDate: day(2), salesYen: 95000, visitors: 18, sameDayCancellations: 1,
    notes: "訂正後の売上を反映しました。" }, "staff1@example.test", new Date(now));
  c.runDailyReports_();
  return env;
}

function dateDemo(now = Date.now()) {
  const env = deliveryDemo(now, true), c = env.context;
  // 森野店の訂正を1件だけ用意。取り消し・再訂正を他店と独立して確認できる。
  const day = n => getYesterdayInJapan(new Date(now - n * 86400000));
  const d = c.getResponseHistory({storeId:stores[7].id, date:day(3)});
  const move = {storeId:d.storeId, date:d.date, id:d.records[0].id, snapshot:d.snapshot,
    to:day(2), reason:"営業日を1日早く入力したため", undo:false};
  const plan = c.previewBusinessDateChange(move);
  const result = c.saveBusinessDateChange({...move, confirmation:plan.confirmation, choice:""});
  if (!result.saved || !result.days) throw Error("確認用の営業日訂正に失敗しました。");
  return env;
}

function emptyDemo(now = Date.now()) {
  const setup = createFakeGoogle();
  setup.state.now = now;
  setup.setupReady(false);
  setup.context.setupDailyReports();
  const env = createFakeGoogle({ maintenance: false, persisted: setup.exportPersistentState() });
  env.state.now = now;
  return env;
}

function serve() {
  const empty = process.argv.includes("--empty");
  const env = empty ? emptyDemo() : dateDemo();
  // 直近の回答に加え、先月末の明細で月をまたぐ出力を確認する。
  const today = getYesterdayInJapan(new Date(env.state.now + 86400000));
  const previous = new Date(Date.parse(today.slice(0,7) + "-01T00:00:00Z") - 86400000).toISOString().slice(0,10);
  if (!empty) env.submitForm({businessDate:previous, salesYen:48200, visitors:12, sameDayCancellations:1,
    notes:'受付, "備品"の確認\n翌月に引き継ぎます。'}, "staff1@example.test", new Date(previous + "T21:30:00+09:00"));
  const allowed = ["saveStoreChange","getChatworkSettings", "saveChatworkSettings", "getChatworkHistory", "simulateMorning",
    "sendChatworkReport","getHeadquartersPreview","recalculateHeadquartersReport","getStoreAccounts",
    "saveStoreAccount","getResponseHistory","setResponseCancellation",
    "previewBusinessDateChange","saveBusinessDateChange","exportHistoryCsv"];
  const html = fs.readFileSync(path.resolve(__dirname, "../apps-script/Headquarters.html"), "utf8");
  const bridge = "<script>(" + (function (methods) {
    window.google = { script: { get run() {
      let success, failure;
      const runner = { withSuccessHandler(fn) { success = fn; return this; },
        withFailureHandler(fn) { failure = fn; return this; } };
      for (const method of methods) runner[method] = arg => fetch("/" + method, {
        method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(arg ?? null)
      }).then(r => { if (!r.ok) throw Error("通信失敗"); return r.json(); }).then(success, failure);
      return runner;
    } } };
    const simulate = document.createElement("button");
    simulate.type = "button";
    simulate.textContent = "朝の集計を模擬実行";
    simulate.addEventListener("click", () => {
      simulate.disabled = true;
      const refresh = () => { simulate.disabled = false; window.openChatwork(); };
      window.google.script.run.withSuccessHandler(refresh).withFailureHandler(refresh).simulateMorning();
    });
    document.querySelector("#chatworkPage .cw-toolbar").appendChild(simulate);
  }).toString() + ")(" + JSON.stringify(allowed) + ");</script>";
  const page = html.replace("<script>", () => bridge + "<script>");
  if (!page.includes(bridge) || page.replace(bridge, "") !== html) throw Error("HTML不一致");
  let origin;
  const server = http.createServer(async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    res.setHeader("X-Content-Type-Options", "nosniff");
    res.setHeader("X-Frame-Options", "DENY");
    if (req.headers.host !== new URL(origin).host) { res.writeHead(403); res.end(); return; }
    if (req.method === "GET" && req.url === "/") {
      res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" }); res.end(page); return;
    }
    if (req.url === "/favicon.ico") { res.writeHead(204); res.end(); return; }
    const method = req.url.slice(1);
    if (req.method !== "POST" || !allowed.includes(method) || req.headers.origin !== origin ||
        req.headers["content-type"] !== "application/json") { res.writeHead(403); res.end(); return; }
    try {
      let body = "";
      req.setEncoding("utf8");
      for await (const part of req) { body += part; if (body.length > 8192) throw Error("size"); }
      env.state.now = Date.now();
      const result = method === "simulateMorning" ? env.context.runDailyReports_() : env.context[method](JSON.parse(body));
      res.writeHead(200, { "Content-Type": "application/json" }); res.end(JSON.stringify(result));
    } catch { res.writeHead(400); res.end(); }
  });
  server.listen(0, "127.0.0.1", () => {
    origin = "http://127.0.0.1:" + server.address().port;
    console.log(origin + "/");
  });
}
if (require.main === module) serve();
module.exports = { demo, deliveryDemo, dateDemo, emptyDemo };
