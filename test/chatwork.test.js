"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { randomUUID } = require("node:crypto");
const { createFakeGoogle } = require("./helpers/fake-google");

const KEY = "salon.chatworkTestStatus";
const TOKEN = "CHATWORK_API_TOKEN", ROOM = "CHATWORK_ROOM_ID";
const source = fs.readFileSync(path.join(__dirname, "../apps-script-maintenance/Chatwork.gs"), "utf8");
const operation = fs.readFileSync(path.join(__dirname, "../apps-script/Chatwork.gs"), "utf8");
const me = { room_id: 322, account_id: 98 };
const message = { message_id: "9223372036854775807" };
function response(code, data) {
  return { getResponseCode: () => code, getContentText: () => JSON.stringify(data) };
}

function fixture(maintenance = true) {
  const env = createFakeGoogle({ maintenance });
  const { context, state, properties } = env;
  if (!maintenance) vm.runInContext(source.slice(operation.length), context);
  const secret = randomUUID();
  properties.setProperty(TOKEN, secret).setProperty(ROOM, "322").setProperty("salon.formId", "existing");
  state.now = Date.parse("2026-12-31T15:00:01Z");
  const calls = [], times = [];
  const format = context.Utilities.formatDate;
  context.Utilities.formatDate = (...args) => {
    times.push(args.slice(1));
    return format(...args);
  };
  const replies = [() => response(200, me), () => response(200, message)];
  context.UrlFetchApp.fetch = (url, options) => {
    // 呼出し履歴にはヘッダー値を残さず、正しい場所だけに入ったかを記録する。
    const { headers, ...other } = options;
    calls.push({
      url: url.replaceAll(secret, "[redacted]"), method: options.method,
      protected: headers?.["x-chatworktoken"] === secret && Object.keys(headers).length === 1 &&
        !JSON.stringify([url, other]).includes(secret),
      redirect: options.followRedirects, mute: options.muteHttpExceptions,
      payload: options.payload?.replaceAll(secret, "[redacted]"), type: options.contentType,
      lock: state.locks, status: properties.getProperty(KEY)
    });
    return replies[calls.length - 1](secret);
  };
  function run(...args) {
    let result;
    try { result = context.sendChatworkTest_(...args); }
    catch { assert.fail("送信処理の例外が外部へ伝播しました"); }
    assert.ok(!JSON.stringify([result, state.logs]).includes(secret), "認証情報の出力は禁止");
    assert.ok(!JSON.stringify([result, state.logs]).includes("PRIVATE_RESPONSE"));
    assert.ok(!/x-chatworktoken|api\.chatwork\.com|message_id|room_id/i.test(JSON.stringify(state.logs)));
    if (!args.length) assert.equal(state.logs.at(-1), result);
    return result;
  }
  return { run, calls, replies, times, state, properties, context, status: () => properties.getProperty(KEY) };
}

test("一時入口は両版から撤去し、公開する日報送信だけが非公開の送信処理に委譲する", () => {
  for (const dir of ["apps-script", "apps-script-maintenance"]) {
    const all = fs.readdirSync(dir).map(file => fs.readFileSync(path.join(dir, file), "utf8")).join("\n");
    assert.doesNotMatch(all, /runChatworkTest/);
    if (dir === "apps-script") assert.doesNotMatch(all, /sendChatworkTest_|chatworkTestStatus|連携のテスト送信です/);
    assert.equal(all.match(/^function sendChatworkReport\(/gm).length, 1);
    assert.equal(all.match(/^function salonSendChatworkMessage_\(/gm).length, 1);
    const env = createFakeGoogle({ maintenance: dir !== "apps-script" });
    assert.equal(env.context.runChatworkTest, undefined);
    assert.equal(typeof env.context.sendChatworkReport, "function");
    assert.equal(env.state.apiCalls.length, 0);
  }
});

test("保守版の固定文送信本体は非公開で、Web・トリガーから呼び出さない", () => {
  const names = Array.from(source.matchAll(/^function (\w+)\(/gm), m => m[1]);
  assert.deepEqual(names, ["salonChatworkConfig_", "salonCheckMyChat_", "salonSendChatworkMessage_", "salonChatworkRequest_", "sendChatworkTest_"]);
  for (const dir of ["apps-script", "apps-script-maintenance"]) {
    for (const name of ["Code.gs", "Headquarters.html"]) {
      assert.doesNotMatch(fs.readFileSync(path.join(__dirname, "..", dir, name), "utf8"), /sendChatworkTest_|chatworkTestStatus|CHATWORK_API_TOKEN/);
    }
  }
  assert.doesNotMatch(source, /ScriptApp|SpreadsheetApp|FormApp|getProperties\(|getOAuthToken|Logger|google\.script|newTrigger/);
  assert.equal(source.match(/sendChatworkTest_/g).length, 1);
  const f = fixture();
  assert.match(f.run({ triggerUid: "event" }), /手動実行/);
  f.context.salonChatworkRequest_();
  f.context.salonSendChatworkMessage_();
  assert.equal(f.calls.length, 0);
});

test("一時入口撤去後の新規VMで通信処理と既存ロックが残り、自動通信はない", () => {
  const { context, state } = createFakeGoogle({ maintenance: false });
  assert.equal(context.runChatworkTest, undefined);
  assert.equal(context.sendChatworkTest_, undefined);
  for (const name of ["salonSendChatworkMessage_", "salonChatworkRequest_", "salonWithLock_"]) {
    assert.equal(typeof context[name], "function");
  }
  assert.equal(state.apiCalls.length, 0);
  assert.equal(state.triggers.length, 0);
});

test("運用版の既存ロックに保守用の非公開処理だけを加えた固定文試験が成立し、初期構築・検証用処理は不要", () => {
  const f = fixture(false);
  assert.equal(f.context.setupTestEnvironment, undefined);
  assert.equal(f.context.verifySheetScenarios, undefined);
  assert.match(f.run(), /テスト送信成功/);
  assert.equal(f.status(), "sent");
  assert.equal(f.calls.length, 2);
});

test("保守専用の内部試験の実行ログは成功・再送防止・設定不備・宛先不一致・本人確認通信失敗・送信結果不明を区別", () => {
  const f = fixture(false);
  f.properties.deleteProperty(ROOM);
  f.run();
  f.properties.setProperty(ROOM, "323");
  f.run();
  f.properties.setProperty(ROOM, "322");
  f.replies[1] = secret => { throw new Error("PRIVATE_RESPONSE" + secret); };
  f.run();
  f.replies.push(() => response(200, me), () => response(200, message));
  f.run();
  f.run();
  assert.equal(f.calls.length, 4);
  assert.equal(f.state.logs.length, 5);
  [/設定不備/, /送信先不一致/, /本人確認.*通信失敗/, /テスト送信成功/, /送信済み.*再送しません/]
    .forEach((pattern, i) => assert.match(f.state.logs[i], pattern));
  const uncertain = fixture(false);
  uncertain.replies[1] = secret => { throw new Error("PRIVATE_RESPONSE" + secret); };
  uncertain.run();
  uncertain.run();
  assert.match(uncertain.state.logs[0], /送信結果不明.*再送しません/);
  assert.match(uncertain.state.logs[1], /前回の送信結果不明.*再送せず/);
  assert.equal(uncertain.calls.length, 2);
});

test("生成済み保守版から本人照合後にJSTの固定文だけを1回送信し、成功後の再実行を遮断", () => {
  const f = fixture();
  assert.match(f.run(), /テスト送信成功/);
  assert.equal(f.status(), "sent");
  assert.match(f.run(), /送信済み/);
  assert.equal(f.calls.length, 2);
  const [get, post] = f.calls;
  assert.equal(get.url, "https://api.chatwork.com/v2/me");
  assert.equal(get.method, "get");
  assert.equal(get.payload, undefined);
  assert.equal(get.status, null);
  assert.equal(post.url, "https://api.chatwork.com/v2/rooms/322/messages");
  assert.equal(post.method, "post");
  assert.equal(post.type, "application/x-www-form-urlencoded");
  assert.equal(post.status, "pending");
  assert.deepEqual([...new URLSearchParams(post.payload)], [["body",
    "【サロン日報システム】\nChatwork連携のテスト送信です。\nGoogle Apps Scriptから送信しています。\n送信日時：2027-01-01 00:00:01"]]);
  assert.deepEqual(f.times, [["Asia/Tokyo", "yyyy-MM-dd HH:mm:ss"]]);
  for (const req of f.calls) {
    assert.equal(req.lock, 1);
    assert.equal(req.protected, true);
    assert.equal(req.redirect, false);
    assert.equal(req.mute, true);
  }
  assert.equal(f.state.locks, 0);
  assert.equal(f.state.triggers.length + f.state.spreadsheets.size + f.state.forms.size, 0);
  assert.equal(f.properties.getProperty("salon.formId"), "existing");
  assert.deepEqual([...f.state.properties.keys()], [TOKEN, ROOM, "salon.formId", KEY]);
});

test("トークン未設定・改行混入、ルームID未設定・不正時は本人照合も行わない", () => {
  for (const [key, values, cause] of [
    [TOKEN, [null, "", "  ", "a\r\nb"], /トークン/],
    [ROOM, [null, "", " ", "0", "0322", "-1", "1.2", "322/foo", "322?x", "322\n", "9007199254740992"], /ルームID/]
  ]) {
    for (const value of values) {
      const f = fixture();
      if (value === null) f.properties.deleteProperty(key);
      else f.properties.setProperty(key, value);
      assert.match(f.run(), cause);
      assert.equal(f.calls.length, 0);
      assert.equal(f.status(), null);
    }
  }
});

test("本人のroom_idが一致しない・取得できないときはaccount_id等で代用しない", () => {
  for (const data of [null, {}, { account_id: 322 }, { room_id: "322" }, { room_id: 323, account_id: 322 }]) {
    const f = fixture();
    f.replies[0] = () => response(200, data);
    assert.match(f.run(), data?.room_id === 323 ? /一致しません/ : /確認できません/);
    assert.equal(f.calls.length, 1);
    assert.equal(f.status(), null);
  }
});

for (const [code, cause] of [[400, "リクエスト不正"], [401, "認証失敗"], [403, "権限不足"], [429, "送信制限"]]) {
  test("本人照合・送信時のHTTP " + code + "を区別し、応答を漏らさず自動再送しない", () => {
    for (const index of [0, 1]) {
      const f = fixture();
      f.replies[index] = secret => response(code, { ...me, ...message, errors: [secret, "PRIVATE_RESPONSE"] });
      const result = f.run();
      assert.ok(result.includes(cause) && result.includes(String(code)));
      assert.equal(f.calls.length, index + 1);
      assert.equal(f.status(), null);
      assert.equal(f.state.locks, 0);
    }
  });
}

test("本人照合の通信失敗・リダイレクト・不正応答では送信せず、例外内容も非出力", () => {
  for (const reply of [
    secret => { throw new Error(secret); }, () => response(302, me), () => response(503, me),
    secret => ({ getResponseCode: () => 200, getContentText: () => "PRIVATE_RESPONSE" + secret })
  ]) {
    const f = fixture();
    f.replies[0] = reply;
    assert.match(f.run(), /通信失敗/);
    assert.equal(f.calls.length, 1);
    assert.equal(f.status(), null);
  }
});

test("POSTの中断・想定外HTTP・応答破損・ID異常は結果不明のまま再実行を遮断", () => {
  for (const reply of [
    secret => { throw new Error(secret); }, () => response(201, message), () => response(307, message),
    () => response(500, message), secret => ({ getResponseCode: () => 200, getContentText: () => secret }),
    ...[null, {}, ...[0, 123, null, "", "0", "id", []].map(message_id => ({ message_id }))].map(data => () => response(200, data))
  ]) {
    const f = fixture();
    f.replies[1] = reply;
    assert.match(f.run(), /送信結果不明/);
    assert.equal(f.status(), "pending");
    assert.match(f.run(), /再送せず/);
    assert.equal(f.calls.length, 2);
    assert.equal(f.state.locks, 0);
  }
});

test("同時実行は既存ロックで停止し、後続の実行も保存済み状態を参照する", () => {
  const f = fixture();
  let nested;
  f.replies[0] = () => { nested = f.run(); return response(200, me); };
  assert.match(f.run(), /送信成功/);
  assert.match(nested, /ロック/);
  assert.equal(f.calls.length, 2);
  assert.equal(f.state.locks, 0);
  for (const flag of ["sent", "pending", "unknown", ""]) {
    const later = fixture();
    later.properties.setProperty(KEY, flag);
    assert.match(later.run(), /再送/);
    assert.equal(later.calls.length, 0);
  }
});

test("状態保存に失敗した場合、POST前なら中止、成功直後ならpendingを残して再送を阻止", () => {
  for (const flag of ["pending", "sent"]) {
    const f = fixture();
    const set = f.properties.setProperty;
    f.properties.setProperty = (key, value) => {
      if (value === flag) throw new Error(f.properties.getProperty(TOKEN));
      return set(key, value);
    };
    if (flag === "pending") {
      assert.match(f.run(), /状態の管理に失敗/);
      assert.equal(f.calls.length, 1);
    } else {
      assert.match(f.run(), /送信成功.*記録に失敗/);
      assert.equal(f.status(), "pending");
      assert.match(f.run(), /再送せず/);
      assert.equal(f.calls.length, 2);
    }
    assert.equal(f.state.locks, 0);
  }
});
