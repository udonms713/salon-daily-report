"use strict";
const assert = require("node:assert/strict");
const { randomUUID } = require("node:crypto");
const { createFakeGoogle } = require("./fake-google");
const { createSheetScenario } = require("../../samples/sheet-scenarios");

function setup(number = 4) {
  const e = createFakeGoogle();
  e.setupReady();
  e.context.setupDailyReports();
  const rows = createSheetScenario(number);
  e.responseSheet().getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  e.properties.setProperty("salon.chatworkTestStatus", "sent");
  return e.exportPersistentState();
}
function fixture(data = setup()) {
  const e = createFakeGoogle({ maintenance: false, persisted: data });
  const c = e.context, props = e.properties, secret = randomUUID();
  e.state.now = Date.parse("2026-12-11T08:40:00+09:00");
  props.setProperty("CHATWORK_API_TOKEN", secret).setProperty("CHATWORK_ROOM_ID", "322");
  const { ss, preview } = c.salonDailyTarget_();
  const ledger = () => ss.getSheetByName("Chatwork送信履歴");
  const rows = () => ledger()?.getDataRange().getValues().slice(1) || [];
  const read = () => c.getHeadquartersPreview();
  const recalc = (businessDate = "2026-12-10") => c.recalculateHeadquartersReport({ snapshot: read().snapshot, businessDate });
  const request = (p = read()) => ({ businessDate: p.businessDate, snapshot: p.snapshot, confirmation: p.chatwork?.confirmation });
  const sent = [], calls = [];
  const mock = {};
  const send = (req = request()) => {
    const r = c.sendChatworkReport(req);
    const output = JSON.stringify([r, read(), rows(), e.state.logs]);
    assert.ok(!output.includes(secret) && !/PRIVATE_RESPONSE|x-chatworktoken/i.test(output));
    assert.equal(props.getProperty("salon.chatworkTestStatus"), "sent");
    return r;
  };
  c.UrlFetchApp.fetch = (url, options) => {
    const post = options.method === "post";
    calls.push({ locked: e.state.locks === 1, pending: rows().at(-1)?.[8],
      secure: options.headers["x-chatworktoken"] === secret && !url.includes(secret) &&
        !options.payload?.includes(secret) && options.followRedirects === false &&
        url === "https://api.chatwork.com/v2" + (post ? "/rooms/322/messages" : "/me") });
    if (post) sent.push(new URLSearchParams(options.payload).get("body"));
    const reply = post ? mock.post : mock.me;
    const value = reply ? reply(secret) : post ? { message_id: "9223372036854775810" } : { room_id: 322 };
    return { getResponseCode: () => value.code || 200, getContentText: () => JSON.stringify(value) };
  };
  return { e, c, props, ss, preview, ledger, rows, read, recalc, request, send, sent, calls, mock };
}

module.exports = { fixture, setup };
