"use strict";
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const html = () => fs.readFileSync(path.join(__dirname, "../../apps-script/Headquarters.html"), "utf8");

function browser(options = {}) {
  const elements = new Map(), timers = new Map(), requests = [], copied = [], children = [];
  const documentListeners = new Map(), windowListeners = new Map(), timerDelays = new Map(), registrations = new Map();
  let nextTimer = 0;
  class Element {
    constructor(id) { this.children = []; this.id = id; this.textContent = ""; this.disabled = id === "copyButton"; this.hidden = false; this.style = {}; this.attributes = {}; this.listeners = new Map(); this.value = ""; }
    appendChild(node) { this.children.push(node); return node; }
    replaceChildren() { this.children = []; }
    showModal() { this.open = true; }
    close() { this.open = false; }
    set innerHTML(value) { throw Error("入力文字列をHTMLとして表示してはいけない"); }
    setAttribute(key, value) { this.attributes[key] = value; }
    addEventListener(event, callback) { const key = this.id + ":" + event; registrations.set(key, (registrations.get(key) || 0) + 1); this.listeners.set(event, callback); }
    focus() {} select() {}
    remove() { children.splice(children.indexOf(this), 1); }
  }
  for (const match of html().matchAll(/\bid="([^"]+)"/g)) elements.set(match[1], new Element(match[1]));
  const document = {
    documentElement: { clientWidth: 1024, clientHeight: 768 },
    getElementById(id) { if (!elements.has(id)) throw Error("Missing HTML element: " + id); return elements.get(id); },
    createElement: tag => {
      const node = new Element("temporary");
      if (tag === "a" && options.csv) node.click = () => options.csv.download(node.download, node.href);
      return node;
    }, body: { appendChild: e => children.push(e) },
    addEventListener: (event, fn) => documentListeners.set(event, fn),
    removeEventListener: event => documentListeners.delete(event),
    execCommand(command) {
      assert.equal(command, "copy");
      if (options.execFails) return false;
      const handler = documentListeners.get("copy"); assert.ok(handler);
      handler({ clipboardData: { setData(type, value) { assert.equal(type, "text/plain"); copied.push(value); } }, preventDefault() {} });
      return true;
    }
  };
  const navigator = options.noClipboard ? {} : { clipboard: { writeText: options.writeText || (text => { copied.push(text); return Promise.resolve(); }) } };
  const storage = options.storage || new Map();
  const globals = { document, navigator, location: { pathname: "/test" },
    sessionStorage: { getItem: k => storage.get(k) ?? null, setItem: (k, v) => storage.set(k, v), removeItem: k => storage.delete(k) },
    window: { addEventListener: (event, fn) => windowListeners.set(event, fn) },
    setTimeout(fn, delay) { timers.set(++nextTimer, fn); timerDelays.set(nextTimer, delay); return nextTimer; }, clearTimeout(id) { timers.delete(id); timerDelays.delete(id); } };
  if (options.csv) {
    globals.Blob = Blob;
    globals.URL = options.csv.url;
    globals.Date = class extends Date { static now() { return options.csv.now; } };
  }
  if (!options.noGoogle) globals.google = { script: { get run() {
    const call = {};
    return { withSuccessHandler(fn) { call.success = fn; return this; }, withFailureHandler(fn) { call.failure = fn; return this; },
      exportHistoryCsv(request) { call.kind = "csv"; call.request = structuredClone(request); requests.push(call); },
      getResponseHistory(request) { call.kind = "history"; call.request = structuredClone(request); requests.push(call); },
      previewBusinessDateChange(request) { call.kind = "datePlan"; call.request = structuredClone(request); requests.push(call); },
      saveBusinessDateChange(request) { call.kind = "dateSave"; call.request = structuredClone(request); requests.push(call); },
      setResponseCancellation(request) { call.kind = "cancel"; call.request = structuredClone(request); requests.push(call); },
      getStoreAccounts() { call.kind = "list"; requests.push(call); },
      saveStoreChange(request) { call.kind = "master"; call.request = structuredClone(request); requests.push(call); },
      saveStoreAccount(request) { call.kind = "save"; call.request = structuredClone(request); requests.push(call); },
      getChatworkSettings() { call.kind = "settings"; requests.push(call); },
      saveChatworkSettings(request) { call.kind = "settingsSave"; call.request = structuredClone(request); requests.push(call); },
      getChatworkHistory(request) { call.kind = "ledger"; call.request = structuredClone(request); requests.push(call); },
      sendChatworkReport(request) { call.kind = "send"; call.request = structuredClone(request); requests.push(call); },
      getHeadquartersPreview() { call.kind = "read"; requests.push(call); },
      recalculateHeadquartersReport(request) { call.kind = "recalculate"; call.request = request; requests.push(call); } };
  } } };
  const context = vm.createContext(globals);
  for (const match of html().matchAll(/<script>\n([\s\S]*?)<\/script>/g)) {
    vm.runInContext(match[1], context, { filename: "Headquarters.html" });
  }
  return { elements, requests, copied, children, timers, registrations, windowListeners,
    pageshow: persisted => windowListeners.get("pageshow")({ persisted }),
    click: id => elements.get(id).listeners.get("click")(),
    changeDate(value) { elements.get("businessDateInput").value = value; elements.get("businessDateInput").listeners.get("change")(); },
    timeout(delay) { const entry = [...timers].find(([id]) => delay === undefined || timerDelays.get(id) === delay); assert.ok(entry); timers.delete(entry[0]); timerDelays.delete(entry[0]); entry[1](); } };
}

module.exports = { browser };
