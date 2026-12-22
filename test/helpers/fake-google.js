"use strict";

// Google APIのローカル模擬。Google実環境で動作した証拠には使わない。
const vm = require("node:vm");
const fs = require("node:fs");
const path = require("node:path");
const { randomUUID } = require("node:crypto");
const { createHash } = require("node:crypto");

function createFakeGoogle({ maintenance = true, persisted, source } = {}) {
  const directory = maintenance ? "apps-script-maintenance" : "apps-script";
  const state = { properties: new Map(), spreadsheets: new Map(), forms: new Map(), logs: [],
    nextSheet: 1, nextItem: 1, destinations: 0, locks: 0, failValidationOnce: false,
    failDestinationOnce: false, scriptTimeZone: "Asia/Tokyo", prepared: null, triggers: [], apiCalls: [],
    now: Date.parse("2026-12-10T19:00:00+09:00"), emailReads: 0, writes: [] };
  class ClockDate extends Date {
    constructor(...args) { super(...(args.length ? args : [state.now])); }
    static now() { return state.now; }
  }

  function coordinates(reference) {
    const match = reference.match(/^([A-Z]+)(\d+)$/);
    if (!match) throw new Error("Unsupported A1: " + reference);
    let column = 0;
    for (const letter of match[1]) column = column * 26 + letter.charCodeAt(0) - 64;
    return [Number(match[2]), column];
  }
  class Range {
    constructor(sheet, row, column, height = 1, width = 1) { Object.assign(this, { sheet, row, column, height, width }); }
    getValue() { return this.sheet.cells.get(`${this.row},${this.column}`) ?? ""; }
    setValue(value) { this.sheet.formulas.delete(`${this.row},${this.column}`); this.sheet.cells.set(`${this.row},${this.column}`, value); state.writes.push({ sheetId: this.sheet.id, row: this.row, column: this.column, value }); return this; }
    getFormula() { return this.sheet.formulas.get(`${this.row},${this.column}`) || ""; }
    getFormulas() { return Array.from({ length: this.height }, (_, r) => Array.from({ length: this.width }, (_, c) => this.sheet.formulas.get(`${this.row + r},${this.column + c}`) || "")); }
    setFormula(value) { this.sheet.formulas.set(`${this.row},${this.column}`, value); return this; }
    getSheet() { return this.sheet; } getRow() { return this.row; } getColumn() { return this.column; }
    getNumRows() { return this.height; } getNumColumns() { return this.width; }
    getLastRow() { return this.row + this.height - 1; } getLastColumn() { return this.column + this.width - 1; }
    getDataValidation() { return this.sheet.validations.get(`${this.row},${this.column}`) || null; }
    setDataValidation(value) { this.sheet.validations.set(`${this.row},${this.column}`, value); return this; }
    insertCheckboxes() { return this.setDataValidation({ getCriteriaType: () => "CHECKBOX", getCriteriaValues: () => [true, false] }).setValue(false); }
    isChecked() { return this.getDataValidation() && typeof this.getValue() === "boolean" ? this.getValue() : null; }
    isPartOfMerge() { return this.sheet.merges.some(([r, c, h, w]) => this.row <= r + h - 1 && this.getLastRow() >= r && this.column <= c + w - 1 && this.getLastColumn() >= c); }
    getValues() { return Array.from({ length: this.height }, (_, row) => Array.from({ length: this.width }, (_, column) => this.sheet.cells.get(`${this.row + row},${this.column + column}`) ?? "")); }
    setValues(values) {
      if (values.length !== this.height || values.some((row) => row.length !== this.width)) throw new Error("Range shape mismatch");
      values.forEach((row, r) => row.forEach((value, c) => {
        const key = `${this.row + r},${this.column + c}`;
        this.sheet.formulas.delete(key);
        if (typeof value === "string" && value.startsWith("=")) this.sheet.formulas.set(key, value);
        this.sheet.cells.set(key, typeof value === "string" && value.startsWith("'=") ? value.slice(1) : value);
      }));
      return this;
    }
    setNumberFormat() { return this; } setBackground() { return this; } setFontSize() { return this; }
    merge() { this.sheet.merges.push([this.row, this.column, this.height, this.width]); return this; } setWrap() { return this; } setVerticalAlignment() { return this; }
  }
  class Sheet {
    constructor(name, parent) { this.name = name; this.parent = parent; this.id = state.nextSheet++; this.cells = new Map(); this.formulas = new Map(); this.validations = new Map(); this.merges = []; this.formUrl = null; }
    getParent() { return this.parent; }
    getName() { return this.name; } setName(name) { this.name = name; return this; }
    getSheetId() { return this.id; } getFormUrl() { return this.formUrl; }
    getMaxRows() { return this.capacity || 1000; }
    insertRowsAfter(row,n) {this.capacity=this.getMaxRows()+n;return this;}
    getLastRow() { return Math.max(0, ...[...this.cells.entries()].filter(([, v]) => v !== "" && v != null).map(([key]) => Number(key.split(",")[0]))); }
    getDataRange() {
      if (state.beforeSheetRead) state.beforeSheetRead(this);
      const row = Math.max(1, this.getLastRow());
      const column = Math.max(1, ...[...this.cells.keys()].map((key) => Number(key.split(",")[1])));
      return new Range(this, 1, 1, row, column);
    }
    getRange(row, column, height = 1, width = 1) {
      if (typeof row === "number") return new Range(this, row, column, height, width);
      const [first, last] = row.split(":");
      const [r, c] = coordinates(first);
      const [endR, endC] = coordinates(last || first);
      return new Range(this, r, c, endR - r + 1, endC - c + 1);
    }
    setColumnWidth() { return this; } setFrozenRows() { return this; }
  }
  class Spreadsheet {
    constructor(id) { this.id = id; this.sheets = [new Sheet("シート1", this)]; this.zone = "Etc/GMT"; }
    getId() { return this.id; } getUrl() { return `https://docs.google.com/spreadsheets/d/${this.id}/edit`; }
    getSheets() { return this.sheets.slice(); }
    getSheetByName(name) { return this.sheets.find((sheet) => sheet.name === name) || null; }
    insertSheet(name) { if (this.getSheetByName(name)) throw new Error("Duplicate sheet"); const sheet = new Sheet(name, this); this.sheets.push(sheet); return sheet; }
    setSpreadsheetTimeZone(zone) { this.zone = zone; return null; }
    getSpreadsheetTimeZone() { return this.zone; }
    setSpreadsheetLocale(locale) { this.locale = locale; return null; }
  }
  class Item {
    constructor(kind) { this.kind = kind; this.id = state.nextItem++; this.title = ""; }
    getId() { return this.id; } getType() { return this.kind; } getTitle() { return this.title; }
    setTitle(title) { this.title = title; return this; } setRequired(value) { this.required = value; return this; }
    setChoiceValues(values) { this.choices = values.slice(); return this; }
    setIncludesYear(value) { this.year = value; return this; } setHelpText(value) { this.help = value; return this; }
    setValidation(value) {
      if (state.failValidationOnce) { state.failValidationOnce = false; throw new Error("Simulated validation failure"); }
      this.validation = value; return this;
    }
    createResponse(value) { return { item: this, value }; }
  }
  // 実APIと同様、add...Itemの専用型と、getItemById/getItemsの汎用Itemを区別する。
  class GenericItem {
    constructor(item) { this.item = item; }
    getId() { return this.item.getId(); } getType() { return this.item.getType(); }
    getTitle() { return this.item.getTitle(); }
    cast(kind) { if (this.item.kind !== kind) throw new Error("Wrong type"); return this.item; }
    asListItem() { return this.cast("LIST"); } asDateItem() { return this.cast("DATE"); }
    asTextItem() { return this.cast("TEXT"); } asParagraphTextItem() { return this.cast("PARAGRAPH_TEXT"); }
  }
  class Form {
    constructor(id) { this.id = id; this.items = []; this.destination = null; this.emailCollectionType = "DO_NOT_COLLECT"; this.published = false; this.accepting = false; }
    getId() { return this.id; } getItems() { return this.items.map((item) => new GenericItem(item)); }
    getItemById(id) { const item = this.items.find((candidate) => candidate.id === id); return item ? new GenericItem(item) : null; }
    add(kind) { const item = new Item(kind); this.items.push(item); return item; }
    addListItem() { return this.add("LIST"); } addDateItem() { return this.add("DATE"); }
    addTextItem() { return this.add("TEXT"); } addParagraphTextItem() { return this.add("PARAGRAPH_TEXT"); }
    getDestinationId() {
      if (state.destinationReadError) throw new Error(state.destinationReadError);
      if (!this.destination) throw new Error("The form has no response destination.");
      return this.destination;
    }
    setDestination(type, id) {
      if (type !== "SPREADSHEET") throw new Error("Wrong destination type");
      state.destinations++;
      this.destination = id;
      const sheet = state.spreadsheets.get(id).insertSheet("フォームの回答 " + state.destinations);
      sheet.formUrl = this.getPublishedUrl();
      const headers = ["タイムスタンプ", ...(this.emailCollectionType === "DO_NOT_COLLECT" ? [] : ["メールアドレス"]), ...this.items.map((item) => item.title)];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      if (state.failDestinationOnce) { state.failDestinationOnce = false; throw new Error("Simulated destination failure"); }
      return this;
    }
    getPublishedUrl() { return `https://docs.google.com/forms/d/${this.id}/viewform`; }
    getEditUrl() { return `https://docs.google.com/forms/d/${this.id}/edit`; }
    setDescription() { return this; }
    setCollectEmail() { throw new Error("メール収集方式をコードから上書きしてはいけません"); }
    collectsEmail() {
      state.emailReads++;
      if (state.emailReadError || state.emailReadErrorAt === state.emailReads) throw new Error("メール収集状態の読取失敗");
      return this.emailCollectionType !== "DO_NOT_COLLECT";
    }
    setLimitOneResponsePerUser(value) { this.oneResponse = value; return this; }
    setAllowResponseEdits(value) { this.allowEdits = value; return this; }
    setPublishingSummary(value) { this.summary = value; return this; }
    setShowLinkToRespondAgain() { return this; } setShuffleQuestions() { return this; }
    supportsAdvancedResponderPermissions() { return true; }
    setPublished(value) { this.published = value; return this; }
    setAcceptingResponses(value) { this.accepting = value; return this; }
    createResponse() {
      const answers = [];
      return {
        withItemResponse(answer) { answers.push(answer); return this; },
        toPrefilledUrl: () => { state.prepared = { form: this, answers }; return this.getPublishedUrl() + "?prefilled=true"; }
      };
    }
  }
  const properties = {
    getProperty: (key) => state.properties.get(key) ?? null,
    setProperty: (key, value) => { state.properties.set(key, String(value)); return properties; },
    setProperties: (values) => { Object.entries(values).forEach(([key, value]) => state.properties.set(key, String(value))); return properties; },
    deleteProperty: (key) => { state.properties.delete(key); return properties; }
  };
  const globals = {
    HtmlService: { createHtmlOutputFromFile(name) {
      return { content: fs.readFileSync(path.join(__dirname, "../..", directory, name + ".html"), "utf8"),
        setTitle(value) { this.title = value; return this; }, addMetaTag(name, value) { this.meta = { name, value }; return this; } };
    } },
    Date: ClockDate,
    console: { log: (...args) => state.logs.push(args.join(" ")) },
    Session: { getScriptTimeZone: () => state.scriptTimeZone,
      getActiveUser() { throw new Error("実行者を回答者として使ってはいけません"); },
      getEffectiveUser() { throw new Error("実行者を回答者として使ってはいけません"); } },
    // 対象範囲の値だけを一括反映。全リクエストの検査後まで書き込みは行わない。
    Sheets: { Spreadsheets: { batchUpdate({requests},book) {
      if(state.locks!==1) throw Error("ロックが必要です。");
      const ss=state.spreadsheets.get(book), changes=[];
      for(const {updateCells:{range:r,fields,rows}} of requests) {
        const sheet=ss.sheets.find(s=>s.id===r.sheetId);
        if(!sheet || fields!=="userEnteredValue" || r.endRowIndex>sheet.getMaxRows()) throw Error("範囲が不正です。");
        for(let row=r.startRowIndex;row<r.endRowIndex;row++){
          for(let col=r.startColumnIndex;col<r.endColumnIndex;col++){
            const value=rows[row-r.startRowIndex]?.values[col-r.startColumnIndex]?.userEnteredValue.stringValue;
            const key=(row+1)+","+(col+1);
            if(sheet.formulas.has(key)) throw Error("数式の上書き");
            changes.push({sheet,key,value});
          }
        }
      }
      if(state.beforeBatch) state.beforeBatch(requests);
      changes.forEach(({sheet,key,value})=>{
        if(value===undefined) sheet.cells.delete(key);
        else sheet.cells.set(key,value);
        // B列はSheets上ではA列の空欄に連動して表示が消える。
        if(sheet.name==="店舗アカウント" && key.endsWith(",1") && value===undefined) sheet.cells.delete(key.slice(0,-1)+"2");
      });
      if(state.afterBatch) state.afterBatch(requests);
      return {replies:requests.map(()=>({}))};
    } } },
    ScriptApp: {
      EventType: { CLOCK: "CLOCK", ON_EDIT: "ON_EDIT", ON_FORM_SUBMIT: "ON_FORM_SUBMIT" },
      TriggerSource: { CLOCK: "CLOCK", SPREADSHEETS: "SPREADSHEETS", FORMS: "FORMS" },
      getOAuthToken() { throw new Error("標準機能方式でOAuthトークンを取得してはいけません"); },
      getProjectTriggers: () => state.triggers.slice(),
      newTrigger(handler) {
        let source, sourceType, eventType;
        const schedule = {};
        return { forForm(value) { source = value; sourceType = "FORMS"; return this; },
          forSpreadsheet(value) { source = value; sourceType = "SPREADSHEETS"; return this; },
          onFormSubmit() { eventType = "ON_FORM_SUBMIT"; return this; }, onEdit() { eventType = "ON_EDIT"; return this; },
          timeBased() { sourceType = "CLOCK"; eventType = "CLOCK"; return this; },
          atHour(value) { schedule.hour = value; return this; }, everyDays(value) { schedule.days = value; return this; },
          inTimezone(value) { schedule.timeZone = value; return this; }, create() {
          const trigger = { getHandlerFunction: () => handler, getTriggerSourceId: () => source ? source.getId() : null,
            getEventType: () => eventType, getTriggerSource: () => sourceType, schedule };
          state.triggers.push(trigger); return trigger;
        } };
      }
    },
    UrlFetchApp: { fetch() { state.apiCalls.push("禁止されたHTTP呼出し"); throw new Error("REST APIを呼び出してはいけません"); } },
    PropertiesService: { getScriptProperties: () => properties },
    LockService: { getScriptLock: () => ({ waitLock: () => { if (state.locks) throw new Error("Nested lock"); state.locks++; }, releaseLock: () => state.locks-- }) },
    Utilities: { sleep() {}, getUuid: randomUUID, formatDate: (date) => new Date(date.getTime() + 9 * 3600000).toISOString().slice(0, 19).replace("T", " "),
      DigestAlgorithm: { SHA_256: "SHA_256" }, Charset: { UTF_8: "UTF_8" },
      computeDigest(algorithm, value, charset) {
        if (algorithm !== "SHA_256" || charset !== "UTF_8") throw Error("Unsupported digest");
        return [...createHash("sha256").update(value, "utf8").digest()];
      } },
    SpreadsheetApp: {
      DataValidationCriteria: { CHECKBOX: "CHECKBOX" },
      flush() {},
      create: () => { const ss = new Spreadsheet("spreadsheet-" + (state.spreadsheets.size + 1)); state.spreadsheets.set(ss.id, ss); return ss; },
      openById: (id) => { const ss = state.spreadsheets.get(id); if (!ss) throw new Error("Spreadsheet unavailable"); return ss; }
    },
    FormApp: {
      ItemType: { LIST: "LIST", DATE: "DATE", TEXT: "TEXT", PARAGRAPH_TEXT: "PARAGRAPH_TEXT" },
      DestinationType: { SPREADSHEET: "SPREADSHEET" },
      create: () => { const form = new Form("form-" + (state.forms.size + 1)); state.forms.set(form.id, form); return form; },
      openById: (id) => { const form = state.forms.get(id); if (!form) throw new Error("Form unavailable"); return form; },
      openByUrl: (url) => { const form = [...state.forms.values()].find((candidate) => [candidate.getPublishedUrl(), candidate.getEditUrl()].includes(url)); if (!form) throw new Error("Form URL unavailable"); return form; },
      createTextValidation: () => {
        const builder = { requireTextMatchesPattern(pattern) { this.pattern = pattern; return this; }, setHelpText(text) { this.help = text; return this; }, build() { return { pattern: this.pattern, help: this.help }; } };
        return builder;
      }
    }
  };
  // 引継ぎはデータのみ。古いVM・関数・APIオブジェクトは渡さず、新しい模擬APIで復元する。
  if (persisted) {
    const data = structuredClone(persisted);
    state.properties = new Map(data.properties);
    for (const value of data.spreadsheets) {
      const ss = new Spreadsheet(value.id);
      Object.assign(ss, { zone: value.zone, locale: value.locale });
      ss.sheets = value.sheets.map((value) => {
        const sheet = new Sheet(value.name, ss);
        Object.assign(sheet, { id: value.id, cells: new Map(value.cells), formulas: new Map(value.formulas),
          merges: value.merges, formUrl: value.formUrl });
        sheet.validations = new Map(value.validations.map(([key, rule]) => [key, {
          getCriteriaType: () => rule.type, getCriteriaValues: () => rule.values
        }]));
        return sheet;
      });
      state.spreadsheets.set(ss.id, ss);
    }
    for (const value of data.forms) {
      const form = Object.assign(new Form(value.id), value);
      form.items = value.items.map((value) => Object.assign(new Item(value.kind), value));
      state.forms.set(form.id, form);
    }
    state.triggers = data.triggers.map((value) => ({
      getHandlerFunction: () => value.handler, getTriggerSourceId: () => value.sourceId,
      getEventType: () => value.eventType, getTriggerSource: () => value.source, schedule: value.schedule
    }));
    state.nextSheet = Math.max(0, ...data.spreadsheets.flatMap(ss => ss.sheets.map(sheet => sheet.id))) + 1;
    state.nextItem = Math.max(0, ...data.forms.flatMap(form => form.items.map(item => item.id))) + 1;
    state.destinations = data.forms.filter(form => form.destination).length;
  }
  const context = vm.createContext(globals);
  if (source === undefined) vm.runInContext(fs.readFileSync(path.join(__dirname, "../..", directory, "Chatwork.gs"), "utf8"), context, { filename: directory + "/Chatwork.gs" });
  vm.runInContext(source === undefined ? fs.readFileSync(path.join(__dirname, "../..", directory, "Code.gs"), "utf8") : source, context, { filename: directory + "/Code.gs" });
  function exportPersistentState() {
    return structuredClone({
      properties: [...state.properties],
      spreadsheets: [...state.spreadsheets.values()].map(ss => ({ id: ss.id, zone: ss.zone, locale: ss.locale,
        sheets: ss.sheets.map(sheet => ({ id: sheet.id, name: sheet.name, cells: [...sheet.cells],
          formulas: [...sheet.formulas], merges: sheet.merges, formUrl: sheet.formUrl,
          validations: [...sheet.validations].map(([key, rule]) => [key, { type: rule.getCriteriaType(), values: rule.getCriteriaValues() }]) })) })),
      forms: [...state.forms.values()].map(form => ({ ...form, items: form.items.map(item => ({ ...item })) })),
      triggers: state.triggers.map(trigger => ({ handler: trigger.getHandlerFunction(), sourceId: trigger.getTriggerSourceId(),
        eventType: trigger.getEventType(), source: trigger.getTriggerSource(), schedule: trigger.schedule }))
    });
  }
  function responseSheet() {
    const ss = state.spreadsheets.get(state.properties.get("salon.spreadsheetId"));
    return ss.sheets.find((sheet) => String(sheet.id) === state.properties.get("salon.responseSheetId"));
  }
  function managedSheet(property) {
    const ss = state.spreadsheets.get(state.properties.get("salon.spreadsheetId"));
    return ss.sheets.find((sheet) => String(sheet.id) === state.properties.get(property));
  }
  function makeEvent(fields, email, submittedAt = new Date(state.now + 1000), id = randomUUID()) {
    const form = state.forms.get(state.properties.get("salon.formId"));
    const ids = JSON.parse(state.properties.get("salon.itemIds"));
    return { source: form, response: {
      getId: () => id, getTimestamp: () => submittedAt, getRespondentEmail: () => email,
      getItemResponses: () => Object.keys(fields).filter((key) => ids[key] !== undefined).map((key) => ({
        getItem: () => form.getItemById(ids[key]), getResponse: () => fields[key]
      }))
    } };
  }
  function submitForm(fields, email, submittedAt = new Date(state.now + 1000), id = randomUUID()) {
    const sheet = responseSheet();
    const values = [submittedAt, email, ...context.SalonAccounts.FORM_FIELDS.map((field) => fields[field.key] ?? "")];
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, values.length).setValues([values]);
    const event = makeEvent(fields, email, submittedAt, id);
    context.onSalonFormSubmit_(event);
    return event;
  }
  function submitPrepared(email = "staff@example.test") {
    const { answers } = state.prepared;
    const ids = JSON.parse(state.properties.get("salon.itemIds"));
    const fields = {};
    for (const answer of answers) {
      const key = Object.keys(ids).find((name) => ids[name] === answer.item.getId());
      fields[key] = answer.value;
    }
    return submitForm(fields, email);
  }
  // 画面で管理者が「確認済み」を選ぶ操作の模擬。業務コードからは呼ばない。
  function chooseVerifiedEmail() {
    const form = state.forms.get(state.properties.get("salon.formId"));
    form.emailCollectionType = "VERIFIED";
  }
  function setupReady(sample = true) {
    context.setupTestEnvironment();
    if (sample) context.installSampleStores();
    chooseVerifiedEmail();
    return context.confirmEmailCollectionSetup();
  }
  return { context, state, properties, responseSheet, submitPrepared, submitForm, makeEvent,
    chooseVerifiedEmail, setupReady, exportPersistentState,
    accountsSheet: () => managedSheet("salon.accountsSheetId"), savedSheet: () => managedSheet("salon.savedSheetId") };
}

module.exports = { createFakeGoogle };
