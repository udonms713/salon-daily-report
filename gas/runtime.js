/* Google専用の入出力。店舗マスターと集計処理はビルド時に共通ソースから取り込む。 */
var SALON_KEYS_ = {
  form: "salon.formId", spreadsheet: "salon.spreadsheetId",
  responseSheet: "salon.responseSheetId", previewSheet: "salon.previewSheetId",
  items: "salon.itemIds", smoke: "salon.smoke",
  accounts: "salon.accountsSheetId", saved: "salon.savedSheetId",
  legacyForm: "salon.legacyFormId", legacyResponse: "salon.legacyResponseSheetId",
  emailApproval: "salon.emailApproval", previewVersion: "salon.previewVersion",
  sendSheet: "salon.chatworkHistorySheetId",
  accountsVersion: "salon.accountsVersion", history: "salon.historySheetId", dates: "salon.dateCorrectionSheetId"
};
var SALON_PREVIEW_NAME_ = "本部報告プレビュー";
// 日次トリガーの実行時間（日本時間のこの時刻から1時間の間）。
var SALON_DAILY_HOUR_ = 8;

function salonWithLock_(action) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  storeCache_=null;
  try { return action(); } finally { storeCache_=null; lock.releaseLock(); }
}


function salonSheetById_(ss, id) {
  var found = ss.getSheets().filter(function (sheet) { return String(sheet.getSheetId()) === String(id); });
  if (found.length !== 1) throw new Error("保存済みのシートが見つかりません。ID：" + id);
  return found[0];
}


function salonRequireJapan_(ss) {
  if (ss.getSpreadsheetTimeZone() !== SalonSheetAdapter.TIME_ZONE ||
      Session.getScriptTimeZone() !== SalonSheetAdapter.TIME_ZONE) {
    throw new Error("スプレッドシートとApps ScriptのタイムゾーンをAsia/Tokyoにしてください。");
  }
}


function salonDestinationId_(form) {
  try {
    return form.getDestinationId();
  } catch (error) {
    // Googleは未連携でも例外を返す。権限エラー等を未設定と誤認して付け替えない。
    if (/フォームに応答先がありません|form has no response destination/i.test(String(error.message))) return null;
    throw error;
  }
}


function salonInvalidateEmailApproval_(properties) {
  if (properties.getProperty(SALON_KEYS_.emailApproval) !== null) properties.deleteProperty(SALON_KEYS_.emailApproval);
}


// 表示タイトルではなく、保存済みフォームIDと設問ID・名称・型で対象を同定する。
function salonCheckCurrentForm_(form, properties, allowPartial) {
  var schema = SalonAccounts.FORM_FIELDS;
  var ids = JSON.parse(properties.getProperty(SALON_KEYS_.items) || "{}");
  var items = form.getItems();
  if (form.getId() !== properties.getProperty(SALON_KEYS_.form) ||
      form.getId() === properties.getProperty(SALON_KEYS_.legacyForm) || !ids || Array.isArray(ids)) {
    throw new Error("対象フォームを特定できません。既存データは変更しません。");
  }
  if (Object.keys(ids).some(function (key) { return !schema.some(function (field) { return field.key === key; }); }) ||
      !items.length || items.length > schema.length || !items.every(function (item) {
        return schema.some(function (field) {
          return String(ids[field.key]) === String(item.getId()) && item.getTitle() === field.title && item.getType() === FormApp.ItemType[field.kind];
        });
      }) || Object.keys(ids).length !== items.length || !Object.keys(ids).every(function (key) {
        var field = schema.filter(function (candidate) { return candidate.key === key; })[0];
        return items.filter(function (item) {
          return String(item.getId()) === String(ids[key]) && item.getTitle() === field.title && item.getType() === FormApp.ItemType[field.kind];
        }).length === 1;
      })) throw new Error("未管理の設問、または保存済み設問と対象フォームが一致しません。自動で作り直しません。");
  if (!allowPartial && (items.length !== schema.length || !schema.every(function (field) {
    return items.filter(function (item) { return String(item.getId()) === String(ids[field.key]) && item.getTitle() === field.title; }).length === 1;
  }))) throw new Error("保存済みの5設問を確認できません。");
}


function salonCheckDestination_(ss, form, properties) {
  var destination = salonDestinationId_(form);
  if (destination && destination !== ss.getId()) throw new Error("回答先が別ファイルに変更されています。付け替えません。");
  var saved = properties.getProperty(SALON_KEYS_.responseSheet);
  if (saved) {
    var sheet = salonSheetById_(ss, saved);
    if (!destination || !sheet.getFormUrl() || FormApp.openByUrl(sheet.getFormUrl()).getId() !== form.getId()) {
      throw new Error("保存済み回答先とフォームの対応を確認できません。");
    }
  }
  var matches = ss.getSheets().filter(function (sheet) {
    var url = sheet.getFormUrl(); return url && FormApp.openByUrl(url).getId() === form.getId();
  });
  if (matches.length > 1 || (!destination && matches.length)) throw new Error("回答先の連携状態が一意ではありません。");
}


function salonEmailApproval_(form, properties) {
  var reason = "管理者によるメール収集方式の確認が必要です。";
  try {
    salonCheckCurrentForm_(form, properties, false);
    // オン/オフを調べるだけであり、「確認済み」方式の本人確認証明には使わない。
    if (!form.collectsEmail()) {
      salonInvalidateEmailApproval_(properties);
      return { confirmed: false, collectionOn: false, reason: "メール収集が停止しています。設定後に管理者の再確認が必要です。" };
    }
    var saved;
    try { saved = JSON.parse(properties.getProperty(SALON_KEYS_.emailApproval) || "null"); }
    catch (error) { saved = null; }
    if (saved && saved.formId === form.getId() && typeof saved.confirmedAt === "string" &&
        Number.isFinite(Date.parse(saved.confirmedAt)) && new Date(saved.confirmedAt).toISOString() === saved.confirmedAt &&
        Date.parse(saved.confirmedAt) <= Date.now()) {
      return { confirmed: true, collectionOn: true, confirmedAt: saved.confirmedAt };
    }
    salonInvalidateEmailApproval_(properties);
    return { confirmed: false, collectionOn: true, reason: reason };
  } catch (error) {
    salonInvalidateEmailApproval_(properties);
    reason = "対象フォームまたはメール収集状態を確認できません。管理者の再確認が必要です。";
  }
  return { confirmed: false, collectionOn: false, reason: reason };
}


function salonResponseSheet_(ss, form, properties) {
  var saved = properties.getProperty(SALON_KEYS_.responseSheet);
  if (saved) {
    var existing = salonSheetById_(ss, saved);
    if (!existing.getFormUrl() || FormApp.openByUrl(existing.getFormUrl()).getId() !== form.getId()) {
      throw new Error("保存済み回答シートとフォームの対応が変更されています。");
    }
    return existing;
  }
  // 回答先の作成反映が遅くてもsetDestinationを繰り返さない。
  for (var attempt = 0; attempt < 8; attempt++) {
    var linked = ss.getSheets().filter(function (sheet) {
      var url = sheet.getFormUrl();
      return url && FormApp.openByUrl(url).getId() === form.getId();
    });
    if (linked.length > 1) throw new Error("同一フォームの回答シートが複数あります。自動で選びません。");
    if (linked.length === 1) {
      properties.setProperty(SALON_KEYS_.responseSheet, String(linked[0].getSheetId()));
      return linked[0];
    }
    SpreadsheetApp.flush();
    Utilities.sleep(250);
  }
  throw new Error("回答先シートの反映待ちです。少し待ってsetupTestEnvironmentを再実行してください。");
}


function salonEnvironment_() {
  var properties = PropertiesService.getScriptProperties();
  var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
  var formId = properties.getProperty(SALON_KEYS_.form);
  if (!ssId || !formId) throw new Error("先にsetupTestEnvironmentを実行してください。");
  var ss;
  var form;
  try {
    ss = SpreadsheetApp.openById(ssId);
    salonRequireJapan_(ss);
    form = FormApp.openById(formId);
    salonCheckCurrentForm_(form, properties, false);
    salonCheckDestination_(ss, form, properties);
    if (salonDestinationId_(form) !== ss.getId()) throw new Error("フォームの回答先が変更されています。");
  } catch (error) { salonInvalidateEmailApproval_(properties); throw error; }
  return { ss: ss, form: form, properties: properties,
    response: salonResponseSheet_(ss, form, properties),
    accounts: salonSheetById_(ss, properties.getProperty(SALON_KEYS_.accounts)),
    saved: salonSheetById_(ss, properties.getProperty(SALON_KEYS_.saved)),
    preview: salonSheetById_(ss, properties.getProperty(SALON_KEYS_.previewSheet)) };
}


/** フォーム送信トリガー専用。実行者ではなく、その回答のメールを使用する。 */
function onSalonFormSubmit_(event) {
  return salonWithLock_(function () {
    var properties = PropertiesService.getScriptProperties();
    if (!event || !event.source || event.source.getId() !== properties.getProperty(SALON_KEYS_.form) || !event.response) {
      throw new Error("対象フォームの送信イベントが必要です。手動実行では回答を作りません。");
    }
    // フォームやシートの生例外に回答内容が含まれても、トリガーには失敗箇所だけを返す。
    var phase = "対象の確認";
    try {
      var environment = salonEnvironment_();
      var approval = salonEmailApproval_(environment.form, properties);
      phase = "回答の取得・照合";
      var response = event.response;
      if (!response.getId()) throw new Error("送信済み回答IDがありません。");
      var responseId = environment.form.getId() + ":" + response.getId();
      var existing = environment.saved.getDataRange().getValues();
      if (existing.slice(1).some(function (row) { return row[0] === responseId; })) return;
      var ids = JSON.parse(environment.properties.getProperty(SALON_KEYS_.items));
      var fields = {};
      response.getItemResponses().forEach(function (answer) {
        SalonAccounts.FORM_FIELDS.forEach(function (field) {
          if (String(answer.getItem().getId()) === String(ids[field.key])) fields[field.key] = answer.getResponse();
        });
      });
      var metadata = { responseId: responseId, submittedAt: response.getTimestamp(), email: "",
        emailSetupConfirmed: approval.confirmed, emailConfirmationError: approval.reason };
      try { metadata.email = response.getRespondentEmail() || ""; }
      catch (error) {
        salonInvalidateEmailApproval_(properties);
        metadata.emailSetupConfirmed = false;
        metadata.emailConfirmationError = "回答者メールを取得できません。管理者の再確認が必要です。";
      }
      var submittedMillis = Date.parse(SalonSheetAdapter.timestampFromCell(metadata.submittedAt));
      if (approval.confirmed && (!Number.isFinite(submittedMillis) || submittedMillis <= Date.parse(approval.confirmedAt))) {
        metadata.emailSetupConfirmed = false;
        metadata.emailConfirmationError = "管理者の設定確認日時以前に送信された回答です。再回答してください。";
      }
      var row = SalonAccounts.createSavedRow(fields, metadata, environment.accounts.getDataRange().getValues(), salonMaster_().config.all);
      // setValuesは先頭=を数式として解釈するため、自由記述は文字列として保存する。
      var literal = row.map(function (value) { return typeof value === "string" && value.charAt(0) === "=" ? "'" + value : value; });
      phase = "書き込み範囲の確認";
      var rowNumber = environment.saved.getLastRow() + 1;
      // 履歴台帳と同じく、最終行を使い切った時だけロック内でまとめて拡張する。
      var maxRows = environment.saved.getMaxRows();
      if (rowNumber > maxRows) {
        phase = "行追加";
        environment.saved.insertRowsAfter(maxRows, 100);
      }
      phase = "書き込み";
      environment.saved.getRange(rowNumber, 1, 1, literal.length).setValues([literal]);
      environment.saved.getRange(rowNumber, 2).setNumberFormat("yyyy-MM-dd HH:mm:ss");
      SpreadsheetApp.flush();
      return row;
    } catch (_) {
      throw new Error("日報保存の" + phase + "に失敗しました。回答原本と保存状態を確認してください。");
    }
  });
}


function salonTouchPreview_() {
  PropertiesService.getScriptProperties().setProperty(SALON_KEYS_.previewVersion, Utilities.getUuid());
}

function salonPreviewFailure_(sheet, error) {
  // サービスの例外本文にはセル値等が含まれ得る。出力は診断に必要な分類と行番号に限る。
  var text = String(error && error.message || "");
  var row = text.match(/^(日報保存|回答シート)の[0-9]+行目/);
  var reason = "集計元のデータと設定を確認してください。";
  if (row) reason = row[0] + "を確認してください。";
  else if (/^営業日/.test(text)) reason = "営業日に実在する日付を指定してください。";
  else if (/unavailable/i.test(text)) reason = "集計元を開けません（unavailable）。";
  else if (/^日報保存/.test(text)) reason = "日報保存の内容を確認してください。";
  else if (/履歴/.test(text)) reason = "回答・訂正履歴を確認してください。";
  var message = "報告文を生成できませんでした。\n" + reason;
  if (sheet) {
    try {
      salonTouchPreview_();
      sheet.getRange("C5").setValue("集計失敗");
      sheet.getRange("C6").setValue("");
      sheet.getRange("B8").setValue(message);
    } catch (_) { return new Error("集計失敗。プレビューの状態を記録できませんでした。"); }
  }
  return new Error(message);
}


function salonDateChanged_(sheet) {
  salonTouchPreview_();
  sheet.getRange("C5").setValue("日付変更・再集計待ち");
  sheet.getRange("C6").setValue("");
  var message = "対象営業日を変更しました。C7をチェックして再集計してください。";
  try { SalonSheetAdapter.businessDateFromCell(sheet.getRange("C4").getValue()); }
  catch (_) { message = "対象営業日に実在する日付を指定してください。"; }
  sheet.getRange("B8").setValue(message);
}


// 呼出側でスクリプトロックを1回取得する。集計と報告文の生成は既存の共通処理だけを使う。
function salonPreview_(environment, targetDate, mode, calculated) {
  var sheet = environment.preview;
  try {
    var originalDate = String(sheet.getRange("C4").getValue());
    var originalCheckbox = sheet.getRange("C7").getValue();
    salonTouchPreview_();
    sheet.getRange("C5").setValue("集計中");
    sheet.getRange("C6").setValue("");
    sheet.getRange("B8").setValue("集計中です。");
    var date = targetDate === undefined ? SalonDailyReport.getYesterdayInJapan() : SalonSheetAdapter.businessDateFromCell(targetDate);
    // 営業日訂正の同一ロック内で両日を集計済みなら、選択日の結果をそのまま保存する。
    if (calculated && calculated.targetDate !== date) throw new Error("再集計対象の日付が一致しません。");
    var result = calculated || salonHistoryDay_(salonHistoryRecords_(environment).rows, date);
    var output = { result: result, message: SalonDailyReport.formatReport(result) };
    // ロックはユーザーのセル編集を止めない。集計中にC4が変わったら旧日付の結果を表示しない。
    if (String(sheet.getRange("C4").getValue()) !== originalDate || sheet.getRange("C7").getValue() !== originalCheckbox) {
      salonDateChanged_(sheet);
      return { cancelled: true, message: sheet.getRange("B8").getValue() };
    }
    sheet.getRange("C4").setNumberFormat("@").setValue(date);
    sheet.getRange("B8").setValue(output.message);
    environment.properties.setProperty("salon.previewMaster",salonMaster_().version);
    sheet.getRange("C6").setValue(Utilities.formatDate(new Date(), SalonSheetAdapter.TIME_ZONE, "yyyy-MM-dd HH:mm:ss"));
    sheet.getRange("C5").setValue("生成済み（" + (mode || "手動再集計") + "）");
    console.log((mode === "自動集計" ? "自動集計" : "手動再集計") + " " + date + " 提出" + result.submittedCount + "店舗");
    return output;
  } catch (error) {
    // 前回成功した報告が最新と誤認されないようにする。
    throw salonPreviewFailure_(sheet, error);
  }
}


// フォームや回答を変更せず、保存済みの対象だけを開く。シートIDの0も有効。
function salonDailyTarget_() {
  var properties = PropertiesService.getScriptProperties();
  var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
  var sheetId = properties.getProperty(SALON_KEYS_.previewSheet);
  if (ssId === null || ssId === "" || sheetId === null || sheetId === "") {
    throw new Error("既存のスプレッドシートとプレビューシートの設定が必要です。");
  }
  var ss = SpreadsheetApp.openById(ssId);
  salonRequireJapan_(ss);
  var sheet = salonSheetById_(ss, sheetId);
  if (sheet.getRange("B2").getValue() !== "本部向け報告文プレビュー") {
    throw new Error("対象の本部報告プレビューを確認できません。上書きしません。");
  }
  return { ss: ss, preview: sheet };
}


function salonDailyCheckbox_(range) {
  var rule = range.getDataValidation();
  if (!rule || rule.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.CHECKBOX) return false;
  var values = rule.getCriteriaValues();
  return values.length === 0 || (values.length === 2 && values[0] === true && values[1] === false);
}


function salonDailyPreview_(sheet, automatic) {
  try {
    var date = automatic ? SalonDailyReport.getYesterdayInJapan() : sheet.getRange("C4").getValue();
    if (automatic) sheet.getRange("C4").setNumberFormat("@").setValue(date);
    var originalDate = String(sheet.getRange("C4").getValue());
    var originalCheckbox = sheet.getRange("C7").getValue();
    var environment = salonEnvironment_();
    if (String(sheet.getRange("C4").getValue()) !== originalDate || sheet.getRange("C7").getValue() !== originalCheckbox) {
      salonDateChanged_(sheet);
      return { cancelled: true, message: sheet.getRange("B8").getValue() };
    }
  } catch (error) { throw salonPreviewFailure_(sheet, error); }
  return salonPreview_(environment, date, automatic ? "自動集計" : "手動再集計");
}


/** 時間主導型トリガー用。8時は締切ではなく、実行時点の保存回答を集計する。 */
function runDailyReports_() {
  return salonWithLock_(function () {
    var target, output;
    try {
      target = salonDailyTarget_();
      output = salonDailyPreview_(target.preview, true);
    } catch (error) {
      salonMorningDelivery_(target, null);
      throw target ? error : salonPreviewFailure_(null, error);
    }
    salonMorningDelivery_(target, output);
    return output.message;
  });
}


/** 対象スプレッドシートのインストール型編集トリガー専用。 */
function onDailyReportEdit_(event) {
  var properties = PropertiesService.getScriptProperties();
  if (!event || !event.source || !event.range ||
      event.source.getId() !== properties.getProperty(SALON_KEYS_.spreadsheet)) return;
  var sheet = event.range.getSheet();
  var previewId = properties.getProperty(SALON_KEYS_.previewSheet);
  if (previewId === null || previewId === "" || String(sheet.getSheetId()) !== previewId ||
      sheet.getParent().getId() !== event.source.getId()) return;
  var range = event.range;
  var dateEdited = range.getRow() <= 4 && range.getLastRow() >= 4 && range.getColumn() <= 3 && range.getLastColumn() >= 3;
  var checked = range.getRow() === 7 && range.getColumn() === 3 && range.getNumRows() === 1 && range.getNumColumns() === 1 &&
    event.value === "TRUE" && salonDailyCheckbox_(range) && range.isChecked() === true;
  if (!dateEdited && !checked) return;
  try {
    return salonWithLock_(function () {
      var target = salonDailyTarget_();
      if (dateEdited) { salonDateChanged_(target.preview); return; }
      if (target.preview.getRange("C7").isChecked() !== true) return;
      return salonDailyPreview_(target.preview, false).message;
    });
  } finally {
    if (checked) sheet.getRange("C7").setValue(false);
  }
}

function salonAccountNameFormula_() {
  // 最新の登録名を表示する。営業日の名称は履歴から別に解決する。
  return `=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,SORT('店舗マスター'!A2:B,ROW('店舗マスター'!A2:A),FALSE),2,FALSE),"未登録の店舗ID")))`;
}
