/* 初期構築・設定変更・復旧。運用版には含めない。共通処理はruntime.jsを利用する。 */


function salonPreviewSheet_(ss, properties) {
  var saved = properties.getProperty(SALON_KEYS_.previewSheet);
  if (saved) return salonSheetById_(ss, saved);
  var sheet = ss.getSheetByName(SALON_PREVIEW_NAME_);
  if (!sheet) {
    var empty = ss.getSheets().filter(function (candidate) {
      return candidate.getLastRow() === 0 && !candidate.getFormUrl();
    });
    sheet = empty.length ? empty[0].setName(SALON_PREVIEW_NAME_) : ss.insertSheet(SALON_PREVIEW_NAME_);
  }
  if (sheet.getLastRow() !== 0) {
    throw new Error("同名の未管理シートがあるため、上書きしません：" + SALON_PREVIEW_NAME_);
  }
  // 作成済みIDは、初期化が途中で止まっても再利用する。
  properties.setProperty(SALON_KEYS_.previewSheet, String(sheet.getSheetId()));
  return sheet;
}


function salonInitializePreview_(sheet) {
  if (sheet.getRange("B2").getValue() === "本部向け報告文プレビュー") return;
  if (sheet.getLastRow() !== 0) throw new Error("プレビューシートに未管理の内容があるため上書きしません。");
  sheet.getRange("B2").setValue("本部向け報告文プレビュー").setFontSize(14);
  sheet.getRange("B3").setValue(SALON_PREVIEW_NAME_);
  sheet.getRange("B4").setValue("対象営業日（日本時間）");
  sheet.getRange("C4").setNumberFormat("@").setValue(SalonDailyReport.getYesterdayInJapan()).setBackground("#fff2cc");
  sheet.getRange("B5").setValue("状態");
  sheet.getRange("C5").setValue("未生成：previewFromSheetを実行してください。");
  sheet.getRange("B6").setValue("生成日時（日本時間）");
  sheet.getRange("B8:D30").merge().setWrap(true).setVerticalAlignment("top");
  sheet.getRange("B8").setValue("フォーム回答後、C4で営業日を指定しpreviewFromSheetを実行してください。");
  sheet.getRange("B3:D30").setFontSize(10);
  sheet.setColumnWidth(1, 16);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(3, 540);
  sheet.setColumnWidth(4, 40);
  sheet.setFrozenRows(6);
}


function salonEnsureItems_(form, properties) {
  var schema = SalonAccounts.FORM_FIELDS;
  var ids = JSON.parse(properties.getProperty(SALON_KEYS_.items) || "{}");
  // 想定外の質問を勝手に削除しない。
  form.getItems().forEach(function (item) {
    var known = schema.some(function (field) {
      return String(ids[field.key]) === String(item.getId()) || field.title === item.getTitle();
    });
    if (!known) throw new Error("未管理の設問があるため変更を停止しました：" + item.getTitle());
  });
  schema.forEach(function (field) {
    var matches = form.getItems().filter(function (item) { return item.getTitle() === field.title; });
    if (matches.length > 1) throw new Error("設問が重複しています：" + field.title);
    var item;
    if (ids[field.key] !== undefined) {
      item = form.getItemById(Number(ids[field.key]));
      if (!item) throw new Error("保存済み設問が見つかりません。自動で作り直しません：" + field.title);
      if (matches.length && matches[0].getId() !== item.getId()) throw new Error("設問名が重複しています：" + field.title);
    } else if (matches.length) {
      item = matches[0];
    } else {
      var add = { LIST: "addListItem", DATE: "addDateItem", TEXT: "addTextItem", PARAGRAPH_TEXT: "addParagraphTextItem" }[field.kind];
      item = form[add]().setTitle(field.title);
    }
    if (item.getType() !== FormApp.ItemType[field.kind]) throw new Error("設問の種類が違います：" + field.title);
    ids[field.key] = item.getId();
    properties.setProperty(SALON_KEYS_.items, JSON.stringify(ids));
    // addListItem等は専用型を返し、asListItem等を持たない。IDから汎用Itemを取得して統一する。
    var genericItem = form.getItemById(item.getId());
    var typed = genericItem[{ LIST: "asListItem", DATE: "asDateItem", TEXT: "asTextItem", PARAGRAPH_TEXT: "asParagraphTextItem" }[field.kind]]();
    typed.setTitle(field.title).setRequired(field.required);
    if (field.kind === "LIST") typed.setChoiceValues(salonMaster_().config.all.map(function (store) { return store.name; }));
    if (field.kind === "DATE") typed.setIncludesYear(true).setHelpText("日報の対象営業日を日本時間で選択してください。");
    if (field.kind === "TEXT") {
      typed.setValidation(FormApp.createTextValidation()
        .requireTextMatchesPattern(SalonSheetAdapter.INTEGER_PATTERN)
        .setHelpText("0以上の整数を半角数字で入力してください。空欄・負数・小数は不可です。")
        .build());
    }
  });
  if (form.getItems().length !== schema.length) throw new Error("設問数が5問ではありません。");
  return ids;
}


function salonEmailInstructions_(form) {
  return "対象フォームの編集URL：" + form.getEditUrl() +
    "\n設定\n→ 回答\n→ メールアドレスを収集する\n→ 確認済み" +
    "\n管理者が画面で『確認済み』を確認した後、confirmEmailCollectionSetup を明示実行してください。" +
    "\ncollectsEmail()だけでは確認済み方式と手入力方式を区別できません。" +
    "\n収集方式を変更する前は resetEmailCollectionConfirmation を実行し、変更後に再確認してください。";
}


function salonManagedSheet_(ss, properties, key, name, headers) {
  var saved = properties.getProperty(key);
  var sheet = saved ? salonSheetById_(ss, saved) : ss.getSheetByName(name);
  if (!saved && sheet && sheet.getLastRow() !== 0) throw new Error("未管理のシートを上書きしません：" + name);
  if (!sheet) sheet = ss.insertSheet(name);
  properties.setProperty(key, String(sheet.getSheetId()));
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  var actual = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (JSON.stringify(actual) !== JSON.stringify(headers)) throw new Error("保存列が変更されています：" + name);
  sheet.setFrozenRows(1);
  return sheet;
}


function salonAccountsSheet_(ss, properties) {
  var sheet = salonManagedSheet_(ss, properties, SALON_KEYS_.accounts, "店舗アカウント", SalonAccounts.MASTER_HEADERS);
  var formula = salonAccountNameFormula_();
  // A列の店舗IDとC列のアカウント登録は再実行時も触らない。B列は正本からの表示用。
  var current = sheet.getRange("B2").getFormula();
  if (!current && sheet.getRange("B2").getValue() !== "") throw new Error("店舗名の自動表示列に手入力があります。");
  sheet.getRange("B2").setFormula(formula);
  sheet.setColumnWidth(1, 120); sheet.setColumnWidth(2, 230); sheet.setColumnWidth(3, 340);
  return sheet;
}


function salonMigrateLegacyForm_(form, ss, properties) {
  if (!form.getItems().some(function (item) { return item.getTitle() === "店舗名"; })) return form;
  // 旧6項目フォームの設問・回答を削除せず、新しい5項目フォームへ切り替える。
  var items = form.getItems();
  if (items.length !== SalonSheetAdapter.FIELDS.length || !SalonSheetAdapter.FIELDS.every(function (field) {
    return items.filter(function (item) { return item.getTitle() === field.title && item.getType() === FormApp.ItemType[field.kind]; }).length === 1;
  })) throw new Error("旧フォームに未管理の設問があります。移行を停止しました。");
  if (properties.getProperty(SALON_KEYS_.legacyForm)) throw new Error("保管済み旧フォームと現在のフォームを確認してください。");
  if (salonDestinationId_(form) !== ss.getId()) throw new Error("旧フォームの回答先が別ファイルに変更されています。");
  var oldResponse = salonResponseSheet_(ss, form, properties);
  var replacement = FormApp.create("日報（アカウント照合）", false);
  var update = {};
  update[SALON_KEYS_.legacyForm] = form.getId();
  update[SALON_KEYS_.legacyResponse] = String(oldResponse.getSheetId());
  update[SALON_KEYS_.form] = replacement.getId();
  update[SALON_KEYS_.items] = "{}";
  update[SALON_KEYS_.responseSheet] = "";
  properties.setProperties(update);
  return replacement;
}


function salonEnsureSubmitTrigger_(form) {
  if (ScriptApp.getProjectTriggers().some(function (trigger) { return trigger.getHandlerFunction() === "onSalonFormSubmit" && trigger.getTriggerSourceId() === form.getId(); })) {
    throw new Error("旧名のフォーム送信トリガーがあります。保全済みの移行手順を先に実施してください。重複登録しません。");
  }
  var matches = ScriptApp.getProjectTriggers().filter(function (trigger) {
    return trigger.getHandlerFunction() === "onSalonFormSubmit_" && trigger.getTriggerSourceId() === form.getId();
  });
  if (matches.length > 1) throw new Error("フォーム送信トリガーが重複しています。");
  if (!matches.length) ScriptApp.newTrigger("onSalonFormSubmit_").forForm(form).onFormSubmit().create();
}


/** 初回のみ専用フォームと専用スプレッドシートを作る。再実行で回答を消さない。 */
function setupTestEnvironment() {
  return salonWithLock_(salonSetup_);
}


function salonSetup_() {

    if (Session.getScriptTimeZone() !== SalonSheetAdapter.TIME_ZONE) throw new Error("Apps ScriptのタイムゾーンをAsia/Tokyoにしてください。");
    var properties = PropertiesService.getScriptProperties();
    var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
    var formId = properties.getProperty(SALON_KEYS_.form);
    var form;
    var ss;
    // 保存済み対象は、他のシート・設問を書き換える前に読み取りだけで確認する。
    try {
      if (!formId && (properties.getProperty(SALON_KEYS_.items) || properties.getProperty(SALON_KEYS_.legacyForm) ||
          properties.getProperty(SALON_KEYS_.responseSheet) || properties.getProperty(SALON_KEYS_.saved))) {
        throw new Error("既存環境のフォームIDがありません。自動で作り直しません。");
      }
      if (formId) {
        if (!ssId) throw new Error("保存済みフォームのSpreadsheet IDがありません。");
        form = FormApp.openById(formId);
        var legacy = form.getItems().some(function (item) { return item.getTitle() === "店舗名"; });
        if (!legacy) salonCheckCurrentForm_(form, properties, true);
        else if (properties.getProperty(SALON_KEYS_.legacyForm)) throw new Error("保管済み旧フォームと現行フォームを確認してください。");
      }
      if (ssId) {
        ss = SpreadsheetApp.openById(ssId);
        salonRequireJapan_(ss);
        if (form) salonCheckDestination_(ss, form, properties);
      }
    } catch (error) {
      salonInvalidateEmailApproval_(properties);
      throw error;
    }
    if (!ssId) {
      ss = SpreadsheetApp.create("日報回答");
      properties.setProperty(SALON_KEYS_.spreadsheet, ss.getId());
      // この処理で新規作成したブックに限り、初送信時の台帳作成を許可する。
      properties.setProperty(SALON_KEYS_.sendSheet, "NEW");
      // Spreadsheetの設定APIの戻り値には依存せず、個別に呼び出す。
      ss.setSpreadsheetTimeZone(SalonSheetAdapter.TIME_ZONE);
      ss.setSpreadsheetLocale("ja_JP");
    }
    salonRequireJapan_(ss);
    var earlySetup=(legacy || properties.getProperty(SALON_KEYS_.legacyForm)) &&
      !properties.getProperty(SALON_KEYS_.accounts) && !properties.getProperty(SALON_KEYS_.saved) &&
      !ss.getSheetByName("店舗アカウント") && !ss.getSheetByName("日報保存");
    salonInitMaster_(ss,properties,!ssId ? "new" : earlySetup ? "legacy" : null);
    if (!formId) {
      form = FormApp.create("日報（アカウント照合）", false);
      properties.setProperty(SALON_KEYS_.form, form.getId());
    }
    try {
      form = salonMigrateLegacyForm_(form, ss, properties);
      salonEnsureItems_(form, properties);
      salonCheckCurrentForm_(form, properties, false);
    } catch (error) { salonInvalidateEmailApproval_(properties); throw error; }
    form.setDescription("店舗は確認済みGoogleアカウントから自動特定します。訂正は同じ営業日で再回答してください。回答日時は自動記録されます。")
      .setLimitOneResponsePerUser(false).setAllowResponseEdits(false)
      .setPublishingSummary(false).setShowLinkToRespondAgain(true).setShuffleQuestions(false);
    var destination = salonDestinationId_(form);
    if (!destination) form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    else if (destination !== ss.getId()) throw new Error("回答先が別ファイルに変更されています。付け替えません。");
    var responseSheet = salonResponseSheet_(ss, form, properties);
    var preview = salonPreviewSheet_(ss, properties);
    salonInitializePreview_(preview);
    var accounts = salonAccountsSheet_(ss, properties);
    var saved = salonManagedSheet_(ss, properties, SALON_KEYS_.saved, "日報保存", SalonAccounts.SAVED_HEADERS);
    var approval = salonEmailApproval_(form, properties);
    if (approval.confirmed) {
      salonEnsureSubmitTrigger_(form);
      if (form.supportsAdvancedResponderPermissions()) form.setPublished(true);
      form.setAcceptingResponses(true);
      var legacyFormId = properties.getProperty(SALON_KEYS_.legacyForm);
      if (legacyFormId) FormApp.openById(legacyFormId).setAcceptingResponses(false);
    }
    var info = {
      status: approval.confirmed ? "READY" : "AWAITING_EMAIL_CONFIRMATION",
      formUrl: form.getPublishedUrl(), formEditUrl: form.getEditUrl(),
      spreadsheetUrl: ss.getUrl(), previewUrl: ss.getUrl() + "#gid=" + preview.getSheetId(),
      responseSheetId: responseSheet.getSheetId(), questionCount: form.getItems().length,
      emailConfirmedAt: approval.confirmed ? approval.confirmedAt : null,
      accountsUrl: ss.getUrl() + "#gid=" + accounts.getSheetId(),
      savedUrl: ss.getUrl() + "#gid=" + saved.getSheetId()
    };
    console.log(JSON.stringify(info, null, 2));
    if (!approval.confirmed) console.log(salonEmailInstructions_(form));
    return info;
}


/** 管理者が画面で「確認済み」を選んだ後だけ明示実行する。オンだけを本人確認の証明にしない。 */
function confirmEmailCollectionSetup() {
  return salonWithLock_(function () {
    var properties = PropertiesService.getScriptProperties();
    var form;
    try {
      var formId = properties.getProperty(SALON_KEYS_.form);
      var ssId = properties.getProperty(SALON_KEYS_.spreadsheet);
      if (!formId || !ssId) throw new Error("先にsetupTestEnvironmentを実行してください。");
      form = FormApp.openById(formId);
      salonCheckCurrentForm_(form, properties, false);
      var ss = SpreadsheetApp.openById(ssId);
      salonRequireJapan_(ss);
      salonCheckDestination_(ss, form, properties);
    } catch (error) {
      salonInvalidateEmailApproval_(properties);
      throw error;
    }
    var approval = salonEmailApproval_(form, properties);
    if (!approval.collectionOn) throw new Error("メール収集がオフまたは確認不能です。画面で『確認済み』を設定してから再確認してください。");
    if (!approval.confirmed) {
      properties.setProperty(SALON_KEYS_.emailApproval, JSON.stringify({ formId: form.getId(), confirmedAt: new Date().toISOString() }));
    }
    return salonSetup_();
  });
}


/** 収集方式を変更する前の無効化。変更後は管理者が画面を確認し、確認用関数を再実行する。 */
function resetEmailCollectionConfirmation() {
  return salonWithLock_(function () {
    salonInvalidateEmailApproval_(PropertiesService.getScriptProperties());
    console.log("メール収集設定の確認を無効化しました。方式変更後、『確認済み』を画面で確認しconfirmEmailCollectionSetupを実行してください。");
  });
}


/** 引数なしは日本時間の昨日。例：previewReport('2026-12-10')。 */
function previewReport(targetDate) {
  return salonWithLock_(function () { return salonPreview_(salonEnvironment_(), targetDate).message; });
}


/** Apps Scriptエディターで実行。対象日はプレビューシートのC4から読む。 */
function previewFromSheet() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    return salonPreview_(environment, environment.preview.getRange("C4").getValue()).message;
  });
}


/** 管理者が初回に実行。日次・編集トリガーだけを追加し、フォーム送信トリガーには触らない。 */
function setupDailyReports() {
  return salonWithLock_(function () {
    var target = salonDailyTarget_();
    var label = target.preview.getRange("B7");
    var checkbox = target.preview.getRange("C7");
    var fresh = label.getValue() === "" && checkbox.getValue() === "" &&
      !label.getDataValidation() && !checkbox.getDataValidation();
    var existing = label.getValue() === "再集計" && salonDailyCheckbox_(checkbox) &&
      (checkbox.getValue() === false || checkbox.getValue() === true);
    if (label.getFormula() || checkbox.getFormula() || label.isPartOfMerge() || checkbox.isPartOfMerge() || (!fresh && !existing)) {
      throw new Error("B7またはC7が別用途で使用されています。上書きしません。");
    }
    if (!Number.isInteger(SALON_DAILY_HOUR_) || SALON_DAILY_HOUR_ < 0 || SALON_DAILY_HOUR_ > 23) {
      throw new Error("日次実行時刻は0から23の整数で指定してください。");
    }
    var triggers = ScriptApp.getProjectTriggers();
    if (triggers.some(function (trigger) { return ["runDailyReports", "onDailyReportEdit"].indexOf(trigger.getHandlerFunction()) !== -1; })) {
      throw new Error("旧名の日次トリガーがあります。移行手順を先に実施してください。既存の登録を変更しません。");
    }
    var daily = triggers.filter(function (trigger) { return trigger.getHandlerFunction() === "runDailyReports_"; });
    var edits = triggers.filter(function (trigger) { return trigger.getHandlerFunction() === "onDailyReportEdit_"; });
    if (daily.length > 1 || edits.length > 1 ||
        daily.some(function (trigger) { return trigger.getEventType() !== ScriptApp.EventType.CLOCK || trigger.getTriggerSource() !== ScriptApp.TriggerSource.CLOCK; }) ||
        edits.some(function (trigger) { return trigger.getEventType() !== ScriptApp.EventType.ON_EDIT ||
          trigger.getTriggerSource() !== ScriptApp.TriggerSource.SPREADSHEETS || trigger.getTriggerSourceId() !== target.ss.getId(); })) {
      throw new Error("日次集計用トリガーの対象または件数が不正です。既存トリガーは変更しません。");
    }
    if (fresh) { label.setValue("再集計"); checkbox.insertCheckboxes(); }
    if (!daily.length) ScriptApp.newTrigger("runDailyReports_").timeBased()
      .atHour(SALON_DAILY_HOUR_).everyDays(1).inTimezone(SalonSheetAdapter.TIME_ZONE).create();
    if (!edits.length) ScriptApp.newTrigger("onDailyReportEdit_").forSpreadsheet(target.ss).onEdit().create();
    var info = { previewUrl: target.ss.getUrl() + "#gid=" + target.preview.getSheetId(),
      timeZone: SalonSheetAdapter.TIME_ZONE, dailyHour: SALON_DAILY_HOUR_,
      instructions: "C4で営業日を指定し、C7をチェックすると再集計します。毎朝の自動集計では日本時間の前日分に戻ります。" };
    console.log(JSON.stringify(info, null, 2));
    return info;
  });
}
