// 読み取り時にシートを作らない。全操作はプレビューと同じスクリプトロック内で行う。
var SALON_SEND_SHEET_ = "Chatwork送信履歴";
var SALON_SEND_HEADERS_ = ["送信管理ID", "営業日", "開始日時（日本時間）", "ルームID", "送信種別",
  "版", "送信本文", "原文SHA-256", "送信状態", "確定日時（日本時間）", "メッセージID", "エラー"];

// 既存ブックのIDは移行前に管理者が原本と照合して登録する。未登録では作成も送信もしない。
function salonSendRows_(ss, headerOnly) {
  try {
    var id = PropertiesService.getScriptProperties().getProperty(SALON_KEYS_.sendSheet);
    if (id === "NEW" && !ss.getSheetByName(SALON_SEND_SHEET_)) return {id:id, rows:[]};
    if (!id || !/^\d+$/.test(id)) return {error:"送信履歴要確認（シートID未登録・設定不一致）"};
    var sheet = salonSheetById_(ss, id);
    if (sheet.getName() !== SALON_SEND_SHEET_) return {error:"送信履歴要確認（シート名不一致）"};
    var range = sheet.getDataRange();
    var rows = headerOnly ? sheet.getRange(1, 1, 1, range.getLastColumn()).getValues() : range.getValues();
    if (JSON.stringify(rows.shift()) !== JSON.stringify(SALON_SEND_HEADERS_)) {
      return {error:"送信履歴要確認（見出し不一致）"};
    }
    if (!headerOnly && !rows.length) return {error:"送信履歴要確認（記録なし）"};
    return {id:id, sheet:sheet, rows:rows};
  } catch (_) {
    return {error:"送信履歴要確認（シート消失・取得失敗）"};
  }
}

function salonSendStatus_(ss, preview, room, history) {
  if (room === undefined) room = PropertiesService.getScriptProperties().getProperty("CHATWORK_ROOM_ID");
  if (!room || !/^[1-9][0-9]*$/.test(room) || !Number.isSafeInteger(Number(room))) {
    return { status: "送信先の設定不備", canSend: false };
  }
  var ledger = history || salonSendRows_(ss);
  if (ledger.error) return {status:ledger.error, canSend:false};
  var rows = ledger.rows;
  var latest, sent, blocked;
  for (var i = rows.length - 1; i >= 0; i--) {
    var row = rows[i];
    if (row[1] !== preview.businessDate || String(row[3]) !== room) continue;
    // 未確定行は処理中断・確定書込失敗の可能性がある。別実行からの再送を止める。
    if (!row[0] || (row[8] !== "送信済み" && row[8] !== "送信失敗")) {
      blocked = true;
      continue;
    }
    if (!latest) latest = row;
    if (!sent && row[8] === "送信済み") sent = row;
  }
  var digest = salonDigest_(preview.report);
  var changed = !!sent && sent[7] !== digest;
  var previous = sent ? sent[9] : "";
  if (blocked) return { status: "送信結果要確認", canSend: false, previous: previous, correction: changed };
  var status = sent ? "送信済み " + previous.slice(0, 16).replace(/-/g, "/") : "未送信";
  if (changed) status = "送信後に内容変更あり";
  if (latest && latest[8] === "送信失敗" && latest[7] === digest) status = "送信失敗";
  return {
    status: status, attempted: !!latest, canSend: !sent || changed, previous: previous, correction: changed,
    confirmation: salonDigest_([preview.snapshot, room, ledger.id, latest ? latest[0] : "", changed])
  };
}

function salonSendTime_() {
  return Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss");
}

// 通信前に永続化し、確定時もこの行の結果欄だけを更新する。
function salonDeliverReport_(target, preview, config, automatic, ledger) {
  var targetMaster=salonMaster_().version;
  var sheet = ledger.sheet;
  if (ledger.id === "NEW") {
    sheet = target.ss.insertSheet(SALON_SEND_SHEET_);
    sheet.getRange(1, 1, 1, SALON_SEND_HEADERS_.length).setValues([SALON_SEND_HEADERS_]);
    sheet.setFrozenRows(1);
    PropertiesService.getScriptProperties().setProperty(SALON_KEYS_.sendSheet, String(sheet.getSheetId()));
  }
  var n = sheet.getLastRow() + 1;
  if (n > sheet.getMaxRows()) sheet.insertRowsAfter(n - 1, 100);
  var correction = preview.chatwork.correction;
  var body = (correction ? "【訂正版】\n" : "") + preview.report;
  var id = Utilities.getUuid();
  var row = [id, preview.businessDate, salonSendTime_(), config.room, automatic ? "自動" : "手動", correction ? "訂正版" : "初回",
    body, salonDigest_(preview.report), "送信中", "", "", ""];
  sheet.getRange(n, 1, 1, row.length).setNumberFormat("@").setValues([row]);
  SpreadsheetApp.flush();

  // シートの直接編集にはスクリプトロックが効かない。本人照合とPOSTの直前に再確認する。
  var checked = salonSendRows_(target.ss, true);
  if (checked.error || checked.id !== String(sheet.getSheetId()) || sheet.getRange(n, 1).getValue() !== id) {
    throw new Error("送信履歴の変更");
  }
  var error = config.error || salonCheckMyChat_(config);
  var post;
  if (!error) {
    var now = salonChatworkConfig_();
    checked = salonSendRows_(target.ss, true);
    if (checked.error || checked.id !== String(sheet.getSheetId())) throw new Error("送信履歴の変更");
    if (salonMaster_(true).version !== targetMaster || (automatic && (PropertiesService.getScriptProperties().getProperty(SALON_AUTO_KEY_) !== "ON" ||
        preview.businessDate !== SalonDailyReport.getYesterdayInJapan())) || now.room !== config.room || now.token !== config.token ||
        sheet.getRange(n, 1).getValue() !== id ||
        salonWebSnapshot_(target.preview.getRange("B4:C8").getValues()) !== preview.snapshot) {
      error = "確認後に日報または送信設定が変わりました。再読み込みしてください。";
    } else {
      post = salonSendChatworkMessage_(config.token, config.room, body);
    }
  }
  var success = !!(post && post.messageId);
  var unknown = !error && !success && !post.refused;
  var status = success ? "送信済み" : unknown ? "送信結果要確認" : "送信失敗";
  if (unknown) error = "マイチャットを確認してください。自動再送しません。";
  if (!success && !error) error = post.error;
  if (sheet.getRange(n, 1).getValue() !== id) throw new Error("送信履歴の変更");
  sheet.getRange(n, 9, 1, 4).setValues([[status, unknown ? "" : salonSendTime_(), success ? post.messageId : "", error || ""]]);
  SpreadsheetApp.flush();
  return { status: status, message: success ? "Chatworkに送信しました。" : error };
}


// 呼出元が既存のスクリプトロックを保持する。自動は今回の集計結果、手動は確認値を照合する。
function salonSendReport_(target, request, output) {
  var automatic = !!output;
  var conflict = { status: "再確認が必要", message: "日報・送信先・送信履歴を再読み込みして確認してください。" };
  var config = salonChatworkConfig_();
  if (!config.room) return { status: "送信失敗", message: config.error };
  var ledger = salonSendRows_(target.ss);
  if (ledger.error) return {status:automatic ? "見送り（" + ledger.error + "）" : "再確認が必要", message:ledger.error};
  var preview = salonReadHeadquartersPreview_(target, config.room, ledger);
  if (automatic) {
    if (!preview.canCopy || preview.status !== "生成済み（自動集計）" ||
        preview.businessDate !== preview.yesterday || preview.businessDate !== output.result.targetDate ||
        preview.report !== output.message) return { status: "見送り（日報更新・日付不一致）" };
    if (preview.chatwork.previous || preview.chatwork.correction) return { status: "見送り（送信済み）" };
    if (preview.chatwork.attempted) return { status: "見送り（送信失敗後の再送禁止）" };
    if (!preview.chatwork.canSend) return { status: "見送り（送信履歴要確認）" };
  } else if (!preview.canCopy || preview.businessDate !== request.businessDate || preview.snapshot !== request.snapshot ||
      !preview.chatwork.canSend || preview.chatwork.confirmation !== request.confirmation) {
    return conflict;
  }
  return salonDeliverReport_(target, preview, config, automatic, ledger);
}

// 本文・ルームID・送信種別はWebから受け取らない。
function sendChatworkReport(request) {
  if (!request || Object.keys(request).sort().join() !== "businessDate,confirmation,snapshot" ||
      typeof request.confirmation !== "string" || !/^[a-f0-9]{64}$/.test(request.confirmation)) {
    return { status: "再確認が必要", message: "送信内容を再確認してください。" };
  }
  try {
    return salonWithLock_(function () { return salonSendReport_(salonDailyTarget_(), request, null); });
  } catch (_) {
    return { status: "送信結果要確認", message: "送信状態を確定できません。再送せず履歴とマイチャットを確認してください。" };
  }
}

var SALON_AUTO_KEY_ = "salon.chatworkAuto";
var SALON_AUTO_RESULT_ = "salon.chatworkAutoResult";

// 集計の成否を送信や結果記録の成否で上書きしない。外部のエラー本文は記録しない。
function salonMorningDelivery_(target, output) {
  var result;
  try {
    if (PropertiesService.getScriptProperties().getProperty(SALON_AUTO_KEY_) !== "ON") return;
  } catch (_) { result = "見送り（設定取得失敗）"; }
  if (!result) {
    try {
      if (!output || !output.result || output.cancelled) result = "見送り（集計失敗・中断）";
      else if (output.result.targetDate !== SalonDailyReport.getYesterdayInJapan()) result = "見送り（日付不一致）";
      else if (!(output.result.submittedCount > 0)) result = "見送り（提出0店舗）";
      else result = salonSendReport_(target, null, output).status;
    } catch (_) {
      result = "送信結果要確認";
    }
  }
  try {
    PropertiesService.getScriptProperties().setProperty(SALON_AUTO_RESULT_,
      salonSendTime_() + "　" + (output && output.result ? output.result.targetDate : SalonDailyReport.getYesterdayInJapan()) + "分　" + result);
  } catch (_) { console.log("自動送信結果を保存できません。送信履歴を確認してください。"); }
}

function salonRoomLabel_(room) {
  return /^[1-9][0-9]*$/.test(String(room)) && Number.isSafeInteger(Number(room))
    ? "マイチャット（末尾 " + String(room).slice(-4) + "）" : "送信先未設定・要確認";
}

function salonChatworkSettings_() {
  var props = PropertiesService.getScriptProperties();
  var setting = props.getProperty(SALON_AUTO_KEY_);
  var room = props.getProperty("CHATWORK_ROOM_ID");
  var last = props.getProperty(SALON_AUTO_RESULT_);
  return {
    enabled: setting === "ON", snapshot: salonDigest_([setting, room]),
    destination: salonRoomLabel_(room), timing: "毎朝 " + SALON_DAILY_HOUR_ + "時台（日本時間）の前日分集計後",
    last: last || "実行記録なし"
  };
}

function getChatworkSettings() {
  try { return salonChatworkSettings_(); }
  catch (_) { throw new Error("設定を取得できません。再読み込みしてください。"); }
}

function saveChatworkSettings(request) {
  if (!request || Object.keys(request).sort().join() !== "enabled,snapshot" || typeof request.enabled !== "boolean") {
    throw new Error("設定内容を確認してください。");
  }
  try {
    return salonWithLock_(function () {
      var current = salonChatworkSettings_();
      if (current.snapshot !== request.snapshot) throw new Error("競合");
      PropertiesService.getScriptProperties().setProperty(SALON_AUTO_KEY_, request.enabled ? "ON" : "OFF");
      return salonChatworkSettings_();
    });
  } catch (_) { throw new Error("保存結果を確認できません。設定を再読み込みしてください。"); }
}

// 過去の行に含まれる任意のエラー文字列をクライアントに渡さない。
function salonSendErrorLabel_(row) {
  if (row[8] === "送信済み") return "";
  if (row[8] === "送信中" || row[8] === "送信結果要確認") return "再送せずマイチャットを確認してください。";
  var error = String(row[11]);
  var match = error.match(/設定不備|送信先不一致|認証失敗|権限不足|送信制限|通信失敗|リクエスト不正|日報または送信設定が変わりました/);
  return match ? match[0] : "送信先と設定を確認してください。";
}

// 引数なしは一覧。管理ID指定時だけ保存済みの送信本文を返す。
function getChatworkHistory(request) {
  var detail = request != null;
  if (detail && (Object.keys(request).join() !== "id" || typeof request.id !== "string" || !request.id)) {
    throw new Error("送信管理IDを確認してください。");
  }
  try {
    var ledger = salonSendRows_(salonDailyTarget_().ss);
    if (ledger.error) throw new Error(ledger.error);
    var rows = ledger.rows;
    var result = [];
    for (var i = rows.length - 1; i >= 0; i--) {
      var row = rows[i];
      if (!row[0] || (detail && row[0] !== request.id)) continue;
      var item = { id: row[0], date: row[1], time: row[9] || row[2], destination: salonRoomLabel_(row[3]),
        mode: row[4], edition: row[5], status: row[8] };
      if (detail) {
        item.body = row[6];
        item.error = salonSendErrorLabel_(row);
        return item;
      }
      result.push(item);
    }
    // 同秒の記録はシートへの追記が新しい行を先にする。
    if (!detail) return result.sort(function (a, b) { return b.time.localeCompare(a.time); });
  } catch (_) { throw new Error("送信履歴を取得できませんでした。"); }
  throw new Error("該当する送信履歴がありません。");
}
