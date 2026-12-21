// 認証情報はサーバー内でのみ使用する。Webの戻り値には含めない。
function salonChatworkConfig_() {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty("CHATWORK_API_TOKEN");
  var room = props.getProperty("CHATWORK_ROOM_ID");
  if (!room) return { error: "設定不備。ルームIDが未設定です。" };
  if (!/^[1-9][0-9]*$/.test(room) || !Number.isSafeInteger(Number(room))) return { error: "設定不備。ルームIDが不正です。" };
  if (!token || /\s/.test(token)) return { room: room, error: "設定不備。APIトークンが未設定または不正です。" };
  return { token: token, room: room };
}

function salonCheckMyChat_(config) {
  var me = salonChatworkRequest_(config.token);
  if (me.error) return "本人確認時の" + me.error;
  if (!me.data || !Number.isSafeInteger(me.data.room_id) || me.data.room_id < 1) {
    return "本人のマイチャットを確認できません。送信しません。";
  }
  if (String(me.data.room_id) !== config.room) return "送信先不一致。本人のマイチャットと一致しません。送信を中止しました。";
  return "";
}

// 送信先の方針と一回限りの制御は呼び出し元が担当する。
function salonSendChatworkMessage_(token, room, text) {
  if (typeof text !== "string" || !text) return { error: "送信文が未設定です。" };
  var response = salonChatworkRequest_(token, room, text);
  if (response.error) return response;
  var id = response.data && response.data.message_id;
  return { messageId: typeof id === "string" && /^[1-9][0-9]*$/.test(id) ? id : null };
}

function salonChatworkRequest_(token, room, text) {
  if (!token) return { error: "APIトークンが未設定です。" };
  var path = "/me";
  var options = {
    method: text === undefined ? "get" : "post",
    headers: { "x-chatworktoken": token },
    followRedirects: false,
    muteHttpExceptions: true
  };
  if (options.method === "post") {
    if (!/^[1-9][0-9]*$/.test(room)) return { error: "ルームIDが不正です。" };
    path = "/rooms/" + room + "/messages";
    options.contentType = "application/x-www-form-urlencoded";
    options.payload = "body=" + encodeURIComponent(text);
  }
  // 応答本文・例外には機密情報が含まれ得る。既知の拒否だけを確定扱いにする。
  try {
    var response = UrlFetchApp.fetch("https://api.chatwork.com/v2" + path, options);
    var code = response.getResponseCode();
    if (code === 200) return { data: JSON.parse(response.getContentText()) };
    var refusal = {
      400: "リクエスト不正", 401: "認証失敗", 403: "権限不足", 429: "送信制限"
    }[code];
    if (refusal) return { refused: true, error: refusal + "（HTTP " + code + "）。" };
  } catch (_) {
    // 通信例外・不正なJSONから送信の成否は推定しない。
  }
  return { error: "通信失敗または応答異常です。" };
}
