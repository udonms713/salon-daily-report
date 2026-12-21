// 保守版専用。既存の固定文テストと送信済み状態の互換性を維持する。
function sendChatworkTest_() {
  if (arguments.length) return "GASエディタから引数なしで手動実行してください。";
  var result;
  try {
    result = salonWithLock_(function () {
      var props = PropertiesService.getScriptProperties();
      var key = "salon.chatworkTestStatus";
      var status = props.getProperty(key);
      if (status === "sent") return "テスト送信済みです。再送しません。";
      if (status !== null) return "前回の送信結果不明。再送せずマイチャットを確認してください。";

      var config = salonChatworkConfig_();
      if (config.error) return config.error;
      var error = salonCheckMyChat_(config);
      if (error) return error;

      var text = "【サロン日報システム】\nChatwork連携のテスト送信です。\nGoogle Apps Scriptから送信しています。\n送信日時：" +
        Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss");
      // POST後のタイムアウト・実行中断でも次回の送信を止める。
      props.setProperty(key, "pending");
      var post = salonSendChatworkMessage_(config.token, config.room, text);
      if (post.refused) {
        props.deleteProperty(key);
        return "テスト送信時の" + post.error;
      }
      if (!post.messageId) {
        return (post.error || "メッセージIDを確認できません。") +
          "送信結果不明のため再送しません。マイチャットを確認してください。";
      }
      try {
        props.setProperty(key, "sent");
      } catch (_) {
        return "テスト送信成功。送信済みの記録に失敗しました。再送しないでください。";
      }
      return "テスト送信成功。マイチャットへの送信を確認しました。";
    });
  } catch (_) {
    result = "ロック取得または送信状態の管理に失敗しました。再送せず状態を確認してください。";
  }
  console.log(result);
  return result;
}
