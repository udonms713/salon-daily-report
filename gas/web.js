/* 本部Webアプリ。保存済みプレビューの読取と指定日の再集計。 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Headquarters")
    .setTitle("本部向け日報プレビュー")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function salonWebGeneratedAt_(value) {
  if (Object.prototype.toString.call(value) === "[object Date]") {
    if (!Number.isFinite(value.getTime())) return "";
    return Utilities.formatDate(value, SalonSheetAdapter.TIME_ZONE, "yyyy-MM-dd HH:mm:ss");
  }
  if (typeof value !== "string") return "";
  var match = value.match(/^(\d{4}-\d{2}-\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
  if (!match || Number(match[2]) > 23 || Number(match[3]) > 59 || Number(match[4]) > 59) return "";
  try { SalonDailyReport.validateBusinessDate(match[1]); } catch (error) { return ""; }
  return value;
}

/** Web画面から呼ぶ読取専用入口。Date等を返さず、JSON転送可能な値だけを返す。 */
function salonReadHeadquartersPreview_(target, room, ledger) {
      // C4/C5/C6/B8を1回の読取で取得する。書込側と同じロックを使う。
      var master=salonMaster_();
      var values = target.preview.getRange("B4:C8").getValues();
      var result = { label:master.config.label(SalonSheetAdapter.businessDateFromCell(new Date())), businessDate: "", yesterday: SalonDailyReport.getYesterdayInJapan(),
        snapshot: salonWebSnapshot_(values),
        status: typeof values[1][1] === "string" ? values[1][1] : "状態不明",
        generatedAt: "", report: "", canCopy: false, warning: "", message: "" };
      if (!master.config.all.length) {
        result.businessDate=result.yesterday;
        result.status="店舗未登録"; result.message="店舗管理で最初の店舗を登録してください。";
        return result;
      }
      if (values[3][1] === true) {
        result.status = "日付変更・再集計待ち";
        result.message = "スプレッドシートの再集計待ちです。処理後に再読み込みしてください。";
      }
      try { result.businessDate = SalonSheetAdapter.businessDateFromCell(values[0][1]); }
      catch (error) {
        result.status = "対象日不一致";
        result.message = "対象営業日が空欄または不正です。本部報告プレビューのC4を確認してください。";
        return result;
      }
      if (result.businessDate !== result.yesterday) {
        result.warning = "対象営業日は日本時間の前日（" + result.yesterday + "）ではありません。日付を確認してください。";
      }
      if (["生成済み（自動集計）", "生成済み（手動再集計）"].indexOf(result.status) === -1) {
        result.message = "集計が正常に完了していないため、報告文を表示・コピーできません。状態を確認してから再読み込みしてください。";
        return result;
      }
      var report = values[4][0];
      var lines = typeof report === "string" ? report.split(/\r\n|\n|\r/) : [];
      var label = master.config.label(result.businessDate);
      result.label=label;
      var savedVersion=master.props.getProperty("salon.previewMaster");
      if ((savedVersion && savedVersion!==master.version) || lines[0] !== (label ? label+" " : "")+"日報集計" || lines[1] !== "対象日：" + result.businessDate) {
        result.status = "対象日不一致";
        result.message = "対象営業日と報告文の日付が一致しないか、報告文を確認できません。シートで再集計してください。";
        return result;
      }
      var generatedAt = salonWebGeneratedAt_(values[2][1]);
      if (!generatedAt) {
        result.status = "集計状態の確認が必要";
        result.message = "生成日時を確認できないため、報告文を表示・コピーできません。シートで再集計してください。";
        return result;
      }
      result.generatedAt = generatedAt;
      result.report = report; // 改行・空白を含めてシートの全文をそのまま渡す。
      result.canCopy = true;
      try {
        if (!salonStoresOn_(result.businessDate).length) {
          result.chatwork={status:"対象店舗なし",canSend:false};
          return result;
        }
        result.chatwork = salonSendStatus_(target.ss, result, room, ledger);
      } catch (_) {
        result.chatwork = { status: "送信履歴要確認", canSend: false };
      }
      return result;
}

// 同じロック下で読んだC4/C5/C6/B8を比較する。認証用の秘密値ではなく更新競合の検知用。
function salonWebSnapshot_(values) {
  var state = [values[0][1], values[1][1], values[2][1], values[3][1], values[4][0],
    PropertiesService.getScriptProperties().getProperty(SALON_KEYS_.previewVersion)];
  return salonDigest_(state);
}

function salonDigest_(state) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(state), Utilities.Charset.UTF_8)
    .map(function (byte) { return ("0" + (byte & 255).toString(16)).slice(-2); }).join("");
}

/** 保存済み結果の読取だけ。集計・書込は行わない。 */
function getHeadquartersPreview() {
  try {
    return salonWithLock_(function () { return salonReadHeadquartersPreview_(salonDailyTarget_()); });
  } catch (error) {
    throw new Error("プレビューを取得できませんでした。時間をおいて再読み込みしてください。");
  }
}

/** Webからの再集計専用。対象・モード・保存先はサーバー側で固定する。 */
function recalculateHeadquartersReport(request) {
  if (!request || Object.prototype.toString.call(request) !== "[object Object]" ||
      Object.keys(request).sort().join(",") !== "businessDate,snapshot" ||
      typeof request.snapshot !== "string" || !/^[a-f0-9]{64}$/.test(request.snapshot)) {
    throw new Error("再集計の指定を確認できません。再読み込みしてから操作してください。");
  }
  SalonDailyReport.validateBusinessDate(request.businessDate);
  var conflict = "別の操作で集計情報が更新されました。再読み込みしてから操作してください。";
  try {
    return salonWithLock_(function () {
      var target = salonDailyTarget_();
      var before = target.preview.getRange("B4:C8").getValues();
      if (before[3][1] === true || salonWebSnapshot_(before) !== request.snapshot) throw new Error(conflict);
      var environment = salonEnvironment_();
      if (salonWebSnapshot_(target.preview.getRange("B4:C8").getValues()) !== request.snapshot) throw new Error(conflict);
      salonPreview_(environment, request.businessDate, "手動再集計");
      return salonReadHeadquartersPreview_(target);
    });
  } catch (error) {
    if (error.message === conflict) throw new Error(conflict);
    throw new Error("再集計できませんでした。状態を確認するため再読み込みしてください。自動で再送は行いません。");
  }
}
