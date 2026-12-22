/* 実シート・実フォームの動作検証。保守・検証版だけに含める。 */


/** Google上の実シートに4ケースを置き、getValues()経由で既存期待文と照合する。 */
function verifySheetScenarios() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    var results = [];
    SalonVerificationCases.forEach(function (scenario) {
      var name = "検証_ケース" + scenario.number;
      var sheet = environment.ss.getSheetByName(name) || environment.ss.insertSheet(name);
      if (sheet.getFormUrl()) throw new Error("回答先シートを検証データで上書きしません。");
      if (sheet.getLastRow() === 0) {
        var rows = [SalonSheetVerification.headers()].concat(scenario.rows.map(function (row) {
          return row.map(function (cell) { return cell && cell.date ? new Date(cell.date) : cell; });
        }));
        sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
        sheet.getRange(2, 1, rows.length - 1, 1).setNumberFormat("yyyy-MM-dd HH:mm:ss");
        sheet.getRange(2, 3, rows.length - 1, 1).setNumberFormat("yyyy-MM-dd");
        sheet.setFrozenRows(1);
      }
      // 既存の検証データも書き換えず読み直す。差異があれば失敗する。
      var values = sheet.getDataRange().getValues();
      if (values.length !== scenario.rows.length + 1) throw new Error(name + "の回答行数が一致しません。");
      var output = SalonSheetVerification.previewFromRows(values, {
        stores: SalonDemo.stores, label:SalonDemo.label, sheetId: sheet.getSheetId(), targetDate: scenario.targetDate
      });
      if (output.message + "\n" !== scenario.expectedReport) throw new Error(name + "の報告文が既存期待値と一致しません。");
      results.push({ caseNumber: scenario.number, matched: true, message: output.message });
      console.log("ケース" + scenario.number + "：実シート読込・既存期待文と全文一致\n" + output.message);
    });
    return results;
  });
}


/** 実フォームの送信確認用URLを作る。回答自体は送信せず、履歴も消さない。 */
function prepareSmokeTest() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    var smoke = { date: SalonDailyReport.getYesterdayInJapan(),
      marker: "動作確認 " + Utilities.getUuid() };
    var ids = JSON.parse(environment.properties.getProperty(SALON_KEYS_.items));
    var response = environment.form.createResponse();
    SalonAccounts.FORM_FIELDS.forEach(function (field) {
      var item = environment.form.getItemById(Number(ids[field.key]));
      var answer;
      if (field.kind === "DATE") answer = item.asDateItem().createResponse(new Date(smoke.date + "T12:00:00+09:00"));
      else if (field.kind === "TEXT") answer = item.asTextItem().createResponse("0");
      else answer = item.asParagraphTextItem().createResponse(smoke.marker);
      response.withItemResponse(answer);
    });
    environment.properties.setProperty(SALON_KEYS_.smoke, JSON.stringify(smoke));
    var url = response.toPrefilledUrl();
    console.log("実機確認用です。店舗アカウントに自分のメールを登録してから、このURLで送信しverifySmokeTestを実行してください。\n" + url);
    return url;
  });
}


/** 実フォーム回答がシートに入り、最新回答としてプレビューに出たことを照合する。 */
function verifySmokeTest() {
  return salonWithLock_(function () {
    var environment = salonEnvironment_();
    var saved = environment.properties.getProperty(SALON_KEYS_.smoke);
    if (!saved) throw new Error("先にprepareSmokeTestを実行してください。");
    var smoke = JSON.parse(saved);
    var records = SalonAccounts.savedRowsToSubmissions(environment.saved.getDataRange().getValues(), salonMaster_().config.all);
    var found = records.filter(function (record) {
      return record.businessDate === smoke.date && record.notes === smoke.marker;
    });
    if (!found.length) throw new Error("照合済みの検証回答がまだシートにありません。日報保存の要確認・トリガーの実行結果と反映待ちを確認してください。");
    if (found.some(function (record) { return record.salesYen !== 0 || record.visitors !== 0 || record.sameDayCancellations !== 0; })) {
      throw new Error("検証回答の数値が0ではありません。");
    }
    var output = salonPreview_(environment, smoke.date);
    if (!output.result.selectedSubmissions.some(function (record) { return record.notes === smoke.marker; }) ||
        output.message.indexOf(smoke.marker) === -1) throw new Error("検証回答が最新回答としてプレビューに採用されていません。");
    console.log("実フォーム回答 → 回答シート → プレビューへの反映を確認しました。");
    return output.message;
  });
}
