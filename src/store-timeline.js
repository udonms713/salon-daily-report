/* 店舗の変更履歴を営業日ごとの状態に変換する。Node、Web、GASで共用。 */
var StoreTimeline = (function () {
  "use strict";
  function businessDay(value) {
    if (typeof value !== "string" || !/^\d{4}-\d\d-\d\d$/.test(value) || value.startsWith("0000") ||
        !Number.isFinite(Date.parse(value)) || new Date(value).toISOString().slice(0,10) !== value) {
      throw Error("実在する適用日を指定してください。");
    }
    return value;
  }

  function displayName(value) {
    if (typeof value !== "string" || !value.trim() || value !== value.trim() ||
        /^[=+@'−-]|[\x00-\x1f\x7f-\x9f\u00ad\u061c\u180e\u200b-\u200f\u2028-\u202e\u2060-\u206f\ufeff<>\[\]]/u.test(value.normalize("NFKC"))) {
      throw Error("名称の空白、制御文字、記号、数式の開始文字を確認してください。");
    }
    return value;
  }

  function compileTimeline(rows) {
    var byId = new Map(), owners = new Map(), titles = [];
    rows.forEach(function (row) {
      if (!Array.isArray(row) || row.length !== 5 || row.some(function (v) { return typeof v !== "string"; })) throw Error("店舗履歴の形式が不正です。");
      var id = row[0], name = displayName(row[1]), action = row[2], date = businessDay(row[3]), time = row[4];
      if (!Number.isFinite(Date.parse(time))) throw Error("登録日時を確認してください。");
      if (action === "title") {
        if (id || (titles.length && date < titles[titles.length-1].date)) throw Error("表示名の適用日が前回より前です。");
        titles.push({date:date,name:name});
        return;
      }
      var store = byId.get(id);
      if (!/^[a-zA-Z0-9][a-zA-Z0-9_-]*$/.test(id)) throw Error("店舗IDを確認してください。");
      if (action === "add") {
        if (store) throw Error("登録済みの店舗です。");
        store = {id:id, events:[], registered:time, start:date, original:name};
        byId.set(id,store);
      } else {
        if (!store || !["rename","stop","resume"].includes(action)) throw Error("対象店舗または操作が不正です。");
        if (date < store.last || (action !== "rename" && date <= store.since)) throw Error("直近の適用日と営業期間を確認してください。");
        if (action === "rename" ? name === store.name : name !== store.name || (action === "stop") !== store.active) {
          throw Error("変更前後の名称または営業状態が不正です。");
        }
      }
      var key = name.normalize("NFKC").toLowerCase().replace(/\s/g,"");
      if (owners.has(key) && owners.get(key) !== id) throw Error("過去または現在の店舗名と重複しています。");
      owners.set(key,id);
      if (action !== "rename") {
        store.active = action !== "stop";
        store.since = date;
      }
      store.last = date;
      store.updated = time;
      store.name = name;
      store.events.push({date:date,action:action,name:name,active:store.active});
    });
    var all = Array.from(byId.values());
    function effective(list,date) {
      for (var i=list.length-1;i>=0;i--) if (list[i].date<=date) return list[i];
    }
    return {
      all:all, titles:titles,
      at:function (id,date) { var s=byId.get(id); return s && effective(s.events,date); },
      label:function (date) { var t=effective(titles,date); return t ? t.name : ""; },
      stores:function (date) {
        businessDay(date);
        var stores=[];
        all.forEach(function (s) {
          var e=effective(s.events,date);
          if (e && e.active) stores.push({id:s.id,name:e.name});
        });
        return stores;
      }
    };
  }
  // 全店に同じ接頭語がある場合だけ短縮する。個別名称中の空白は保持する。
  function shortName(store,stores) {
    var match=/^\S+\s+/.exec(store.name);
    if (!match || stores.length<2 || !stores.every(function(s){return s.name.startsWith(match[0]);})) return store.name;
    return store.name.slice(match[0].length);
  }
  return {compile:compileTimeline, date:businessDay, name:displayName, shortName:shortName};
})();
if (typeof module === "object" && module.exports) module.exports = StoreTimeline;
