/**
 * 電子邀請函回函收件程式（貼到 Google 試算表 → 擴充功能 → Apps Script）
 * 同一支程式可收多個活動，用 event 參數區分；每個活動寫進自己的工作表。
 *   - 沒帶 event（舊的諾貝爾講座邀請函）→ 工作表「回函」
 *   - event=dinner1216（12/16 UCSD–NCHU 晚宴）→ 工作表「回函-1216晚宴」
 * 同一姓名再送一次，會更新原本那一列（以最新回覆為準）
 * 網址加 ?action=stats（及 &event=...）會回傳出席統計與名單
 */

var EVENTS = {
  nobel: {
    sheet: '回函',
    header: ['最後回覆時間', '姓名', '單位', '參加諾貝爾得主講座', '參加諾貝爾得主歡迎晚宴', '回覆次數'],
    row: function (p) {
      return [p.lecture === '參加' ? '參加' : '不克參加', p.dinner === '參加' ? '參加' : '不克參加'];
    }
  },
  dinner1216: {
    sheet: '回函-1216晚宴',
    header: ['最後回覆時間', '姓名', '單位', '出席晚宴', '飲食', '回覆次數'],
    row: function (p) {
      var go = p.dinner === '參加' ? '參加' : '不克參加';
      var meal = go === '參加' ? (p.meal === '素食' ? '素食' : '葷食') : '';
      return [go, meal];
    }
  }
};

function cfg_(p) {
  var key = String((p && p.event) || 'nobel');
  return { key: key, c: EVENTS[key] || EVENTS.nobel };
}

function sheet_(c) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(c.sheet);
  if (!sh) sh = ss.insertSheet(c.sheet);
  sh.getRange(1, 1, 1, c.header.length).setValues([c.header]);
  sh.setFrozenRows(1);
  return sh;
}

function doPost(e) {
  var p = (e && e.parameter) || {};
  var c = cfg_(p).c;
  var name = String(p.name || '').trim().slice(0, 60);
  var unit = String(p.unit || '').trim().slice(0, 80);
  if (!name) return json_({ ok: false, error: 'name required' });
  var ans = c.row(p);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_(c);
    var now = new Date();
    var last = sh.getLastRow();
    if (last > 1) {
      var names = sh.getRange(2, 2, last - 1, 1).getValues();
      for (var i = 0; i < names.length; i++) {
        if (String(names[i][0]).trim() === name) {
          var r = i + 2;
          var count = Number(sh.getRange(r, 6).getValue()) || 1;
          sh.getRange(r, 1, 1, 6).setValues([[now, name, unit, ans[0], ans[1], count + 1]]);
          return json_({ ok: true, updated: true });
        }
      }
    }
    sh.appendRow([now, name, unit, ans[0], ans[1], 1]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var k = cfg_(p);
  var sh = sheet_(k.c);
  var last = sh.getLastRow();
  var rows = last > 1 ? sh.getRange(2, 1, last - 1, 5).getValues() : [];
  rows = rows.filter(function (r) { return String(r[1]).trim() !== ''; });
  function label(r) { var u = String(r[2]).trim(); return u ? String(r[1]).trim() + '（' + u + '）' : String(r[1]).trim(); }

  if (k.key === 'dinner1216') {
    var d = { event: 'dinner1216', total: rows.length, attend: 0, meat: 0, veg: 0, declined: 0,
              attendNames: [], vegNames: [], declinedNames: [], updated: new Date().toISOString() };
    rows.forEach(function (r) {
      if (r[3] === '參加') {
        d.attend++; d.attendNames.push(label(r));
        if (r[4] === '素食') { d.veg++; d.vegNames.push(label(r)); } else d.meat++;
      } else { d.declined++; d.declinedNames.push(label(r)); }
    });
    return json_(d);
  }

  var s = { event: 'nobel', total: rows.length, lecture: 0, dinner: 0, both: 0, neither: 0,
            lectureNames: [], dinnerNames: [], declinedNames: [], updated: new Date().toISOString() };
  rows.forEach(function (r) {
    var l = r[3] === '參加', dd = r[4] === '參加';
    if (l) { s.lecture++; s.lectureNames.push(label(r)); }
    if (dd) { s.dinner++; s.dinnerNames.push(label(r)); }
    if (l && dd) s.both++;
    if (!l && !dd) { s.neither++; s.declinedNames.push(label(r)); }
  });
  return json_(s);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
