/**
 * 結頭份歌仔戲小旅行｜成績回傳（Google Apps Script）
 * 綁定在「成績試算表」上：擴充功能 → Apps Script → 貼上本檔 → 執行 setup() → 部署為網頁應用程式
 */
// 試算表 ID：獨立專案請填入；綁定在試算表內的專案可留空
const SS_ID = '1JH7eha1kuyvWu-550fhoe-Bdkzk2FgUxzfH7vJqfjlE';
function ss_() { return SS_ID ? SpreadsheetApp.openById(SS_ID) : SpreadsheetApp.getActive(); }
const SHEET = '成績';
const HEAD = ['學校/班級','玩家代號','暱稱','第1站','第2站','第3站','第4站','第5站','第6站','第7站','第8站','總星數','完成站數','首次時間','最後更新','第2站速度','第6站速度','速度加分','總分'];
const SPD_COL = { 2: 16, 6: 17 };   // 反應類關卡的速度加分欄位（0～10）

/** 第一次使用：建立工作表、欄位與班級統計。班級代碼請到「專案設定 → 指令碼屬性」把 PASSCODE 改成你要的。 */
function setup() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f3e3c3');
  sh.getRange('A:A').setNumberFormat('@');            // 班級一律當文字，避免 0301 變 301
  sh.setFrozenRows(1);
  sh.getRange('N:O').setNumberFormat('yyyy/MM/dd HH:mm');

  let st = ss.getSheetByName('班級統計') || ss.insertSheet('班級統計');
  st.clear();
  st.getRange('A1').setFormula(
    "=QUERY('" + SHEET + "'!A2:S,\"select Col1, count(Col2), avg(Col19), max(Col19), avg(Col13) " +
    "where Col1 is not null group by Col1 order by Col1 " +
    "label count(Col2) '人數', avg(Col19) '平均總分', max(Col19) '最高總分', avg(Col13) '平均完成站數'\",1)");
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PASSCODE')) props.setProperty('PASSCODE', 'kuahi2026');
  Logger.log('完成。目前班級代碼：' + props.getProperty('PASSCODE'));
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function codes_() {
  return (PropertiesService.getScriptProperties().getProperty('PASSCODE') || '')
    .split(',').map(function (s) { return s.trim(); }).filter(String);
}
function okCode_(c) { return codes_().indexOf(String(c || '').trim()) >= 0; }
function validId_(cls, pid) {
  return String(cls).length <= 12 && /^[0-9a-z]{6,12}$/.test(pid);
}
function findRow_(sh, pid) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const v = sh.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][1]) === pid) return i + 2;
  }
  return -1;
}


/** 排行榜：給大螢幕用。只回傳學校/班級（選填）、暱稱、星數。 */
function rank_() {
  const sh = ss_().getSheetByName(SHEET);
  const last = sh.getLastRow();
  if (last < 2) return { ok: true, players: [], classes: [], ts: Date.now() };
  const v = sh.getRange(2, 1, last - 1, 17).getValues();
  const players = [], by = {};
  v.forEach(function (r) {
    const total = Number(r[11]) || 0, done = Number(r[12]) || 0, bonus = (Number(r[15]) || 0) + (Number(r[16]) || 0) + (done >= 8 ? 10 : 0), score = total * 10 + bonus;
    if (!r[2]) return;
    players.push({ cls: String(r[0]), nick: String(r[2]), total: total, done: done, bonus: bonus, score: score, t: r[14] ? new Date(r[14]).getTime() : 0 });
    if (r[0]) { const c = by[r[0]] || (by[r[0]] = { cls: String(r[0]), n: 0, sum: 0 }); c.n++; c.sum += score; }
  });
  players.sort(function (a, b) { return b.score - a.score || b.done - a.done || a.t - b.t; });
  const classes = Object.keys(by).map(function (k) {
    const c = by[k]; return { cls: c.cls, n: c.n, avg: Math.round(c.sum / c.n * 10) / 10, sum: c.sum };
  }).sort(function (a, b) { return b.avg - a.avg; });
  return { ok: true, players: players.slice(0, 30), classes: classes, count: players.length, ts: Date.now() };
}

/** 登入檢查：回傳這位同學已記錄的各站星數，讓他換裝置也能接著玩。 */
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.a === 'rank') return okCode_(q.code) ? json_(rank_()) : json_({ ok: false, err: 'code' });
  if (q.a !== 'check') return json_({ ok: true, hello: 'kuahi score server' });
  if (!okCode_(q.code)) return json_({ ok: false, err: 'code' });
  const cls = String(q.cls || '').trim(), pid = String(q.no || '').trim();
  if (!validId_(cls, pid)) return json_({ ok: false, err: 'fmt' });
  const sh = ss_().getSheetByName(SHEET);
  const row = findRow_(sh, pid);
  const stars = {};
  if (row > 0) {
    const v = sh.getRange(row, 4, 1, 8).getValues()[0];
    for (var i = 0; i < 8; i++) if (Number(v[i]) > 0) stars[i + 1] = Number(v[i]);
  }
  const spd = {};
  if (row > 0) { const w = sh.getRange(row, 16, 1, 2).getValues()[0]; if (Number(w[0]) > 0) spd[2] = Number(w[0]); if (Number(w[1]) > 0) spd[6] = Number(w[1]); }
  return json_({ ok: true, stars: stars, spd: spd });
}

/** 收成績：每站結束時由遊戲送來。每人每站只保留最高星數。 */
function doPost(e) {
  var rec;
  try { rec = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, err: 'fmt' }); }
  if (!okCode_(rec.code)) return json_({ ok: false, err: 'code' });
  const cls = String(rec.cls || '').trim(), pid = String(rec.no || '').trim();
  const nick = String(rec.nick || '').trim().slice(0, 8);
  const ch = Number(rec.ch), stars = Number(rec.stars);
  if (!validId_(cls, pid) || !nick || !(ch >= 1 && ch <= 8 && Math.floor(ch) === ch) || !(stars >= 0 && stars <= 3 && Math.floor(stars) === stars))
    return json_({ ok: false, err: 'fmt' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEET);
    var row = findRow_(sh, pid);
    const now = new Date();
    if (row < 0) {
      row = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(row, 1, 1, 3).setNumberFormat('@').setValues([[cls, pid, nick]]);
      sh.getRange(row, 14).setValue(now);
    } else {
      sh.getRange(row, 1).setNumberFormat('@').setValue(cls);
      sh.getRange(row, 3).setValue(nick);
    }
    const cur = Number(sh.getRange(row, 3 + ch).getValue()) || 0;
    const first = !(cur > 0);                       // 只收「第一次」成績，重玩視為練習
    if (first) sh.getRange(row, 3 + ch).setValue(stars);
    const v = sh.getRange(row, 4, 1, 8).getValues()[0].map(function (x) { return Number(x) || 0; });
    var sum = 0, cnt = 0;
    v.forEach(function (x) { sum += x; if (x > 0) cnt++; });
    sh.getRange(row, 12, 1, 2).setValues([[sum, cnt]]);
    const sp = Number(rec.sp);
    if (first && SPD_COL[ch] && sp >= 0 && sp <= 10) sh.getRange(row, SPD_COL[ch]).setValue(Math.round(sp));
    const bonus = (Number(sh.getRange(row, 16).getValue()) || 0) + (Number(sh.getRange(row, 17).getValue()) || 0) + (cnt >= 8 ? 10 : 0);   // 全破獎勵 +10
    sh.getRange(row, 18, 1, 2).setValues([[bonus, sum * 10 + bonus]]);
    sh.getRange(row, 15).setValue(now);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
