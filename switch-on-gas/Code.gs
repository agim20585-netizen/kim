/**
 * SWITCH-ON 앱 서버 (Google Apps Script)
 * - 학생: 로그인 없이 기록 → 이 스프레드시트의 'db' 시트에 바로 저장
 * - 교사: 같은 주소에서 '🔒 교사용' → 비밀번호(숫자 4자리)로 열기
 * 설치 방법은 README.md(설치 안내)를 보세요.
 */
var SHEET = 'db';
var COLS = ['key', 'coll', 'date', 'sid', 'json', 'updated'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SWITCH-ON')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* ---------- storage ---------- */
function sh_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange(1, 1, 1000, COLS.length).setNumberFormat('@');
    s.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    s.setFrozenRows(1);
  }
  return s;
}
function rows_() {
  var s = sh_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, COLS.length).getValues();
}
function find_(key) {
  return sh_().getRange('A:A').createTextFinder(key).matchEntireCell(true).findNext();
}
function get_(coll, id) {
  var f = find_(coll + '/' + id);
  if (!f) return null;
  try { return JSON.parse(sh_().getRange(f.getRow(), 5).getValue()); } catch (e) { return null; }
}
function put_(coll, id, obj) {
  var s = sh_(), key = coll + '/' + id;
  var row = [key, coll, String(obj && obj.date || ''), String(obj && obj.sid || ''), JSON.stringify(obj), new Date().toISOString()];
  var f = find_(key);
  var r = f ? f.getRow() : s.getLastRow() + 1;
  var rg = s.getRange(r, 1, 1, COLS.length);
  rg.setNumberFormat('@');
  rg.setValues([row]);
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* 같은 날 기록을 여러 번 보내도(여러 기기 · 재전송) 사건이 사라지거나 두 번 들어가지 않게 합칩니다. */
function evKeys_(list) {
  var cnt = {}, out = [];
  (list || []).forEach(function (e) {
    var k = JSON.stringify(e);
    cnt[k] = (cnt[k] || 0) + 1;
    out.push([k + '#' + cnt[k], e]);
  });
  return out;
}
function mergeDay_(srv, cli) {
  if (!srv) return cli;
  var seen = {}, ev = [];
  evKeys_(srv.ev).concat(evKeys_(cli.ev)).forEach(function (p) {
    if (!seen[p[0]]) { seen[p[0]] = 1; ev.push(p[1]); }
  });
  ev.sort(function (a, b) { return String(a.t || '') < String(b.t || '') ? -1 : String(a.t || '') > String(b.t || '') ? 1 : 0; });
  var r = {};
  Object.keys(srv).forEach(function (k) { r[k] = srv[k]; });
  Object.keys(cli).forEach(function (k) { r[k] = cli[k]; });
  r.ev = ev;
  return r;
}
function okDay_(doc) {
  return doc && /^\d{4}-\d{2}-\d{2}$/.test(doc.date || '') && /^[A-Z]$/.test(doc.sid || '') && Array.isArray(doc.ev || []);
}

/* ---------- 학생용 (로그인 없음) ---------- */
function api_status() {
  return {
    hasPin: !!PropertiesService.getScriptProperties().getProperty('pin'),
    settings: get_('class', 'settings'),
    url: ScriptApp.getService().getUrl()
  };
}
function api_student(sid, from) {
  var out = { settings: get_('class', 'settings'), days: {} };
  rows_().forEach(function (r) {
    if (r[1] === 'days' && r[3] === sid && String(r[2]) >= from) {
      try { out.days[String(r[0]).slice(5)] = JSON.parse(r[4]); } catch (e) {}
    }
  });
  return out;
}
function api_saveDay(doc) {
  if (!okDay_(doc)) throw new Error('BAD_DOC');
  if (JSON.stringify(doc).length > 40000) throw new Error('TOO_BIG');
  return withLock_(function () {
    var id = doc.date + '_' + doc.sid;
    var m = mergeDay_(get_('days', id), doc);
    put_('days', id, m);
    return m;
  });
}
function api_praise(toSid, fromSid, msg, date, t) {
  if (!/^[A-Z]$/.test(toSid) || !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('BAD');
  return withLock_(function () {
    var id = date + '_' + toSid;
    var d = get_('days', id) || { date: date, sid: toSid, ev: [], sched: [], check: null, task: null };
    d.ev = d.ev || [];
    d.ev.push({ t: String(t || ''), type: 'praiseIn', from: String(fromSid || '').slice(0, 1), msg: String(msg || '').slice(0, 40) });
    put_('days', id, d);
    return true;
  });
}

/* ---------- 교사용 (비밀번호) ---------- */
function hash_(pin) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'switch-on:' + pin, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}
function token_() {
  var t = Utilities.getUuid();
  CacheService.getScriptCache().put('t_' + t, '1', 21600);
  return t;
}
function auth_(t) {
  if (!t || !CacheService.getScriptCache().get('t_' + t)) throw new Error('AUTH');
}
function api_setPin(pin) {
  if (!/^\d{4}$/.test(pin)) throw new Error('BAD_PIN');
  return withLock_(function () {
    var p = PropertiesService.getScriptProperties();
    if (p.getProperty('pin')) throw new Error('EXISTS');
    p.setProperty('pin', hash_(pin));
    return token_();
  });
}
function api_login(pin) {
  var c = CacheService.getScriptCache();
  var fails = +(c.get('fails') || 0);
  if (fails >= 10) throw new Error('LOCKED');
  if (hash_(String(pin)) === PropertiesService.getScriptProperties().getProperty('pin')) {
    c.remove('fails');
    return token_();
  }
  c.put('fails', String(fails + 1), 600);
  return null;
}
function api_resetPin(t) {
  auth_(t);
  PropertiesService.getScriptProperties().deleteProperty('pin');
  return true;
}
function api_teacher(t, from) {
  auth_(t);
  var out = { settings: get_('class', 'settings'), days: {}, obs: {}, rep: {}, url: ScriptApp.getService().getUrl() };
  rows_().forEach(function (r) {
    var key = String(r[0]), coll = r[1], v;
    try { v = JSON.parse(r[4]); } catch (e) { return; }
    if ((coll === 'days' || coll === 'obs') && String(r[2]) >= from) out[coll][key.slice(coll.length + 1)] = v;
    else if (coll === 'reports') out.rep[key.slice(8)] = v;
  });
  return out;
}
function api_put(t, coll, id, obj) {
  auth_(t);
  if (['days', 'obs', 'reports', 'class'].indexOf(coll) < 0) throw new Error('BAD_COLL');
  if (coll === 'class' && id !== 'settings') throw new Error('BAD_ID');
  if (!/^[\w\-.:]{1,120}$/.test(id)) throw new Error('BAD_ID');
  return withLock_(function () { put_(coll, id, obj); return true; });
}
