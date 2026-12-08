/**
 * משכן שלום – שרת האפליקציה (Google Apps Script)
 * שומר את זמני התפילות, ההודעות ואישורי ההגעה בגיליון "משכן שלום - נתונים",
 * ושולח התראות פוש דרך OneSignal.
 */
const TZ = 'Asia/Jerusalem';
const SS = SpreadsheetApp.openById('1ZO2FWjVCN0sOavpSEUmquaZYSP9WyCMHttcvDBqO3LI');
const P = PropertiesService.getScriptProperties();
const APP_URL = 'https://davidkatz0406.github.io/mishkan-shalom/';
const LAT = 32.1306, LON = 34.9886;
const ONESIGNAL_APP_ID = '66452d5c-7df3-45ba-a2f9-fc30d157fad8'; // ציבורי. המפתח הסודי נשמר ב-Script Properties בשם ONESIGNAL_KEY

const DEFAULT_CFG = {parasha: '', candle: 20, prayers: [
  {id: 'shach',  name: 'שחרית',            days: [0,1,2,3,4,5], t: '06:00'},
  {id: 'minarv', name: 'מנחה וערבית',      days: [0,1,2,3,4],   rel: 'shkia', off: -15},
  {id: 'kabs',   name: 'מנחה וקבלת שבת',   days: [5],           rel: 'shkia', off: -10},
  {id: 'shachs', name: 'שחרית שבת',        days: [6],           t: '07:30'},
  {id: 'minhs',  name: 'מנחה שבת',         days: [6],           rel: 'shkia', off: -60},
  {id: 'arvms',  name: 'ערבית מוצאי שבת',  days: [6],           rel: 'tzeit', off: 0}
]};

/** הרץ פעם אחת מתוך העורך: יוצר גיליונות וקוד גבאי */
function setup() {
  sheet_('הגעה', ['מפתח', 'מכשיר', 'שם', 'כמות', 'עודכן']);
  sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן']);
  if (!P.getProperty('CFG')) P.setProperty('CFG', JSON.stringify(DEFAULT_CFG));
  if (!P.getProperty('PIN')) P.setProperty('PIN', '1234');
  Logger.log('מוכן. קוד הגבאי הנוכחי: ' + P.getProperty('PIN'));
}

/** הרץ פעם אחת מתוך העורך: בדיקת "חסרים למניין" כל 10 דקות */
function installTriggers() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'checkMinyan')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('checkMinyan').timeBased().everyMinutes(10).create();
  Logger.log('טריגר הותקן. מפתח OneSignal הוזן: ' + !!P.getProperty('ONESIGNAL_KEY'));
}

/** בדיקת שליחה ידנית מהעורך */
function testPush() {
  Logger.log(push_({all: true}, 'משכן שלום', 'בדיקת התראות – אפשר להתעלם'));
}

function sheet_(name, head) {
  let s = SS.getSheetByName(name);
  if (!s) { s = SS.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function clip_(v, n) { return String(v == null ? '' : v).slice(0, n); }
function cfg_() { return JSON.parse(P.getProperty('CFG') || 'null') || DEFAULT_CFG; }
function attRows_() { return sheet_('הגעה', ['מפתח', 'מכשיר', 'שם', 'כמות', 'עודכן']).getDataRange().getValues().slice(1); }

function snapshot_() {
  const t = today_();
  const ann = sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן']).getDataRange().getValues().slice(1)
    .map(r => ({id: String(r[0]), title: String(r[1]), body: String(r[2]), at: +r[3] || 0}))
    .sort((a, b) => b.at - a.at).slice(0, 30);
  const att = attRows_()
    .filter(r => String(r[0]).slice(0, 10) >= t && +r[3] > 0)
    .map(r => ({k: String(r[0]), d: String(r[1]), n: String(r[2]), c: +r[3]}));
  return {ok: true, cfg: cfg_(), ann, att};
}

function doGet() { return out_(snapshot_()); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');

    if (b.a === 'rsvp') {
      const k = clip_(b.k, 40), d = clip_(b.d, 30), n = clip_(b.n, 30), c = Math.max(0, Math.min(9, Math.floor(+b.c || 0)));
      if (!/^\d{4}-\d\d-\d\d\|[\w-]+$/.test(k) || !d) return out_({ok: false, err: 'bad'});
      const s = sheet_('הגעה', ['מפתח', 'מכשיר', 'שם', 'כמות', 'עודכן']);
      const rows = s.getDataRange().getValues();
      let before = 0;
      for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === k) before += +rows[i][3] || 0;
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === k && String(rows[i][1]) === d) s.deleteRow(i + 1);
      }
      if (c > 0) s.appendRow([k, d, n, c, new Date()]);
      cleanup_(s);
      const snap = snapshot_();
      const mine = snap.att.filter(r => r.k === k);
      const after = mine.reduce((x, r) => x + r.c, 0);
      if (before < 10 && after >= 10) {
        try {
          const pr = prayerByKey_(k);
          if (pr) push_({devices: mine.map(r => r.d)}, 'יש מניין! ✓', pr.name + ' ב-' + hm_(pr.ms) + ' – נתראה בבית הכנסת');
        } catch (err) { console.error(err); }
      }
      return out_(snap);
    }

    // מכאן: פעולות גבאי בלבד
    if (String(b.pin || '') !== String(P.getProperty('PIN'))) return out_({ok: false, err: 'pin'});

    if (b.a === 'check') return out_(snapshot_());
    if (b.a === 'cfg') {
      const cfg = b.cfg || {};
      if (!Array.isArray(cfg.prayers)) return out_({ok: false, err: 'bad'});
      P.setProperty('CFG', JSON.stringify({
        parasha: clip_(cfg.parasha, 60),
        candle: Math.max(0, Math.min(60, +cfg.candle || 20)),
        prayers: cfg.prayers.slice(0, 40)
      }));
    }
    if (b.a === 'ann') {
      const title = clip_(b.title, 80), body = clip_(b.body, 800);
      sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן']).appendRow(['a' + Date.now(), title, body, Date.now()]);
      if (b.push) { try { push_({all: true}, title, body || 'הודעה חדשה מהגבאים'); } catch (err) { console.error(err); } }
    }
    if (b.a === 'delann') {
      const s = sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן']);
      const rows = s.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) if (String(rows[i][0]) === String(b.id)) s.deleteRow(i + 1);
    }
    return out_(snapshot_());
  } finally {
    lock.releaseLock();
  }
}

/** מוחק אישורי הגעה ישנים (לפני יותר מ-3 ימים) כשהגיליון מתמלא */
function cleanup_(s) {
  if (s.getLastRow() < 400) return;
  const limit = Utilities.formatDate(new Date(Date.now() - 3 * 864e5), TZ, 'yyyy-MM-dd');
  const rows = s.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) if (String(rows[i][0]).slice(0, 10) < limit) s.deleteRow(i + 1);
}

/* ===================== התראות ===================== */

/** רץ כל 10 דקות: כ-30 דקות לפני תפילה בלי מניין – התראה לכולם */
function checkMinyan() {
  const now = Date.now();
  if (isShabbat_(now)) return;
  const t = ymd_(now), rows = attRows_(), sent = P.getProperties();
  Object.keys(sent).forEach(k => { if (k.indexOf('N|') === 0 && k.slice(2, 12) < t) P.deleteProperty(k); });
  prayersOn_(t).forEach(p => {
    const mins = (p.ms - now) / 6e4;
    if (mins <= 20 || mins > 35 || sent['N|' + p.k]) return;
    const n = rows.filter(r => String(r[0]) === p.k).reduce((x, r) => x + (+r[3] || 0), 0);
    P.setProperty('N|' + p.k, '1');
    if (n >= 10) return;
    push_({all: true}, 'חסרים ' + (10 - n) + ' למניין', p.name + ' ב-' + hm_(p.ms) + '. מי מגיע? לחצו "אני מגיע" באפליקציה');
  });
}

/** target: {all:true} או {devices:[...]}. מחזיר את תשובת OneSignal או סיבת דילוג */
function push_(target, heading, content) {
  const key = P.getProperty('ONESIGNAL_KEY'), app = P.getProperty('ONESIGNAL_APP_ID') || ONESIGNAL_APP_ID;
  if (!key || !app) return 'skip: OneSignal not configured';
  if (isShabbat_(Date.now())) return 'skip: shabbat';
  const body = {app_id: app, headings: {en: heading, he: heading}, contents: {en: content, he: content}, url: APP_URL};
  if (target.devices) {
    const ids = target.devices.filter(Boolean).slice(0, 2000);
    if (!ids.length) return 'skip: no devices';
    body.include_aliases = {external_id: ids};
    body.target_channel = 'push';
  } else {
    body.included_segments = ['Total Subscriptions'];
  }
  const r = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: {Authorization: 'Key ' + key}, payload: JSON.stringify(body)
  });
  return r.getResponseCode() + ' ' + r.getContentText().slice(0, 200);
}

/* ===================== זמנים (זהה לחישוב באפליקציה) ===================== */
const R_ = Math.PI / 180;
function ymd_(ms) { return Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd'); }
function hm_(ms) { return Utilities.formatDate(new Date(ms), TZ, 'HH:mm'); }
function parse_(s) { return s.split('-').map(Number); }
function wday_(a) { return new Date(Date.UTC(a[0], a[1] - 1, a[2])).getUTCDay(); }
function jer_(y, m, d, h, mi) {
  const g = Date.UTC(y, m - 1, d, h, mi);
  const z = Utilities.formatDate(new Date(g), TZ, 'Z'); // +0200 / +0300
  const off = (z[0] === '-' ? -1 : 1) * (+z.slice(1, 3) * 60 + +z.slice(3, 5));
  return g - off * 6e4;
}
function sun_(a, zen, rise) {
  const y = a[0], m = a[1], d = a[2];
  const N = Math.round((Date.UTC(y, m - 1, d) - Date.UTC(y, 0, 0)) / 864e5), lh = LON / 15, t = N + ((rise ? 6 : 18) - lh) / 24, M = 0.9856 * t - 3.289;
  const L = (M + 1.916 * Math.sin(M * R_) + 0.020 * Math.sin(2 * M * R_) + 282.634 + 360) % 360;
  let RA = (Math.atan(0.91764 * Math.tan(L * R_)) / R_ + 360) % 360; RA = (RA + Math.floor(L / 90) * 90 - Math.floor(RA / 90) * 90) / 15;
  const sd = 0.39782 * Math.sin(L * R_), cd = Math.cos(Math.asin(sd)), cH = (Math.cos(zen * R_) - sd * Math.sin(LAT * R_)) / (cd * Math.cos(LAT * R_));
  if (cH > 1 || cH < -1) return null;
  const H = (rise ? 360 - Math.acos(cH) / R_ : Math.acos(cH) / R_) / 15;
  return Date.UTC(y, m - 1, d) + (((H + RA - 0.06571 * t - 6.622 - lh) % 24 + 24) % 24) * 36e5;
}
function zm_(a) {
  const netz = sun_(a, 90.833, 1), shkia = sun_(a, 90.833, 0), sh = (shkia - netz) / 12, c = cfg_();
  return {netz, shkia, hatzot: netz + 6 * sh, plag: netz + 10.75 * sh, tzeit: sun_(a, 98.5, 0),
    candle: shkia - (c.candle != null ? +c.candle : 20) * 6e4};
}
/* חגים: יום טוב לפי מנהג ארץ ישראל */
const HEBF_ = new Intl.DateTimeFormat('en-u-ca-hebrew', {day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC'});
const YT_ = {Tishri: {1: 'ראש השנה', 2: 'ראש השנה', 10: 'יום כיפור', 15: 'סוכות', 22: 'שמחת תורה'}, Nisan: {15: 'פסח', 21: 'שביעי של פסח'}, Sivan: {6: 'שבועות'}};
function addD_(a, n) { const t = new Date(Date.UTC(a[0], a[1] - 1, a[2] + n)); return [t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()]; }
function yomTov_(a) {
  try {
    const o = {}; HEBF_.formatToParts(new Date(Date.UTC(a[0], a[1] - 1, a[2], 12))).forEach(p => o[p.type] = p.value);
    return (YT_[o.month] || {})[+o.day] || '';
  } catch (e) { return ''; }
}
/** בדיקה מהעורך: זיהוי חגים בשרת */
function testHolidays() {
  ['2026-09-12', '2026-09-21', '2026-10-03', '2027-04-22', '2027-06-11', '2026-12-09'].forEach(d => Logger.log(d + ' ' + (yomTov_(parse_(d)) || '-')));
}

function prayersOn_(ymd) {
  const a = parse_(ymd), w = yomTov_(a) ? 6 : wday_(a), z = zm_(a), all = cfg_().prayers || [];
  const special = all.some(p => p.date === ymd); // תפילות לתאריך מסוים מחליפות את הקבועות
  return all.filter(p => p.date ? p.date === ymd : !special && (p.days || []).indexOf(w) >= 0).map(p => {
    let ms;
    if (p.rel) {
      const o = +p.off || 0, v = z[p.rel] + o * 6e4;
      ms = (p.rel === 'tzeit' || o > 0) ? Math.ceil(v / 3e5) * 3e5 : Math.floor(v / 3e5) * 3e5;
    } else {
      const hmv = String(p.t || '0:0').split(':').map(Number);
      ms = jer_(a[0], a[1], a[2], hmv[0] || 0, hmv[1] || 0);
    }
    return {id: p.id, name: p.name, ms, k: ymd + '|' + p.id};
  });
}
function prayerByKey_(k) {
  const ymd = k.slice(0, 10), id = k.slice(11);
  return prayersOn_(ymd).filter(p => p.id === id)[0] || null;
}
/** שבת ויום טוב: מהדלקת נרות עד צאת הכוכבים – לא נשלחות התראות */
function isShabbat_(ms) {
  const a = parse_(ymd_(ms)), w = wday_(a);
  const today = w === 6 || !!yomTov_(a), tomorrow = w === 5 || !!yomTov_(addD_(a, 1));
  if (today && ms < zm_(a).tzeit) return true;
  if (tomorrow && ms >= zm_(a).candle) return true;
  return false;
}
