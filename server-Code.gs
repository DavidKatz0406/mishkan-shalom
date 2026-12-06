/**
 * משכן שלום – שרת האפליקציה (Google Apps Script)
 * שומר את זמני התפילות, ההודעות ואישורי ההגעה בגיליון הזה.
 * התקנה: ראה קובץ "הוראות התקנה".
 */
const TZ = 'Asia/Jerusalem';
const SS = SpreadsheetApp.openById('1ZO2FWjVCN0sOavpSEUmquaZYSP9WyCMHttcvDBqO3LI');
const P = PropertiesService.getScriptProperties();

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
  Logger.log('מוכן. קוד הגבאי הנוכחי: ' + P.getProperty('PIN') + ' – שנה אותו בהגדרות הפרויקט > מאפייני סקריפט (PIN).');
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

function snapshot_() {
  const t = today_();
  const ann = sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן']).getDataRange().getValues().slice(1)
    .map(r => ({id: String(r[0]), title: String(r[1]), body: String(r[2]), at: +r[3] || 0}))
    .sort((a, b) => b.at - a.at).slice(0, 30);
  const att = sheet_('הגעה', ['מפתח', 'מכשיר', 'שם', 'כמות', 'עודכן']).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).slice(0, 10) >= t && +r[3] > 0)
    .map(r => ({k: String(r[0]), d: String(r[1]), n: String(r[2]), c: +r[3]}));
  return {ok: true, cfg: JSON.parse(P.getProperty('CFG') || 'null') || DEFAULT_CFG, ann, att};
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
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === k && String(rows[i][1]) === d) s.deleteRow(i + 1);
      }
      if (c > 0) s.appendRow([k, d, n, c, new Date()]);
      cleanup_(s);
      return out_(snapshot_());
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
      sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן'])
        .appendRow(['a' + Date.now(), clip_(b.title, 80), clip_(b.body, 800), Date.now()]);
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
