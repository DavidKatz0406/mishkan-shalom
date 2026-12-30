/**
 * משכן שלום – שרת האפליקציה (Google Apps Script)
 * שומר את זמני התפילות, ההודעות ואישורי ההגעה בגיליון "משכן שלום - נתונים",
 * ושולח התראות Web Push ישירות לטלפונים (בלי שירות צד שלישי).
 */
const TZ = 'Asia/Jerusalem';
const SS = SpreadsheetApp.openById('1ZO2FWjVCN0sOavpSEUmquaZYSP9WyCMHttcvDBqO3LI');
const P = PropertiesService.getScriptProperties();
const APP_URL = 'https://davidkatz0406.github.io/mishkan-shalom/';
const LAT = 32.1306, LON = 34.9886;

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
  annSheet_();
  if (!P.getProperty('CFG')) P.setProperty('CFG', JSON.stringify(DEFAULT_CFG));
  if (!P.getProperty('PIN')) P.setProperty('PIN', '1234');
  Logger.log('מוכן. קוד הגבאי הנוכחי: ' + P.getProperty('PIN'));
  financeSetup();
}

/** הרץ פעם אחת מתוך העורך: יוצר את גיליונות התרומות ובודק שהוגדרו קודי גזבר ויו״ר */
function financeSetup() {
  memSheet_(); txSheet_(); logSheet_(); dutySheet_(); taskSheet_(); yzSheet_(); kidSheet_();
  const t = String(P.getProperty('TPIN') || ''), c = String(P.getProperty('CPIN') || ''), g = String(P.getProperty('PIN') || ''), a = String(P.getProperty('APIN') || '');
  Logger.log('גיליונות תרומות מוכנים.');
  Logger.log('קוד מנהל על (APIN): ' + (a.length >= 6 ? 'מוגדר' : 'חסר – להוסיף בהגדרות הפרויקט ← מאפייני סקריפט, לפחות 6 ספרות'));
  Logger.log('קוד גזבר (TPIN): ' + (t.length >= 6 ? 'מוגדר' : 'חסר – להוסיף בהגדרות הפרויקט ← מאפייני סקריפט, לפחות 6 ספרות'));
  Logger.log('קוד יו״ר (CPIN): ' + (c.length >= 6 ? 'מוגדר' : 'חסר – להוסיף בהגדרות הפרויקט ← מאפייני סקריפט, לפחות 6 ספרות'));
  const k = String(P.getProperty('KPIN') || '');
  Logger.log('קוד אחראי קידושים (KPIN): ' + (k.length >= 6 ? 'מוגדר' : 'חסר – להוסיף בהגדרות הפרויקט ← מאפייני סקריפט, לפחות 6 ספרות'));
  const all = [t, c, g, a, k].filter(x => x);
  if (new Set(all).size < all.length) Logger.log('אזהרה: הקודים חייבים להיות שונים זה מזה');
}

/** הרץ פעם אחת מתוך העורך: בדיקת "חסרים למניין" כל 10 דקות */
function installTriggers() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'checkMinyan')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('checkMinyan').timeBased().everyMinutes(10).create();
  vapidSetup();
  Logger.log('טריגר הותקן. מנויים להתראות: ' + Math.max(0, subSheet_().getLastRow() - 1));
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
  const ann = annSheet_().getDataRange().getValues().slice(1)
    .map(r => ({id: String(r[0]), title: String(r[1]), body: String(r[2]), at: +r[3] || 0, rsvp: String(r[4] || '') === 'כן', ev: dstr_(r[5])}))
    .sort((a, b) => b.at - a.at).slice(0, 30);
  const evIds = {};
  ann.forEach(a => { if (a.rsvp) evIds[a.id] = 1; });
  const aatt = evRows_().filter(r => evIds[String(r[0])] && +r[3] > 0)
    .map(r => ({a: String(r[0]), d: String(r[1]), n: String(r[2]), c: +r[3]}));
  const att = attRows_()
    .filter(r => String(r[0]).slice(0, 10) >= t && +r[3] > 0)
    .map(r => ({k: String(r[0]), d: String(r[1]), n: String(r[2]), c: +r[3]}));
  return {ok: true, cfg: cfg_(), ann, att, aatt, vapid: vapidPublic_(), duty: duty_(), kib: kibPub_(), yz: yzPub_(), kid: kidPub_(), kinfo: kinfo_(), shi: shi_(), roles: roles_(), bank: bank_()};
}

function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.inbox !== undefined) return out_({ok: true, n: inbox_(String(q.inbox))});
  return out_(snapshot_());
}

function doPost(e) {
  // צילום כרטיס: קריאה ל-Claude שלוקחת עד חצי דקה – מחוץ לנעילה, כדי לא לעכב אחרים
  let b0 = {};
  try { b0 = JSON.parse(e.postData.contents || '{}'); } catch (err) {}
  if (b0.a === 'scan') return out_(scan_(b0));
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');

    if (b.a === 'arsvp') {
      const id = clip_(b.id, 30), d = clip_(b.d, 30), n = clip_(String(b.n || '').trim(), 30), c = Math.max(0, Math.min(20, Math.floor(+b.c || 0)));
      if (!id || !d || (c > 0 && !n)) return out_({ok: false, err: 'bad'});
      const an = annSheet_().getDataRange().getValues().slice(1).filter(r => String(r[0]) === id)[0];
      if (!an || String(an[4] || '') !== 'כן') return out_({ok: false, err: 'bad'});
      const ev = dstr_(an[5]);
      if (ev && ev < today_()) return out_({ok: false, err: 'past'});
      const s = evSheet_(), rows = s.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) if (String(rows[i][0]) === id && String(rows[i][1]) === d) s.deleteRow(i + 1);
      if (c > 0) s.appendRow([id, d, txt_(n), c, new Date()]);
      return out_(snapshot_());
    }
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
      try { ahSheet_().appendRow([txt_(k.slice(0, 10)), k.slice(11), d, txt_(n), c, new Date()]); } catch (err) { console.error(err); }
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

    if (b.a === 'sub' || b.a === 'unsub') {
      const d = clip_(b.d, 30), ep = clip_(b.ep, 1000);
      if (!d || !/^https:\/\/(web\.push\.apple\.com|fcm\.googleapis\.com|updates\.push\.services\.mozilla\.com|[\w.-]+\.notify\.windows\.com)\//.test(ep)) return out_({ok: false, err: 'bad'});
      const s = subSheet_(), rows = s.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) if (String(rows[i][1]) === ep || String(rows[i][0]) === d) s.deleteRow(i + 1);
      if (b.a === 'sub') s.appendRow([d, ep, new Date()]);
      return out_({ok: true});
    }

    // כרטיס תרומות אישי: נפתח רק עם הקישור האישי (32 תווים אקראיים)
    if (b.a === 'card') {
      const r = card_(String(b.tok || ''));
      if (r.ok && b.dev) devAdd_(r.id, clip_(b.dev, 30));
      return out_(r);
    }

    // תרומה בהעברה בנקאית: התורם מדווח, הגזבר בודק בבנק ומפיק קבלה בתקבול
    if (b.a === 'don') {
      const r = donAdd_(b);
      return out_(r.err ? {ok: false, err: r.err} : {ok: true, id: r.id, mine: donMine_(clip_(b.dev, 30))});
    }
    if (b.a === 'donst') return out_({ok: true, mine: donMine_(clip_(b.dev, 30))});

    // שיבוץ לעלייה/חזנות: המתפלל מאשר או מודיע שלא יהיה. זיהוי לפי הקישור האישי (tok) או קוד השיבוץ (c)
    if (b.a === 'kibme') {
      const all = kib_(), d = String(b.d || ''), sec = b.s === 'h' ? 'h' : 'a', i = Math.floor(+b.i), w = all[d];
      const row = w && w[sec] && w[sec][i];
      if (!row || !row.p) return out_({ok: false, err: 'bad'});
      let okId = !!(b.c && row.c && String(b.c) === row.c);
      if (!okId && b.tok && row.m) { const r = card_(String(b.tok)); okId = r.ok && r.id === row.m; }
      if (!okId) return out_({ok: false, err: 'kib'});
      if (b.dev && row.m) devAdd_(row.m, clip_(b.dev, 30));
      if (b.st === 'ok' || b.st === 'no') {
        const was = row.st;
        row.st = b.st; row.sa = Date.now();
        P.setProperty('KIB', JSON.stringify(all));
        try { kibLog_(d, w); } catch (err) { console.error(err); }
        if (b.st === 'no' && was !== 'no') {
          try { push_({devices: gdev_()}, 'ביטול שיבוץ: ' + row.p, row.l + ' · שבת ' + d.slice(8) + '/' + d.slice(5, 7) + ' – לא יהיה. צריך להחליף'); } catch (err) { console.error(err); }
        }
      }
      return out_(Object.assign(snapshot_(), {row: {d: d, s: sec, i: i, l: row.l, p: row.p, st: row.st || ''}}));
    }

    // אזכרות של המשפחה: המתפלל מוסיף, מתקן ומוחק את שלו, עם הקישור האישי
    if (b.a === 'yzme') {
      const me = memByTok_(String(b.tok || ''));
      if (!me) return out_({ok: false, err: 'card'});
      const mine = () => yzAll_().filter(y => y.m === me.id).map(yzOut_);
      if (b.op === 'save' || b.op === 'del') {
        const cur = b.id ? yzAll_().filter(y => y.id === String(b.id))[0] : null;
        if (b.id && (!cur || cur.m !== me.id)) return out_({ok: false, err: 'bad'});
        if (b.op === 'del') yzDel_(cur.id);
        else {
          if (!cur && mine().length >= 15) return out_({ok: false, err: 'max'});
          const r = yzPut_(Object.assign({}, b, {m: me.id, fam: me.name, note: cur ? cur.note : ''}), cur ? cur.id : '', 'מתפלל');
          if (r.err) return out_({ok: false, err: r.err});
        }
      }
      return out_(Object.assign(snapshot_(), {mine: mine(), meName: me.name}));
    }

    // התנדבות לתרומת קידוש / סעודה שלישית. אחראי הקידושים מאשר
    if (b.a === 'kidv') {
      const d = String(b.d || ''), sl = b.s === 's' ? 's' : 'k', dev = clip_(b.dev, 30);
      const p = clip_(String(b.p || '').trim(), 40), ph = clip_(String(b.ph || '').replace(/[^\d+]/g, ''), 15);
      if (!/^\d{4}-\d\d-\d\d$/.test(d) || wday_(parse_(d)) !== 6 || d < today_() || d > ymd_(Date.now() + 200 * 864e5)) return out_({ok: false, err: 'bad'});
      if (p.length < 2 || ph.replace(/\D/g, '').length < 9 || !dev) return out_({ok: false, err: 'bad'});
      const rows = kidRows_();
      if (rows.filter(r => r.d === d && r.s === sl).length >= 6 || rows.filter(r => r.dev === dev && r.st === 'pend').length >= 4) return out_({ok: false, err: 'max'});
      const me = b.tok ? memByTok_(String(b.tok)) : null;
      kidSheet_().appendRow(['k' + uid_(), txt_(d), sl, txt_(p), txt_(ph), txt_(clip_(String(b.o || '').trim(), 80)), b.t === 'bring' ? 'bring' : 'fund', b.anon ? 1 : '', dev, me ? me.id : '', 'pend', new Date()]);
      try { const to = kdev_().length ? kdev_() : gdev_(); push_({devices: to}, 'בקשה לתרומת ' + (sl === 'k' ? 'קידוש' : 'סעודה שלישית'), p + ' · שבת ' + d.slice(8) + '/' + d.slice(5, 7) + (b.o ? ' · ' + clip_(b.o, 60) : '')); } catch (err) { console.error(err); }
      return out_(snapshot_());
    }

    // אלפון: רק למי שיש קישור אישי
    if (b.a === 'alfon') {
      const me = memByTok_(String(b.tok || ''));
      if (!me) return out_({ok: false, err: 'card'});
      const hid = ahide_();
      return out_({ok: true, list: members_().filter(m => !hid[m.id]).map(m => ({name: m.name, phone: m.phone})).sort((x, y) => x.name.localeCompare(y.name, 'he'))});
    }

    // מכאן: בעלי תפקיד בלבד (גבאי / גזבר / יו״ר), עם הגנה מפני ניחוש קודים
    if (locked_()) return out_({ok: false, err: 'locked'});
    const role = role_(b.pin);
    if (!role) { fail_(); return out_({ok: false, err: 'pin'}); }

    if (b.a === 'who') {
      if (role !== 'gabbai') log_(role, 'כניסה', '');
      if ((role === 'gabbai' || role === 'admin') && b.dev) gdevAdd_(clip_(b.dev, 30));
      if ((role === 'kid' || role === 'admin') && b.dev) kdevAdd_(clip_(b.dev, 30));
      if ((role === 'treasurer' || role === 'admin') && b.dev) tdevAdd_(clip_(b.dev, 30));
      return out_({ok: true, role: role});
    }

    // קידושים וסעודה שלישית: אחראי הקידושים, הגבאי ומנהל העל
    if (b.a === 'kid' || b.a === 'kidx') {
      if (role !== 'kid' && role !== 'gabbai' && role !== 'admin') return out_({ok: false, err: 'pin'});
      if (b.a === 'kid') { const r = kidAct_(b, role); if (r && r.err) return out_({ok: false, err: r.err}); }
      return out_(Object.assign(snapshot_(), {kidFull: kidRows_().map(kidOut_)}));
    }

    // אנשים: הוספה, תיקון, הסרה והחזרה – במקום אחד, לכל המסכים (גבאי, גזבר ומנהל העל)
    if (b.a === 'pm') {
      if (role !== 'gabbai' && role !== 'treasurer' && role !== 'admin') return out_({ok: false, err: 'pin'});
      ACTOR_ = role;
      const r = pmAct_(b) || {};
      if (r.err) return out_({ok: false, err: r.err});
      const x = {id: r.id || '', use: r.use || null};
      // הגבאי לא מקבל כספים וקישורים אישיים. מנהל העל – לפי המסך שממנו פעל (f = תרומות)
      if (role === 'treasurer' || (role === 'admin' && b.f)) return out_(Object.assign(fin_(role), x));
      if (b.op === 'use') return out_(Object.assign({ok: true}, x));
      return out_(Object.assign(snapshot_(), kibx_(), x, {list: pmList_(), yzFull: yzFull_()}));
    }

    if (FIN_ACTS_.indexOf(b.a) >= 0) {
      if (role !== 'treasurer' && role !== 'chair' && role !== 'admin') return out_({ok: false, err: 'pin'});
      if (b.a !== 'fin' && role === 'chair') return out_({ok: false, err: 'role'});
      ACTOR_ = role;
      const r = finAct_(b);
      if (r && r.err) return out_({ok: false, err: r.err});
      const o = fin_(role);
      if (r && r.id) o.id = r.id;
      return out_(o);
    }

    // מכאן: פעולות גבאי (וגם מנהל על)
    if (role !== 'gabbai' && role !== 'admin') return out_({ok: false, err: 'pin'});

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
      const title = clip_(b.title, 80), body = clip_(b.body, 1200), ev = /^\d{4}-\d\d-\d\d$/.test(String(b.ev || '')) ? String(b.ev) : '';
      annSheet_().appendRow(['a' + Date.now() + Math.random().toString(36).slice(2, 5), txt_(title), txt_(body), Date.now(), b.rsvp ? 'כן' : '', txt_(b.rsvp ? ev : '')]);
      if (b.push) { try { push_({all: true}, title, body || 'הודעה חדשה מהגבאים'); } catch (err) { console.error(err); } }
    }
    if (b.a === 'duty') {
      const m = String(b.m || ''), a = b.as || {};
      if (!/^\d{4}-\d\d$/.test(m)) return out_({ok: false, err: 'bad'});
      const s = dutySheet_(), rows = s.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) if (dstr_(rows[i][0]).slice(0, 7) === m) s.deleteRow(i + 1);
      Object.keys(a).slice(0, 10).forEach(r => {
        const p = clip_(String((a[r] || {}).p || '').trim(), 40), bk = clip_(String((a[r] || {}).b || '').trim(), 40);
        if (p || bk) s.appendRow([txt_(m), clip_(r, 20), p, bk]);
      });
      CacheService.getScriptCache().remove('duty');
    }
    if (b.a === 'kibx') return out_(Object.assign(snapshot_(), kibx_()));
    if (b.a === 'attx') return out_(Object.assign(snapshot_(), {attx: attx_()}));
    if (b.a === 'evx') return out_(Object.assign(snapshot_(), {evx: evx_()}));
    // אזכרות: הגבאי רואה הכל, מוסיף, מתקן ומוחק
    if (b.a === 'yz' || b.a === 'yzx') {
      if (b.a === 'yz') {
        if (b.op === 'del') yzDel_(String(b.id || ''));
        else {
          const cur = b.id ? yzAll_().filter(y => y.id === String(b.id))[0] : null;
          if (b.id && !cur) return out_({ok: false, err: 'bad'});
          const mids = {}; members_().forEach(m => { mids[m.id] = 1; });
          const r = yzPut_(Object.assign({}, b, {m: mids[String(b.m || '')] ? String(b.m) : ''}), cur ? cur.id : '', cur ? cur.src : 'גבאי');
          if (r.err) return out_({ok: false, err: r.err});
        }
      }
      return out_(Object.assign(snapshot_(), {yzFull: yzFull_(), mems: members_().map(m => ({id: m.id, name: m.name, phone: m.phone}))}));
    }
    // שיעורים: רשימה אחת שהגבאי שומר כולה
    if (b.a === 'shi') {
      const l = (Array.isArray(b.l) ? b.l : []).slice(0, 20).map(x => ({
        id: clip_(String((x || {}).id || uid_()), 20), t: clip_(String(x.t || '').trim(), 60), w: clip_(String(x.w || '').trim(), 40),
        when: clip_(String(x.when || '').trim(), 40), wh: clip_(String(x.wh || '').trim(), 40), n: clip_(String(x.n || '').trim(), 200)
      })).filter(x => x.t);
      P.setProperty('SHI', JSON.stringify(l));
    }
    // אלפון: הגבאי מסיר שם מהאלפון (המתפלל נשאר ברשימת התרומות)
    if (b.a === 'alfx' || b.a === 'alfh') {
      if (b.a === 'alfh') { const h = ahide_(), id = String(b.id || ''); if (b.h) h[id] = 1; else delete h[id]; P.setProperty('AHIDE', JSON.stringify(h)); }
      return out_({ok: true, list: pmList_()});
    }
    if (b.a === 'kib') {
      const d = String(b.d || '');
      if (!/^\d{4}-\d\d-\d\d$/.test(d)) return out_({ok: false, err: 'bad'});
      const old = kib_(), prev = old[d] || {a: [], h: []}, mids = {}, fresh = [];
      members_().forEach(m => { mids[m.id] = 1; });
      const rows = (x, sec) => (Array.isArray(x) ? x : []).slice(0, 20).map(r => {
        r = r || {};
        const o = {l: clip_(String(r.l || '').trim(), 24), p: clip_(String(r.p || '').trim(), 40)};
        const m = String(r.m || ''); if (o.p && mids[m]) o.m = m;
        if (o.p) {
          const was = (prev[sec] || []).filter(q => q.p === o.p && (q.m || '') === (o.m || ''))[0];
          if (was && was.c) { o.c = was.c; if (was.st) { o.st = was.st; o.sa = was.sa; } }
          else { o.c = newTok_().slice(0, 10); fresh.push(o); }
        }
        return o;
      }).filter(r => r.l || r.p);
      const v = {a: rows(b.al, 'a'), h: rows(b.hz, 'h'), n: clip_(String(b.n || '').trim(), 300), at: Date.now()};
      const lim = Utilities.formatDate(new Date(Date.now() - 2 * 864e5), TZ, 'yyyy-MM-dd'), o = {};
      Object.keys(old).filter(k => k >= lim && k !== d).sort().slice(-4).forEach(k => { o[k] = old[k]; });
      if (v.a.length || v.h.length || v.n) o[d] = v;
      let js = JSON.stringify(o);
      while (Utilities.newBlob(js).getBytes().length > 8500) { const ks = Object.keys(o).filter(k => k !== d).sort(); if (!ks.length) break; delete o[ks[0]]; js = JSON.stringify(o); }
      P.setProperty('KIB', js);
      try { kibLog_(d, o[d]); } catch (err) { console.error(err); }
      const named = v.a.concat(v.h).filter(r => r.p);
      if (b.push && named.length) {
        const md = mdev_(), personal = fresh.filter(r => r.m && md[r.m] && md[r.m].length);
        const ex = []; personal.forEach(r => md[r.m].forEach(x => ex.push(x)));
        try { push_({all: true, except: ex}, clip_(b.pt, 80) || 'העולים לתורה והחזנים לשבת', named.map(r => r.l + ' – ' + r.p).join(' · ')); } catch (err) { console.error(err); }
        personal.forEach(r => {
          try { push_({devices: md[r.m]}, 'שובצת לשבת ' + d.slice(8) + '/' + d.slice(5, 7) + ': ' + r.l, 'לחץ כדי לאשר, או להודיע שלא תהיה. יש גם הקלטה ללימוד'); } catch (err) { console.error(err); }
        });
      }
      return out_(Object.assign(snapshot_(), kibx_()));
    }
    if (b.a === 'delann') {
      const s = annSheet_();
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

/* ===================== מי מגיע ולמי לפנות (לגבאי) ===================== */
// "היסטוריית הגעה": שורה לכל לחיצה על "אני מגיע" / ביטול. המצב האחרון של כל מכשיר בכל תפילה קובע.
// מתפלל מזוהה לפי המכשיר (מהקישור האישי) או לפי שם זהה לרשימת המתפללים – וכך מגיע גם הטלפון.
const AH_H_ = ['תאריך', 'תפילה', 'מכשיר', 'שם', 'כמות', 'זמן'];
function ahSheet_() { return sheet_('היסטוריית הגעה', AH_H_); }
function whoFn_() {
  const mem = members_(), md = mdev_(), byDev = {}, byName = {}, memById = {};
  Object.keys(md).forEach(id => (md[id] || []).forEach(dv => { byDev[dv] = id; }));
  mem.forEach(m => { byName[m.name.trim()] = m; memById[m.id] = m; });
  return (dev, name) => {
    const m = memById[byDev[dev]] || byName[String(name || '').trim()];
    return m ? {pk: m.id, n: m.name, ph: m.phone} : {pk: 'dev:' + dev, n: String(name || '').trim(), ph: ''};
  };
}
function attx_() {
  const who = whoFn_();
  const t = today_(), lim = Utilities.formatDate(new Date(Date.now() - 56 * 864e5), TZ, 'yyyy-MM-dd');
  // המצב האחרון לכל (תאריך, תפילה, מכשיר)
  const last = {};
  ahSheet_().getDataRange().getValues().slice(1).forEach(r => {
    const d = dstr_(r[0]);
    if (d < lim || d >= t) return;
    last[d + '|' + r[1] + '|' + r[2]] = {d: d, pid: String(r[1]), dev: String(r[2]), n: String(r[3]), c: +r[4] || 0};
  });
  const agg = {};
  Object.keys(last).forEach(key => {
    const x = last[key];
    if (x.c <= 0) return;
    const w = who(x.dev, x.n), g = (agg[x.pid] = agg[x.pid] || {}), o = (g[w.pk] = g[w.pk] || {pk: w.pk, n: w.n, ph: w.ph, ds: {}, last: ''});
    o.ds[x.d] = 1;
    if (x.d > o.last) { o.last = x.d; if (!o.ph && x.n) o.n = x.n; }
  });
  const reg = {};
  Object.keys(agg).forEach(pid => {
    reg[pid] = Object.keys(agg[pid]).map(k => agg[pid][k]).map(o => ({pk: o.pk, n: o.n, ph: o.ph, cnt: Object.keys(o.ds).length, last: o.last}))
      .sort((a, b) => b.cnt - a.cnt || (a.last < b.last ? 1 : -1)).slice(0, 30);
  });
  const now = attRows_().filter(r => String(r[0]).slice(0, 10) >= t && +r[3] > 0)
    .map(r => Object.assign({k: String(r[0]), d: String(r[1]), c: +r[3]}, who(String(r[1]), String(r[2]))));
  return {now: now, reg: reg};
}

/* ===================== הודעה עם אישור הגעה (שמחות, אירועים) ===================== */
// "הודעות": id | כותרת | תוכן | זמן | אישור הגעה ("כן") | תאריך האירוע (אחריו נסגר האישור)
// "אישורי הגעה לאירועים": הודעה id | מכשיר | שם | כמות | עודכן – שורה אחת לכל מכשיר בכל אירוע
function annSheet_() {
  const s = sheet_('הודעות', ['id', 'כותרת', 'תוכן', 'זמן', 'אישור הגעה', 'תאריך האירוע']);
  if (s.getLastColumn() < 6) s.getRange(1, 5, 1, 2).setValues([['אישור הגעה', 'תאריך האירוע']]);
  return s;
}
function evSheet_() { return sheet_('אישורי הגעה לאירועים', ['הודעה id', 'מכשיר', 'שם', 'כמות', 'עודכן']); }
function evRows_() { return evSheet_().getDataRange().getValues().slice(1); }
function evx_() {
  const who = whoFn_(), o = {};
  evRows_().forEach(r => {
    if (!(+r[3] > 0)) return;
    const id = String(r[0]), w = who(String(r[1]), String(r[2]));
    (o[id] = o[id] || []).push({d: String(r[1]), n: String(r[2]) || w.n, c: +r[3], ph: w.ph, at: r[4] instanceof Date ? r[4].getTime() : 0});
  });
  return o;
}

/* ===================== תורנויות שבת ===================== */
// גיליון "תורנויות": חודש (YYYY-MM) | תפקיד (prep / kitchen / s3 / mev) | תורן | גיבוי
// גיליון "משימות תורנות": תפקיד | מתי | משימה  – מה עושים בפועל, מוצג כרשימת סימון
function dutySheet_() { return sheet_('תורנויות', ['חודש', 'תפקיד', 'תורן', 'גיבוי']); }
function taskSheet_() { return sheet_('משימות תורנות', ['תפקיד', 'מתי', 'משימה']); }
function duty_() {
  const c = CacheService.getScriptCache(), hit = c.get('duty');
  if (hit) return JSON.parse(hit);
  const from = Utilities.formatDate(new Date(Date.now() - 40 * 864e5), TZ, 'yyyy-MM');
  const rows = dutySheet_().getDataRange().getValues().slice(1).filter(r => r[0] && r[1])
    .map(r => ({m: dstr_(r[0]).slice(0, 7), r: String(r[1]).trim(), p: String(r[2] || ''), b: String(r[3] || '')})).filter(r => r.m >= from);
  const tasks = taskSheet_().getDataRange().getValues().slice(1).filter(r => r[0] && r[2])
    .map(r => ({r: String(r[0]).trim(), w: String(r[1] || ''), t: String(r[2])}));
  const o = {rows: rows, tasks: tasks};
  try { c.put('duty', JSON.stringify(o), 600); } catch (e) {}
  return o;
}

/* ===================== עולים לתורה וחזנים ===================== */
// מאפיין KIB: {'YYYY-MM-DD' (תאריך השבת): {a:[{l:'כהן',p:'שם',m,c,st,sa}], h:[...], n:'הערה', at}}
//   m – מזהה מתפלל, c – קוד שיבוץ לקישור אישי (לא נחשף לכולם), st – ok/no (אישור או "לא אהיה")
// הגבאי מפרסם ביום ראשון לשבת הקרובה (פעולה kib). נשמרות עד 5 שבתות, ישנות נמחקות.
function kib_() { try { return JSON.parse(P.getProperty('KIB') || '{}') || {}; } catch (e) { return {}; } }
/** לכולם: בלי קודי השיבוץ */
function kibPub_() {
  const o = kib_();
  Object.keys(o).forEach(d => ['a', 'h'].forEach(sec => (o[d][sec] || []).forEach(r => { delete r.c; delete r.sa; })));
  return o;
}
/** לגבאי: עם הקודים (לקישור אישי בוואטסאפ) ורשימת המתפללים לבחירה */
function kibx_() {
  return {kibFull: kib_(), mems: members_().map(m => ({id: m.id, name: m.name, phone: m.phone})), hist: kibHist_()};
}
// היסטוריית שיבוצים לטבלת הצדק: גיליון קבוע (KIB שומר רק 5 שבתות). שורה לכל משובץ.
const KH_H_ = ['שבת', 'סוג', 'תפקיד', 'שם', 'מתפלל id', 'מצב', 'עודכן'];
function khSheet_() { return sheet_('היסטוריית שיבוצים', KH_H_); }
function khDate_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim(); }
/** מחליף את השורות של שבת אחת במצב העדכני שלה */
function kibLog_(d, w) {
  const sh = khSheet_(), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (khDate_(v[i][0]) === d) sh.deleteRow(i + 1);
  if (!w) return;
  const now = new Date();
  ['a', 'h'].forEach(sec => (w[sec] || []).forEach(r => {
    if (r && r.p) sh.appendRow([txt_(d), sec, txt_(r.l), txt_(r.p), r.m || '', r.st || '', now]);
  }));
}
/** שנתיים אחורה ועד השבתות המשובצות: [שבת, סוג, תפקיד, שם, מתפלל, מצב] */
function kibHist_() {
  const sh = khSheet_();
  if (sh.getLastRow() <= 1) { const k = kib_(); Object.keys(k).sort().forEach(d => kibLog_(d, k[d])); }
  const lim = Utilities.formatDate(new Date(Date.now() - 730 * 864e5), TZ, 'yyyy-MM-dd');
  const off = off_(), offN = {};
  membersAll_().forEach(m => { if (m.off) offN[m.name.trim()] = 1; });
  return sh.getDataRange().getValues().slice(1).map(r => [khDate_(r[0]), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5])])
    .filter(r => /^\d{4}-\d\d-\d\d$/.test(r[0]) && r[0] >= lim && r[3] && !off[r[4]] && !(!r[4] && offN[r[3].trim()])).slice(-2500);
}
// מכשירים: מתפלל ← מכשירים (נרשם כשנפתח כרטיס/שיבוץ), וגבאים (נרשם בכניסה) – להתראות אישיות
function mdev_() { try { return JSON.parse(P.getProperty('MDEV') || '{}') || {}; } catch (e) { return {}; } }
function devAdd_(mid, dev) {
  if (!mid || !dev) return;
  const o = mdev_(), l = (o[mid] || []).filter(x => x !== dev);
  l.unshift(dev); o[mid] = l.slice(0, 3);
  P.setProperty('MDEV', JSON.stringify(o));
}
function gdev_() { try { return JSON.parse(P.getProperty('GDEV') || '[]') || []; } catch (e) { return []; } }
function gdevAdd_(dev) { const l = gdev_().filter(x => x !== dev); l.unshift(dev); P.setProperty('GDEV', JSON.stringify(l.slice(0, 10))); }
/** חמישי בערב: תזכורת למי ששובץ ועוד לא אישר, וסיכום לגבאים */
function kibRemind_(now) {
  const t = ymd_(now), a = parse_(t);
  if (wday_(a) !== 4 || hm_(now) < '18:00' || P.getProperty('KR|' + t)) return;
  P.setProperty('KR|' + t, '1');
  const sat = ymd_(now + 2 * 864e5), w = kib_()[sat];
  if (!w) return;
  const md = mdev_(), wait = (w.a || []).concat(w.h || []).filter(r => r.p && !r.st);
  wait.forEach(r => { if (r.m && md[r.m]) push_({devices: md[r.m]}, 'תזכורת: ' + r.l + ' בשבת', 'עוד לא אישרת. לחץ כדי לאשר, או להודיע שלא תהיה'); });
  const no = (w.a || []).concat(w.h || []).filter(r => r.st === 'no');
  if (wait.length || no.length) push_({devices: gdev_()}, 'שיבוצי שבת: ' + wait.length + ' עוד לא אישרו' + (no.length ? ', ' + no.length + ' לא יהיו' : ''), wait.concat(no).map(r => r.l + ' – ' + r.p).join(' · '));
}

/* ===================== אזכרות ===================== */
// גיליון "אזכרות": תאריך עברי (יום + חודש). "אדר" בשנה מעוברת נופל באדר ב (כמנהג תימן והשו״ע)
const YZ_H_ = ['id', 'נפטר', 'יום', 'חודש', 'קרבה', 'מתפלל id', 'משפחה', 'הערה', 'נוסף ע״י', 'עודכן'];
const HM_ = ['תשרי', 'חשון', 'כסלו', 'טבת', 'שבט', 'אדר', 'אדר א', 'אדר ב', 'ניסן', 'אייר', 'סיון', 'תמוז', 'אב', 'אלול'];
function yzSheet_() { return sheet_('אזכרות', YZ_H_); }
function yzAll_() {
  return yzSheet_().getDataRange().getValues().slice(1).filter(r => r[0] && r[1])
    .map(r => ({id: String(r[0]), n: String(r[1]), d: +r[2] || 0, mo: String(r[3]), rel: String(r[4]), m: String(r[5]), fam: String(r[6]), note: String(r[7]), src: String(r[8])}));
}
function yzOut_(y) { return {id: y.id, n: y.n, d: y.d, mo: y.mo, rel: y.rel, fam: y.fam}; }
/** לכולם: בלי אזכרות של מי שהוסר מהאפליקציה (חוזרות אם מחזירים אותו) */
function yzPub_() { const off = off_(); return yzAll_().filter(y => !off[y.m]).map(yzOut_); }
function yzFull_() { const off = off_(); return yzAll_().map(y => off[y.m] ? Object.assign(y, {off: 1}) : y); }
function yzPut_(b, id, src) {
  const n = clip_(String(b.n || '').trim(), 60), d = Math.floor(+b.d), mo = String(b.mo || '');
  if (!n || !(d >= 1 && d <= 30) || HM_.indexOf(mo) < 0) return {err: 'bad'};
  const row = [id || 'y' + uid_(), txt_(n), d, mo, txt_(clip_(String(b.rel || '').trim(), 30)), String(b.m || ''), txt_(clip_(String(b.fam || '').trim(), 40)), txt_(clip_(String(b.note || '').trim(), 200)), src, new Date()];
  const s = yzSheet_(), f = id ? rowOf_(s, id) : null;
  if (f) s.getRange(f.i, 1, 1, row.length).setValues([row]); else s.appendRow(row);
  return {id: row[0]};
}
function yzDel_(id) { const s = yzSheet_(), f = rowOf_(s, id); if (f) s.deleteRow(f.i); }
function memByTok_(tok) { return /^[a-f0-9]{32}$/.test(tok) ? members_().filter(x => x.tok === tok)[0] || null : null; }

/* ===================== קידושים וסעודה שלישית ===================== */
// גיליון "קידושים": שורה לכל תורם. מצב: pend (ממתין לאחראי) / ok (אושר). הטלפון נראה רק לאחראי
const KID_H_ = ['id', 'שבת', 'סוג', 'שם', 'טלפון', 'לרגל / לע״נ', 'אופן', 'בעילום שם', 'מכשיר', 'מתפלל id', 'מצב', 'נוצר'];
function kidSheet_() { return sheet_('קידושים', KID_H_); }
function kidRows_() {
  const lim = ymd_(Date.now() - 2 * 864e5), off = off_();
  return kidSheet_().getDataRange().getValues().slice(1).filter(r => r[0] && dstr_(r[1]) >= lim && !off[String(r[9])])
    .map(r => ({id: String(r[0]), d: dstr_(r[1]), s: String(r[2]), p: String(r[3]), ph: String(r[4]), o: String(r[5]), t: String(r[6]), anon: !!r[7], dev: String(r[8]), m: String(r[9]), st: String(r[10])}));
}
function kidOut_(r) { return {id: r.id, d: r.d, s: r.s, p: r.p, ph: r.ph, o: r.o, t: r.t, anon: r.anon, st: r.st}; }
/** לכולם: שמות רק של מה שאושר, בלי טלפונים */
function kidPub_() {
  const o = {};
  kidRows_().forEach(r => {
    const w = o[r.d] = o[r.d] || {k: [], s: []};
    (w[r.s] || w.k).push(r.st === 'ok' ? {p: r.anon ? '' : r.p, o: r.o, st: 'ok'} : {st: 'pend'});
  });
  const n = kidNotes_(); Object.keys(n).forEach(d => { if (o[d] || d >= today_()) { o[d] = o[d] || {k: [], s: []}; o[d].n = n[d]; } });
  return o;
}
function kidNotes_() { try { return JSON.parse(P.getProperty('KIDN') || '{}') || {}; } catch (e) { return {}; } }
function kinfo_() { try { return JSON.parse(P.getProperty('KINFO') || '{}') || {}; } catch (e) { return {}; } }
function kdev_() { try { return JSON.parse(P.getProperty('KDEV') || '[]') || []; } catch (e) { return []; } }
function kdevAdd_(dev) { const l = kdev_().filter(x => x !== dev); l.unshift(dev); P.setProperty('KDEV', JSON.stringify(l.slice(0, 6))); }
function kidAct_(b, role) {
  const s = kidSheet_();
  if (b.op === 'ok' || b.op === 'del') {
    const f = rowOf_(s, String(b.id || ''));
    if (!f) return {err: 'bad'};
    if (b.op === 'del') { s.deleteRow(f.i); return null; }
    s.getRange(f.i, 11).setValue('ok');
    const dev = String(f.r[8]), d = dstr_(f.r[1]);
    if (dev) { try { push_({devices: [dev]}, 'תודה! התרומה אושרה 🙏', (String(f.r[2]) === 's' ? 'סעודה שלישית' : 'קידוש') + ' · שבת ' + d.slice(8) + '/' + d.slice(5, 7) + '. אחראי הקידושים יחזור אליך לתיאום'); } catch (err) { console.error(err); } }
    return null;
  }
  if (b.op === 'add') {
    const d = String(b.d || ''), p = clip_(String(b.p || '').trim(), 40);
    if (!/^\d{4}-\d\d-\d\d$/.test(d) || wday_(parse_(d)) !== 6 || !p) return {err: 'bad'};
    s.appendRow(['k' + uid_(), txt_(d), b.s === 's' ? 's' : 'k', txt_(p), txt_(clip_(String(b.ph || '').replace(/[^\d+]/g, ''), 15)), txt_(clip_(String(b.o || '').trim(), 80)), b.t === 'bring' ? 'bring' : 'fund', b.anon ? 1 : '', '', '', 'ok', new Date()]);
    return null;
  }
  if (b.op === 'note') {
    const d = String(b.d || ''), n = kidNotes_(), lim = ymd_(Date.now() - 2 * 864e5);
    if (!/^\d{4}-\d\d-\d\d$/.test(d)) return {err: 'bad'};
    const v = clip_(String(b.n || '').trim(), 150); if (v) n[d] = v; else delete n[d];
    Object.keys(n).forEach(k => { if (k < lim) delete n[k]; });
    P.setProperty('KIDN', JSON.stringify(n));
    return null;
  }
  if (b.op === 'info') { P.setProperty('KINFO', JSON.stringify({k: clip_(String(b.k || '').trim(), 700), s: clip_(String(b.s || '').trim(), 700)})); return null; }
  return {err: 'bad'};
}

/* ===================== שיעורים ואלפון ===================== */
// שיעורים: מה שהגבאי שמר. עד השמירה הראשונה – מהגיליון "שיעורים" (שיעור, מעביר, מתי, איפה, הערה).
function shi_() {
  const v = P.getProperty('SHI');
  if (v != null) { try { return JSON.parse(v) || []; } catch (e) { return []; } }
  return rows_('שיעורים').slice(0, 20).map((r, i) => ({id: 'g' + i, t: clip_(r[0], 60), w: clip_(r[1], 40), when: clip_(r[2], 40), wh: clip_(r[3], 40), n: clip_(r[4], 200)}));
}
// בעלי תפקידים בעמותה: גיליון "תפקידים" (תפקיד, אחראי ועד, מבצע, גיבוי, תיאור). רק שמות, בלי טלפונים.
function roles_() {
  return rows_('תפקידים').slice(0, 60).map(r => ({r: clip_(r[0], 60), o: clip_(r[1], 40), p: clip_(r[2], 80), b: clip_(r[3], 80), d: clip_(r[4], 600)}));
}
function rows_(name) {
  const s = SS.getSheetByName(name);
  if (!s) return [];
  return s.getDataRange().getValues().slice(1).filter(r => String(r[0]).trim()).map(r => r.map(c => String(c).trim()));
}
function ahide_() { try { return JSON.parse(P.getProperty('AHIDE') || '{}') || {}; } catch (e) { return {}; } }

/* ===================== אנשים: הוספה והסרה לכל האפליקציה ===================== */
// מקור אחד: הגיליון "מתפללים". הסרה לא מוחקת את השורה – מזהה האדם נרשם במאפיין OFF עם תאריך,
// ומאותו רגע הוא לא באלפון, לא ברשימות הבחירה, לא בטבלת הצדק, והקישור האישי שלו לא נפתח.
// התנועות הכספיות נשארות אצל הגזבר (לא מוחקים תנועות). "החזרה" מחזירה הכל, חוץ משיבוצים ותורנויות שכבר פונו.
function off_() { try { return JSON.parse(P.getProperty('OFF') || '{}') || {}; } catch (e) { return {}; } }
function pmList_() {
  const h = ahide_();
  return membersAll_().map(m => ({id: m.id, name: m.name, phone: m.phone, h: !!h[m.id], off: m.off})).sort((x, y) => x.name.localeCompare(y.name, 'he'));
}
function pmAct_(b) {
  const id = String(b.id || '');
  if (b.op === 'save') {
    const r = memSave_(b);
    if (!r.err && b.h !== undefined) { const h = ahide_(); if (b.h) h[r.id] = 1; else delete h[r.id]; P.setProperty('AHIDE', JSON.stringify(h)); }
    if (!r.err && b.dev) devAdd_(r.id, clip_(b.dev, 30));
    return r;
  }
  const m = membersAll_().filter(x => x.id === id)[0];
  if (!m) return {err: 'bad'};
  if (b.op === 'use') return {id: id, use: pmUse_(id, m.name, false)};
  if (b.op === 'off') {
    if (m.off) return {id: id};
    const use = pmOff_(id, m.name), n = use.filter(u => !u.man).length;
    log_(ACTOR_, 'הסרה מהאפליקציה', m.name + (n ? ' · פונו ' + n + ' שיבוצים' : ''));
    return {id: id, use: use};
  }
  if (b.op === 'on') {
    const o = off_(); delete o[id]; P.setProperty('OFF', JSON.stringify(o));
    log_(ACTOR_, 'החזרה לאפליקציה', m.name);
    return {id: id};
  }
  return {err: 'bad'};
}
function pmOff_(id, name) {
  const use = pmUse_(id, name, true), o = off_(), md = mdev_();
  o[id] = today_(); P.setProperty('OFF', JSON.stringify(o));
  if (md[id]) { delete md[id]; P.setProperty('MDEV', JSON.stringify(md)); }
  return use;
}
/** איפה האדם מופיע מהיום והלאה. go=true: גם מפנה אותו משם. man=1: שם דומה או גיליון ידני – רק מדווחים */
function pmUse_(id, name, go) {
  const out = [], t = today_(), nm = name.trim(), ws = nm.split(/\s+/);
  const like = v => { const w = String(v).trim().split(/[\s,/+&]+/); return ws.every(x => w.indexOf(x) >= 0); };
  const all = kib_(), chg = [];
  Object.keys(all).filter(d => d >= t).sort().forEach(d => ['a', 'h'].forEach(sec => (all[d][sec] || []).forEach(r => {
    if (!r.p || !(r.m === id || (!r.m && r.p.trim() === nm))) return;
    out.push({t: 'kib', d: d, l: r.l});
    if (go) { r.p = ''; delete r.m; delete r.c; delete r.st; delete r.sa; if (chg.indexOf(d) < 0) chg.push(d); }
  })));
  if (chg.length) {
    P.setProperty('KIB', JSON.stringify(all));
    chg.forEach(d => { try { kibLog_(d, all[d]); } catch (err) { console.error(err); } });
  }
  const ds = dutySheet_(), dv = ds.getDataRange().getValues();
  let dc = false;
  for (let i = 1; i < dv.length; i++) {
    const mo = dstr_(dv[i][0]).slice(0, 7);
    if (!mo || mo < t.slice(0, 7)) continue;
    [2, 3].forEach(c => {
      const v = String(dv[i][c] || '').trim();
      if (!v) return;
      const o = {t: 'duty', mo: mo, r: String(dv[i][1]).trim(), b: c === 3 ? 1 : 0};
      if (v === nm) { out.push(o); if (go) { ds.getRange(i + 1, c + 1).setValue(''); dc = true; } }
      else if (like(v)) out.push(Object.assign(o, {man: 1, v: v}));
    });
  }
  if (dc) CacheService.getScriptCache().remove('duty');
  const ks = kidSheet_(), kv = ks.getDataRange().getValues();
  for (let i = 1; i < kv.length; i++) {
    const d = dstr_(kv[i][1]), mid = String(kv[i][9]);
    if (!kv[i][0] || d < t || !(mid === id || (!mid && String(kv[i][3]).trim() === nm))) continue;
    out.push({t: 'kid', d: d, s: String(kv[i][2])});
    if (go && !mid) ks.getRange(i + 1, 10).setValue(id);
  }
  yzAll_().forEach(y => { if (y.m === id) out.push({t: 'yz', n: y.n}); });
  roles_().forEach(r => { if ([r.o, r.p, r.b].some(like)) out.push({t: 'role', r: r.r, man: 1}); });
  return out;
}
/** הוספה או תיקון של אדם. שינוי שם מתעדכן גם בשיבוצים, בתורנויות ובאזכרות הבאים */
function memSave_(b) {
  const name = clip_(String(b.name || '').trim(), 40), phone = clip_(String(b.phone || '').replace(/[^\d+]/g, ''), 15);
  if (!name) return {err: 'bad'};
  const s = memSheet_(), all = membersAll_();
  const dup = all.filter(m => m.name.trim() === name && m.id !== String(b.id || ''))[0];
  if (dup) return {err: dup.off ? 'dupoff' : 'dup'};
  if (b.id) {
    const f = rowOf_(s, b.id);
    if (!f) return {err: 'bad'};
    const old = String(f.r[1]);
    s.getRange(f.i, 2, 1, 2).setValues([[txt_(name), txt_(phone)]]);
    if (b.note !== undefined) s.getRange(f.i, 5).setValue(txt_(clip_(b.note, 100)));
    if (old !== name) { try { memRename_(String(b.id), old.trim(), name); } catch (err) { console.error(err); } }
    log_(ACTOR_, 'עדכון מתפלל', old + (old !== name ? ' → ' + name : '') + (phone ? ' · ' + phone : ''));
    return {id: String(b.id)};
  }
  if (all.length >= 1000) return {err: 'max'};
  const id = 'm' + uid_();
  s.appendRow([id, txt_(name), txt_(phone), txt_(newTok_()), txt_(clip_(b.note, 100)), new Date()]);
  log_(ACTOR_, 'מתפלל חדש', name);
  return {id: id};
}
function memRename_(id, old, name) {
  const t = today_(), all = kib_(), chg = [];
  Object.keys(all).filter(d => d >= t).forEach(d => ['a', 'h'].forEach(sec => (all[d][sec] || []).forEach(r => {
    if (r.p && r.m === id) { r.p = name; if (chg.indexOf(d) < 0) chg.push(d); }
  })));
  if (chg.length) { P.setProperty('KIB', JSON.stringify(all)); chg.forEach(d => kibLog_(d, all[d])); }
  const ds = dutySheet_(), dv = ds.getDataRange().getValues();
  for (let i = 1; i < dv.length; i++) if (dstr_(dv[i][0]).slice(0, 7) >= t.slice(0, 7)) [2, 3].forEach(c => { if (String(dv[i][c]).trim() === old) ds.getRange(i + 1, c + 1).setValue(txt_(name)); });
  CacheService.getScriptCache().remove('duty');
  const ys = yzSheet_(), yv = ys.getDataRange().getValues();
  for (let i = 1; i < yv.length; i++) if (String(yv[i][5]) === id && String(yv[i][6]).trim() === old) ys.getRange(i + 1, 7).setValue(txt_(name));
}

/* ===================== תרומות (גזבר / יו״ר / כרטיס אישי) ===================== */
// קודים ב-Script Properties (דוד מזין בעצמו, לפחות 6 ספרות, שונים זה מזה ומקוד הגבאי):
//   APIN – מנהל על: כל הרשאות הגבאי, הגזבר והיו״ר.
//   TPIN – גזבר: רושם התחייבויות, תשלומים, קבלות ומתפללים.  CPIN – יו״ר: צפייה בהכל ודוחות, בלי עריכה.
// כלל: לא מוחקים תנועות. טעות מתקנים ב"ביטול" – תנועה הפוכה עם סיבה. כל פעולה נרשמת ביומן.
const MEM_H_ = ['id', 'שם', 'טלפון', 'קישור אישי', 'הערה', 'נוצר'];
const TX_H_ = ['id', 'תאריך', 'מתפלל id', 'שם', 'סוג', 'קטגוריה', 'פירוט', 'חובה', 'זכות', 'אמצעי', 'קבלה', 'מבטל את', 'נרשם ע״י', 'זמן רישום'];
const LOG_H_ = ['זמן', 'תפקיד', 'פעולה', 'פרטים'];
const KIND_ = {pledge: 'התחייבות', pay: 'תשלום', open: 'יתרת פתיחה', void: 'ביטול'};
const KIND_REV_ = {'התחייבות': 'pledge', 'תשלום': 'pay', 'יתרת פתיחה': 'open', 'ביטול': 'void'};
const ROLE_HE_ = {treasurer: 'גזבר', chair: 'יו״ר', gabbai: 'גבאי', admin: 'מנהל על', kid: 'אחראי קידושים'};
let ACTOR_ = 'treasurer'; // מי מבצע את פעולת הכספים הנוכחית (גזבר או מנהל על)
const FIN_ACTS_ = ['fin', 'mem', 'delmem', 'tx', 'txb', 'void', 'rcpt', 'retok', 'donok', 'donno', 'donrc', 'bank'];

function memSheet_() { return sheet_('מתפללים', MEM_H_); }
function txSheet_() { return sheet_('תנועות', TX_H_); }
function logSheet_() { return sheet_('יומן', LOG_H_); }
/** ערך שיישמר כטקסט בגיליון (שלא יהפוך לתאריך / יאבד אפס מוביל) */
function txt_(v) { const s = String(v == null ? '' : v); return s ? "'" + s : ''; }
function dstr_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || ''); }
function ms_(v) { return v instanceof Date ? v.getTime() : +v || 0; }
function uid_() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
function newTok_() { return Utilities.getUuid().replace(/-/g, ''); }

function role_(pin) {
  pin = String(pin || '');
  if (!pin) return null;
  const t = String(P.getProperty('TPIN') || ''), c = String(P.getProperty('CPIN') || ''), a = String(P.getProperty('APIN') || ''), k = String(P.getProperty('KPIN') || '');
  if (a.length >= 6 && pin === a) return 'admin';
  if (k.length >= 6 && pin === k) return 'kid';
  if (t.length >= 6 && pin === t) return 'treasurer';
  if (c.length >= 6 && pin === c) return 'chair';
  if (pin === String(P.getProperty('PIN'))) return 'gabbai';
  return null;
}
/** אחרי 30 קודים שגויים – נעילה לרבע שעה */
function locked_() { return +(CacheService.getScriptCache().get('fails') || 0) >= 30; }
function fail_() { const c = CacheService.getScriptCache(); c.put('fails', String(+(c.get('fails') || 0) + 1), 900); }
function log_(role, act, det) { logSheet_().appendRow([new Date(), ROLE_HE_[role] || role, act, clip_(det, 300)]); }

/** כל מי שברשימה, גם מי שהוסר (off) – לכספים בלבד */
function membersAll_() {
  const off = off_();
  return memSheet_().getDataRange().getValues().slice(1).filter(r => r[0])
    .map(r => ({id: String(r[0]), name: String(r[1]), phone: String(r[2]), tok: String(r[3]), note: String(r[4]), off: !!off[String(r[0])]}));
}
/** הפעילים: אלפון, שיבוצים, קישורים אישיים, אזכרות וקידושים */
function members_() { return membersAll_().filter(m => !m.off); }
function txs_() {
  return txSheet_().getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), date: dstr_(r[1]), m: String(r[2]), k: KIND_REV_[String(r[4])] || 'pledge', cat: String(r[5]),
    desc: String(r[6]), dr: +r[7] || 0, cr: +r[8] || 0, meth: String(r[9]), rcpt: String(r[10]), ref: String(r[11]), at: ms_(r[13])
  }));
}
function fin_(role) {
  const mem = membersAll_().map(m => role === 'treasurer' || role === 'admin' ? m : {id: m.id, name: m.name, phone: m.phone, note: m.note, off: m.off});
  const log = logSheet_().getDataRange().getValues().slice(1).slice(-300).reverse()
    .map(r => ({at: ms_(r[0]), who: String(r[1]), act: String(r[2]), det: String(r[3])}));
  const full = role === 'treasurer' || role === 'admin';
  const dons = dons_().slice(-300).reverse().map(x => full ? x : Object.assign({}, x, {idn: ''}));
  return {ok: true, role: role, members: mem, tx: txs_(), log: log, dons: dons, bank: bank_()};
}
function card_(tok) {
  if (!/^[a-f0-9]{32}$/.test(tok)) return {ok: false, err: 'card'};
  const m = members_().filter(x => x.tok === tok)[0];
  if (!m) return {ok: false, err: 'card'};
  const tx = txs_().filter(t => t.m === m.id)
    .map(t => ({id: t.id, date: t.date, k: t.k, cat: t.cat, desc: t.desc, dr: t.dr, cr: t.cr, meth: t.meth, rcpt: t.rcpt, ref: t.ref, at: t.at}));
  const dons = dons_().filter(x => x.m === m.id).slice(-10).reverse().map(donPub_);
  return {ok: true, id: m.id, name: m.name, tx: tx, dons: dons};
}
function rowOf_(s, id) {
  const rows = s.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === String(id)) return {i: i + 1, r: rows[i]};
  return null;
}

/* ===== צילום כרטיס נדרים: Claude קורא את כרטיס הנייר, הגזבר בודק ומאשר =====
   המפתח: Script Property ‏AIKEY (מפתח API של Anthropic). דוד מזין אותו בעצמו. בלעדיו הכפתור מחזיר 'noai'.
   כלום לא נשמר כאן: מחזירים שורות לבדיקה, והשמירה עוברת ב-txb. */
const SCAN_PROMPT_ = [
  'You read a photo of a handwritten pledge card (כרטיס נדרים) from a Yemenite synagogue in Israel. The writing is Hebrew.',
  'The card usually has a member name at the top and a table with columns such as: תאריך (date), פירוט (what), חובה (pledged, owed), זכות (paid), יתרה (running balance). Some cards have fewer columns or none.',
  'Return one row per written line, top to bottom, in the order written. Do not invent lines. Skip crossed-out lines and mention them in notes.',
  'kind: "pledge" for an amount in the חובה column or a line that is clearly a pledge (עלייה, מי שברך, נדר, הקדשה, תרומה...). "payment" for an amount in the זכות column or a line marked שולם / תשלום / קבלה. "balance_debt" or "balance_credit" for a carried-over balance line (יתרה, יתרה מועברת, מכרטיס קודם): debt when the member owes, credit when he paid ahead.',
  'when: the date exactly as written (Gregorian like 12.10.25, a Hebrew date like כ"ג תשרי, or a parasha or holiday name like וישלח or שמחת תורה). Empty string if there is none.',
  'date: ISO YYYY-MM-DD only when "when" is a full Gregorian date (Israeli order: day.month.year; a two-digit year means 20xx). Otherwise an empty string: do not convert Hebrew dates, parasha names or holidays.',
  'what: a short Hebrew description as written (for example עלייה, מי שברך, נדר). For a payment: the method if written (מזומן, צ׳ק, העברה, ביט, אשראי) and any receipt number in note.',
  'amount: the amount in shekels as a positive number.',
  'running / has_running: the number in the יתרה column on that line, if one is written. Positive means the member owes; use a negative number if it is marked as credit (זכות). has_running is false when that cell is empty.',
  'unsure: true when any part of the line was hard to read or you had to guess.',
  'name: the member name on the card, or an empty string. has_balance / balance: the last balance written on the card (positive = owes).',
  'notes: a short note in Hebrew about anything unclear, or an empty string. If the image is not a pledge card, return no rows and say so in notes.'
].join('\n');
const SCAN_SCHEMA_ = {
  type: 'object', additionalProperties: false, required: ['name', 'rows', 'has_balance', 'balance', 'notes'],
  properties: {
    name: {type: 'string'},
    rows: {type: 'array', items: {
      type: 'object', additionalProperties: false,
      required: ['when', 'date', 'kind', 'what', 'amount', 'note', 'has_running', 'running', 'unsure'],
      properties: {
        when: {type: 'string'}, date: {type: 'string'},
        kind: {type: 'string', enum: ['pledge', 'payment', 'balance_debt', 'balance_credit']},
        what: {type: 'string'}, amount: {type: 'number'}, note: {type: 'string'},
        has_running: {type: 'boolean'}, running: {type: 'number'}, unsure: {type: 'boolean'}
      }
    }},
    has_balance: {type: 'boolean'}, balance: {type: 'number'}, notes: {type: 'string'}
  }
};
function scan_(b) {
  if (locked_()) return {ok: false, err: 'locked'};
  const role = role_(b.pin);
  if (!role) { fail_(); return {ok: false, err: 'pin'}; }
  if (role !== 'treasurer' && role !== 'admin') return {ok: false, err: 'role'};
  const key = String(P.getProperty('AIKEY') || '').trim();
  if (!key) return {ok: false, err: 'noai'};
  const img = String(b.img || ''), mt = b.mt === 'image/png' ? 'image/png' : 'image/jpeg';
  if (img.length < 1000 || img.length > 5e6 || !/^[A-Za-z0-9+/]+=*$/.test(img)) return {ok: false, err: 'bad'};
  const cache = CacheService.getScriptCache(), ck = 'scan|' + today_(), used = +(cache.get(ck) || 0);
  if (used >= 100) return {ok: false, err: 'max'};
  cache.put(ck, String(used + 1), 21600);
  const req = {
    model: 'claude-opus-5-5', max_tokens: 16000, fallbacks: 'default', system: SCAN_PROMPT_,
    output_config: {effort: 'medium', format: {type: 'json_schema', schema: SCAN_SCHEMA_}},
    messages: [{role: 'user', content: [
      {type: 'image', source: {type: 'base64', media_type: mt, data: img}},
      {type: 'text', text: 'היום ' + today_() + '. קרא את כרטיס הנדרים שבתמונה.'}
    ]}]
  };
  const call = withFb => UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: Object.assign({'x-api-key': key, 'anthropic-version': '2026-10-21'}, withFb ? {'anthropic-beta': 'server-side-fallback-2026-07-01'} : {}),
    payload: JSON.stringify(withFb ? req : Object.assign({}, req, {fallbacks: undefined}))
  });
  let r = call(true);
  if (r.getResponseCode() === 400) r = call(false);  // אם ה-fallback לא נתמך – בלעדיו
  const code = r.getResponseCode();
  if (code !== 200) {
    console.error('scan ' + code + ' ' + r.getContentText().slice(0, 500));
    return {ok: false, err: code === 401 || code === 403 ? 'aikey' : code === 429 || code >= 500 ? 'busy' : 'ai'};
  }
  let o;
  try {
    const j = JSON.parse(r.getContentText());
    if (j.stop_reason === 'refusal' || j.stop_reason === 'max_tokens') return {ok: false, err: 'ai'};
    const t = (j.content || []).filter(c => c.type === 'text').map(c => c.text).join('');
    o = JSON.parse(t);
  } catch (err) { console.error(err); return {ok: false, err: 'ai'}; }
  const n2 = v => Math.round((+v || 0) * 100) / 100;
  const rows = (Array.isArray(o.rows) ? o.rows : []).slice(0, 80).map(x => ({
    when: clip_(x.when, 40), date: /^\d{4}-\d\d-\d\d$/.test(String(x.date || '')) ? String(x.date) : '',
    kind: ['pledge', 'payment', 'balance_debt', 'balance_credit'].indexOf(x.kind) >= 0 ? x.kind : 'pledge',
    what: clip_(x.what, 30), amt: Math.abs(n2(x.amount)), note: clip_(x.note, 80),
    run: x.has_running ? n2(x.running) : null, unsure: !!x.unsure
  })).filter(x => x.amt > 0 && x.amt <= 1e6);
  log_(role, 'צילום כרטיס', clip_(o.name, 40) + ' · ' + rows.length + ' שורות');
  return {ok: true, scan: {name: clip_(o.name, 40), rows: rows, bal: o.has_balance ? n2(o.balance) : null, notes: clip_(o.notes, 300)}};
}

/** פעולות גזבר. מחזיר {err} או {id} */
function finAct_(b) {
  if (b.a === 'fin') return null;
  if (b.a === 'mem') return memSave_(b);
  if (b.a === 'delmem') {
    // מוחקים לצמיתות רק מתפלל שאין לו אף תנועה (למשל: איש קשר שיובא ואינו מתפלל)
    if (txs_().some(t => t.m === String(b.id || ''))) return {err: 'used'};
    const s = memSheet_(), f = rowOf_(s, b.id);
    if (!f) return {err: 'bad'};
    pmOff_(String(b.id), String(f.r[1]));
    s.deleteRow(f.i);
    log_(ACTOR_, 'מחיקת מתפלל לצמיתות', String(f.r[1]));
    return {id: ''};
  }
  if (b.a === 'retok') {
    const s = memSheet_(), f = rowOf_(s, b.id);
    if (!f) return {err: 'bad'};
    s.getRange(f.i, 4).setValue(txt_(newTok_()));
    log_(ACTOR_, 'קישור אישי חדש', String(f.r[1]) + ' (הקישור הקודם בוטל)');
    return {id: String(b.id)};
  }
  if (b.a === 'tx') {
    const k = String(b.k || ''), amt = Math.round(+b.amt * 100) / 100, date = String(b.date || '');
    const m = membersAll_().filter(x => x.id === String(b.m || ''))[0];
    if (!m || ['pledge', 'pay', 'open'].indexOf(k) < 0 || !(amt > 0 && amt <= 1e6) || !/^\d{4}-\d\d-\d\d$/.test(date)) return {err: 'bad'};
    const dr = (k === 'pledge' || (k === 'open' && b.side !== 'credit')) ? amt : 0, cr = dr ? 0 : amt;
    const id = 't' + uid_(), cat = k === 'pledge' ? clip_(b.cat, 20) : '', desc = clip_(String(b.desc || '').trim(), 80);
    txSheet_().appendRow([id, txt_(date), m.id, m.name, KIND_[k], cat, desc, dr, cr, k === 'pay' ? clip_(b.meth, 20) : '',
      k === 'pay' ? txt_(clip_(String(b.rcpt || '').trim(), 20)) : '', '', ROLE_HE_[ACTOR_], new Date()]);
    log_(ACTOR_, 'רישום ' + KIND_[k] + (k === 'open' ? (dr ? ' (חוב)' : ' (זכות)') : ''),
      m.name + ' · ' + amt + ' ₪ · ' + date + (cat ? ' · ' + cat : '') + (desc ? ' · ' + desc : ''));
    return {id: id};
  }
  if (b.a === 'txb') {
    // כמה רישומים בבת אחת, אחרי שהגזבר בדק את מה שנקרא מכרטיס מצולם
    const m = membersAll_().filter(x => x.id === String(b.m || ''))[0], rows = Array.isArray(b.rows) ? b.rows : [];
    if (!m || !rows.length || rows.length > 80) return {err: 'bad'};
    const out = [], now = new Date(), who = ROLE_HE_[ACTOR_];
    let pl = 0, pd = 0;
    for (const x of rows) {
      const k = String(x.k || ''), amt = Math.round(+x.amt * 100) / 100, date = String(x.date || '');
      if (['pledge', 'pay', 'open'].indexOf(k) < 0 || !(amt > 0 && amt <= 1e6) || !/^\d{4}-\d\d-\d\d$/.test(date) || date > today_()) return {err: 'bad'};
      const dr = (k === 'pledge' || (k === 'open' && x.side !== 'credit')) ? amt : 0, cr = dr ? 0 : amt;
      if (k === 'pledge') pl += amt; if (k === 'pay') pd += amt;
      out.push(['t' + uid_(), txt_(date), m.id, m.name, KIND_[k], k === 'pledge' ? clip_(x.cat, 20) : '', clip_(String(x.desc || '').trim(), 80), dr, cr,
        k === 'pay' ? clip_(x.meth, 20) : '', k === 'pay' ? txt_(clip_(String(x.rcpt || '').trim(), 20)) : '', '', who, now]);
    }
    const s = txSheet_();
    s.getRange(s.getLastRow() + 1, 1, out.length, TX_H_.length).setValues(out);
    log_(ACTOR_, 'רישום מכרטיס מצולם', m.name + ' · ' + out.length + ' שורות' + (pl ? ' · התחייבויות ' + pl + ' ₪' : '') + (pd ? ' · תשלומים ' + pd + ' ₪' : ''));
    return {id: m.id};
  }
  if (b.a === 'void') {
    const reason = clip_(String(b.reason || '').trim(), 80), all = txs_(), t = all.filter(x => x.id === String(b.id || ''))[0];
    if (!t || t.k === 'void' || !reason || all.some(x => x.ref === t.id)) return {err: 'bad'};
    const m = membersAll_().filter(x => x.id === t.m)[0], name = m ? m.name : '';
    const id = 't' + uid_();
    // התנועה ההפוכה מקבלת את תאריך המקור, כדי שהדוחות לפי תקופה יישארו מאוזנים
    txSheet_().appendRow([id, txt_(t.date), t.m, name, KIND_.void, t.cat, 'ביטול: ' + reason, t.cr, t.dr, '', '', t.id, ROLE_HE_[ACTOR_], new Date()]);
    log_(ACTOR_, 'ביטול ' + (KIND_[t.k] || ''), name + ' · ' + (t.dr || t.cr) + ' ₪ · ' + t.date + ' · סיבה: ' + reason);
    return {id: id};
  }
  if (b.a === 'donok' || b.a === 'donno' || b.a === 'donrc' || b.a === 'bank') return donAct_(b);
  if (b.a === 'rcpt') {
    const no = clip_(String(b.no || '').trim(), 20), s = txSheet_(), f = rowOf_(s, b.id);
    if (!f || String(f.r[4]) !== KIND_.pay) return {err: 'bad'};
    const old = String(f.r[10] || '');
    s.getRange(f.i, 11).setValue(txt_(no));
    log_(ACTOR_, 'קבלה', String(f.r[3]) + ' · ' + (+f.r[8] || 0) + ' ₪ · ' + (old ? old + ' → ' : '') + (no || '(נמחק)'));
    return {id: String(b.id)};
  }
  return {err: 'bad'};
}

/* ===================== תרומה בהעברה בנקאית ===================== */
// התורם מעביר לחשבון העמותה ומדווח באפליקציה. הגזבר מקבל התראה, בודק בבנק, מפיק קבלה בתקבול ורושם את מספרה.
// קבלה לא יוצאת לפני שהגזבר אישר שהכסף הגיע (כל קבלה לפי סעיף 46 מדווחת לרשות המסים). הת״ז גלויה רק לגזבר ולמנהל העל.
const DON_H_ = ['id', 'זמן דיווח', 'שם לקבלה', 'ת״ז', 'טלפון', 'מייל', 'סכום', 'תאריך העברה', 'מטרה', 'הערה', 'מתפלל id', 'מכשיר', 'מצב', 'קבלה', 'טופל ע״י', 'זמן טיפול', 'הערת גזבר', 'תנועה id'];
const DON_CATS_ = ['תרומה כללית', 'תשלום יתרה', 'נדר', 'קידוש / סעודה שלישית', 'הנצחה / אזכרה', 'אחר'];
const DON_TX_CAT_ = {'תרומה כללית': 'תרומה', 'נדר': 'נדר', 'קידוש / סעודה שלישית': 'תרומה', 'הנצחה / אזכרה': 'הקדשה', 'אחר': 'אחר'};
const DON_ST_ = {'ממתין': 'new', 'התקבל': 'ok', 'לא נמצא': 'no'};
function donSheet_() { return sheet_('דיווחי העברה', DON_H_); }
function tdev_() { try { return JSON.parse(P.getProperty('TDEV') || '[]') || []; } catch (e) { return []; } }
function tdevAdd_(dev) { const l = tdev_().filter(x => x !== dev); l.unshift(dev); P.setProperty('TDEV', JSON.stringify(l.slice(0, 6))); }
function bank_() { try { return JSON.parse(P.getProperty('BANK') || 'null'); } catch (e) { return null; } }
/** ספרת ביקורת של ת״ז / ח״פ */
function idOk_(v) {
  v = String(v || '');
  if (!/^\d{5,9}$/.test(v)) return false;
  v = ('000000000' + v).slice(-9);
  let sum = 0;
  for (let i = 0; i < 9; i++) { let d = +v[i] * (i % 2 + 1); sum += d > 9 ? d - 9 : d; }
  return sum % 10 === 0;
}
function dons_() {
  return donSheet_().getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), at: ms_(r[1]), name: String(r[2]), idn: String(r[3]), phone: String(r[4]), email: String(r[5]),
    amt: +r[6] || 0, date: dstr_(r[7]), cat: String(r[8]), note: String(r[9]), m: String(r[10]), dev: String(r[11]),
    st: DON_ST_[String(r[12])] || 'new', rc: String(r[13]), by: String(r[14]), dt: ms_(r[15]), why: String(r[16]), tx: String(r[17])
  }));
}
function donPub_(x) { return {id: x.id, amt: x.amt, date: x.date, cat: x.cat, st: x.st, rc: x.rc, why: x.st === 'no' ? x.why : ''}; }
function donMine_(dev) { return dev ? dons_().filter(x => x.dev === dev).slice(-10).reverse().map(donPub_) : []; }
function donAdd_(b) {
  const c = CacheService.getScriptCache(), dev = clip_(b.dev, 30);
  if (+(c.get('donh') || 0) >= 40 || (dev && +(c.get('dond' + dev) || 0) >= 6)) return {err: 'many'};
  const amt = Math.round(+b.amt * 100) / 100, date = String(b.date || ''), cat = String(b.cat || ''), norc = !!b.norc;
  const name = clip_(String(b.name || '').trim(), 50), idn = String(b.idn || '').replace(/\D/g, '');
  const phone = clip_(String(b.phone || '').replace(/[^\d+]/g, ''), 15), email = clip_(String(b.email || '').trim(), 80);
  const lim = Utilities.formatDate(new Date(Date.now() - 90 * 864e5), TZ, 'yyyy-MM-dd'), tmr = Utilities.formatDate(new Date(Date.now() + 864e5), TZ, 'yyyy-MM-dd');
  if (!(amt >= 1 && amt <= 100000) || !/^\d{4}-\d\d-\d\d$/.test(date) || date < lim || date > tmr || DON_CATS_.indexOf(cat) < 0 || name.length < 2) return {err: 'bad'};
  if (!norc && !idOk_(idn)) return {err: 'idn'};
  if (!norc && !phone && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return {err: 'contact'};
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return {err: 'contact'};
  let mid = '';
  if (b.tok) { const r = card_(String(b.tok)); if (r.ok) mid = r.id; }
  const id = 'd' + uid_();
  donSheet_().appendRow([id, new Date(), txt_(name), norc ? '' : txt_(idn), txt_(phone), txt_(email), amt, txt_(date), cat,
    clip_(String(b.note || '').trim(), 120), mid, dev, 'ממתין', '', '', '', '', '']);
  c.put('donh', String(+(c.get('donh') || 0) + 1), 3600);
  if (dev) c.put('dond' + dev, String(+(c.get('dond' + dev) || 0) + 1), 3600);
  try { push_({devices: tdev_()}, 'דיווח על העברה: ' + name, amt + ' ₪ · ' + cat + ' · לבדוק בבנק ולהפיק קבלה'); } catch (err) { console.error(err); }
  return {id: id};
}
/** פעולות הגזבר על דיווחי העברה ופרטי החשבון */
function donAct_(b) {
  if (b.a === 'bank') {
    const f = k => clip_(String((b.bank || {})[k] || '').trim(), k === 'x' ? 200 : 60);
    const v = {n: f('n'), b: f('b'), br: f('br'), ac: f('ac'), x: f('x')};
    if (!v.n && !v.ac) P.deleteProperty('BANK'); else P.setProperty('BANK', JSON.stringify(v));
    log_(ACTOR_, 'פרטי חשבון לתרומות', v.ac ? v.b + ' · ' + v.br + ' · ' + v.ac : '(נמחק)');
    return null;
  }
  const s = donSheet_(), f = rowOf_(s, b.id);
  if (!f) return {err: 'bad'};
  const x = dons_().filter(d => d.id === String(b.id))[0], rc = clip_(String(b.rc || '').trim(), 20);
  const who = ROLE_HE_[ACTOR_], tell = (t, c) => { if (x.dev) try { push_({devices: [x.dev]}, t, c); } catch (err) { console.error(err); } };
  if (b.a === 'donrc') {
    if (x.st !== 'ok' || !rc) return {err: 'bad'};
    s.getRange(f.i, 14).setValue(txt_(rc));
    if (x.tx) { const t = rowOf_(txSheet_(), x.tx); if (t) txSheet_().getRange(t.i, 11).setValue(txt_(rc)); }
    log_(ACTOR_, 'קבלה להעברה', x.name + ' · ' + x.amt + ' ₪ · ' + rc);
    tell('הקבלה על התרומה יצאה ✓', 'קבלה מס׳ ' + rc + ' על ' + x.amt + ' ₪. תודה רבה!');
    return {id: x.id};
  }
  if (x.st !== 'new') return {err: 'done'};
  if (b.a === 'donno') {
    const why = clip_(String(b.why || '').trim(), 80);
    if (!why) return {err: 'bad'};
    s.getRange(f.i, 13, 1, 5).setValues([['לא נמצא', '', who, new Date(), why]]);
    log_(ACTOR_, 'העברה לא נמצאה', x.name + ' · ' + x.amt + ' ₪ · ' + why);
    tell('לגבי ההעברה ששלחת', 'הגזבר: ' + why + '. אפשר לפנות אליו לבירור');
    return {id: x.id};
  }
  // donok: הכסף הגיע. אם התורם מתפלל ברשימה – נרשם בכרטיס שלו (התחייבות + תשלום, או רק תשלום ליתרה)
  let mid = String(b.m || '');
  const m = mid ? membersAll_().filter(q => q.id === mid)[0] : null;
  if (mid && !m) return {err: 'bad'};
  let txid = '';
  if (m) {
    const desc = clip_(x.cat === 'קידוש / סעודה שלישית' ? x.cat : (x.note || ''), 80);
    if (x.cat !== 'תשלום יתרה') {
      txSheet_().appendRow(['t' + uid_(), txt_(x.date), m.id, m.name, KIND_.pledge, DON_TX_CAT_[x.cat] || 'תרומה', desc, x.amt, 0, '', '', '', who, new Date()]);
    }
    txid = 't' + uid_();
    txSheet_().appendRow([txid, txt_(x.date), m.id, m.name, KIND_.pay, '', 'העברה בנקאית · דיווח באפליקציה', 0, x.amt, 'העברה', txt_(rc), '', who, new Date()]);
  }
  s.getRange(f.i, 11).setValue(m ? m.id : '');
  s.getRange(f.i, 13, 1, 4).setValues([['התקבל', txt_(rc), who, new Date()]]);
  s.getRange(f.i, 18).setValue(txid);
  log_(ACTOR_, 'העברה התקבלה', x.name + ' · ' + x.amt + ' ₪ · ' + x.cat + (m ? ' · נרשם בכרטיס של ' + m.name : '') + (rc ? ' · קבלה ' + rc : ''));
  tell('התרומה התקבלה ✓', x.amt + ' ₪ · ' + (rc ? 'קבלה מס׳ ' + rc + ' נשלחת אליך מתקבול' : 'הקבלה תישלח אליך בקרוב') + '. תודה רבה!');
  return {id: x.id};
}

/* ===================== התראות ===================== */

/** רץ כל 10 דקות: כ-30 דקות לפני תפילה בלי מניין – התראה לכולם */
function checkMinyan() {
  const now = Date.now();
  if (isShabbat_(now)) return;
  const t = ymd_(now), rows = attRows_(), sent = P.getProperties();
  Object.keys(sent).forEach(k => { if ((k.indexOf('N|') === 0 || k.indexOf('KR|') === 0) && k.slice(k.indexOf('|') + 1, k.indexOf('|') + 11) < t) P.deleteProperty(k); });
  try { kibRemind_(now); } catch (err) { console.error(err); }
  prayersOn_(t).forEach(p => {
    const mins = (p.ms - now) / 6e4;
    if (mins <= 20 || mins > 35 || sent['N|' + p.k]) return;
    const n = rows.filter(r => String(r[0]) === p.k).reduce((x, r) => x + (+r[3] || 0), 0);
    P.setProperty('N|' + p.k, '1');
    if (n >= 10) return;
    push_({all: true}, 'חסרים ' + (10 - n) + ' למניין', p.name + ' ב-' + hm_(p.ms) + '. מי מגיע? לחצו "אני מגיע" באפליקציה');
  });
}

/** target: {all:true} או {devices:[...]}. רושם את ההתראה ושולח push ריק; הטלפון מושך את התוכן מ-inbox */
function push_(target, heading, content) {
  if (isShabbat_(Date.now())) return 'skip: shabbat/yom tov';
  if (!P.getProperty('VAPID_D')) return 'skip: vapid not set';
  const to = target.devices ? target.devices.filter(Boolean) : null, ex = target.except || [];
  if (to && !to.length) return 'skip: no devices';
  const list = JSON.parse(P.getProperty('NOTIFS') || '[]');
  list.unshift({id: 'n' + Date.now(), ts: Date.now(), t: clip_(heading, 80), b: clip_(content, 200), to: to});
  P.setProperty('NOTIFS', JSON.stringify(list.slice(0, 20)));
  const s = subSheet_(), rows = s.getDataRange().getValues().slice(1)
    .map((r, i) => ({row: i + 2, d: String(r[0]), ep: String(r[1])}))
    .filter(r => r.ep && (!to || to.indexOf(r.d) >= 0) && ex.indexOf(r.d) < 0);
  if (!rows.length) return 'skip: no subscribers';
  const reqs = rows.map(r => {
    const aud = r.ep.match(/^https:\/\/[^/]+/)[0];
    return {url: r.ep, method: 'post', muteHttpExceptions: true, payload: '',
      headers: {TTL: '7200', Urgency: 'high', Authorization: 'vapid t=' + vapidJwt_(aud) + ', k=' + vapidPublic_()}};
  });
  const res = UrlFetchApp.fetchAll(reqs), gone = [];
  let ok = 0;
  res.forEach((r, i) => { const code = r.getResponseCode(); if (code >= 200 && code < 300) ok++; else if (code === 404 || code === 410) gone.push(rows[i].row); });
  gone.sort((a, b) => b - a).forEach(row => s.deleteRow(row));
  return 'sent ' + ok + '/' + rows.length + (gone.length ? ', removed ' + gone.length : '');
}
function subSheet_() { return sheet_('מנויים', ['מכשיר', 'כתובת', 'נוצר']); }
/** ההתראה האחרונה למכשיר הזה (עד 3 שעות אחורה) – הטלפון מציג אותה כשמגיע push */
function inbox_(d) {
  const list = JSON.parse(P.getProperty('NOTIFS') || '[]'), min = Date.now() - 3 * 36e5;
  const n = list.filter(x => x.ts > min && (!x.to || x.to.indexOf(d) >= 0))[0];
  return n ? {id: n.id, t: n.t, b: n.b} : null;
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

/* ===================== Web Push (VAPID / ES256 על P-256) ===================== */
// מימוש עצמאי של חתימת ES256 עם BigInt, כי ב-Apps Script אין קריפטוגרפיה של עקומים אליפטיים.
// המפתח הפרטי נוצר בתוך השרת (vapidSetup) ונשמר ב-Script Properties בלבד.
const B0_ = BigInt(0), B1_ = BigInt(1), B2_ = BigInt(2), B3_ = BigInt(3), B4_ = BigInt(4), B8_ = BigInt(8);
const EC_ = (() => {
  const p = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
  const n = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
  const G = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
             BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5'), B1_];
  const md = (a, m) => { const r = a % m; return r < B0_ ? r + m : r; };
  const pw = (b, e, m) => { let r = B1_; b = md(b, m); while (e > B0_) { if (e & B1_) r = r * b % m; b = b * b % m; e >>= B1_; } return r; };
  const inv = (a, m) => pw(a, m - B2_, m);
  function dbl(P) {
    const [X, Y, Z] = P; if (Y === B0_ || Z === B0_) return [B0_, B1_, B0_];
    const Z2 = Z * Z % p, M = B3_ * md((X - Z2) * (X + Z2), p) % p, Y2 = Y * Y % p, S = B4_ * X * Y2 % p;
    const X3 = md(M * M - B2_ * S, p), Y3 = md(M * (S - X3) - B8_ * Y2 * Y2, p), Z3 = B2_ * Y * Z % p;
    return [X3, Y3, Z3];
  }
  function add(P, Q) {
    if (P[2] === B0_) return Q; if (Q[2] === B0_) return P;
    const Z1s = P[2] * P[2] % p, Z2s = Q[2] * Q[2] % p;
    const U1 = P[0] * Z2s % p, U2 = Q[0] * Z1s % p, S1 = P[1] * Z2s % p * Q[2] % p, S2 = Q[1] * Z1s % p * P[2] % p;
    if (U1 === U2) return S1 === S2 ? dbl(P) : [B0_, B1_, B0_];
    const H = md(U2 - U1, p), R = md(S2 - S1, p), H2 = H * H % p, H3 = H2 * H % p, U1H2 = U1 * H2 % p;
    const X3 = md(R * R - H3 - B2_ * U1H2, p), Y3 = md(R * (U1H2 - X3) - S1 * H3, p), Z3 = H * P[2] % p * Q[2] % p;
    return [X3, Y3, Z3];
  }
  function mul(k, P) { let R = [B0_, B1_, B0_]; for (let i = BigInt(k.toString(2).length) - B1_; i >= B0_; i--) { R = dbl(R); if ((k >> i) & B1_) R = add(R, P); } return R; }
  function aff(P) { const zi = inv(P[2], p), zi2 = zi * zi % p; return [P[0] * zi2 % p, P[1] * zi2 % p * zi % p]; }
  return {p, n, G, md, inv, mul, aff};
})();

const hex32_ = x => x.toString(16).padStart(64, '0');
const bytesToHex_ = b => b.map(v => ((v + 256) % 256).toString(16).padStart(2, '0')).join('');
const hexToBytes_ = h => { const o = []; for (let i = 0; i < h.length; i += 2) { const v = parseInt(h.substr(i, 2), 16); o.push(v > 127 ? v - 256 : v); } return o; };
const b64u_ = bytes => Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
const sha256_ = bytes => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);

/** הרץ פעם אחת מהעורך: יוצר זוג מפתחות VAPID לשרת */
function vapidSetup() {
  if (P.getProperty('VAPID_D')) { Logger.log('קיים. מפתח ציבורי: ' + vapidPublic_()); return; }
  const seed = Utilities.newBlob(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Date.now()).getBytes();
  const d = EC_.md(BigInt('0x' + bytesToHex_(sha256_(seed))), EC_.n - B1_) + B1_;
  P.setProperty('VAPID_D', hex32_(d));
  Logger.log('נוצר. מפתח ציבורי: ' + vapidPublic_());
}
function vapidPublic_() {
  const h = P.getProperty('VAPID_D'); if (!h) return '';
  const cached = P.getProperty('VAPID_PUB'); if (cached) return cached;
  const Q = EC_.aff(EC_.mul(BigInt('0x' + h), EC_.G));
  const pub = b64u_(hexToBytes_('04' + hex32_(Q[0]) + hex32_(Q[1])));
  P.setProperty('VAPID_PUB', pub);
  return pub;
}
function es256Sign_(msgBytes) {
  const d = BigInt('0x' + P.getProperty('VAPID_D')), hb = sha256_(msgBytes), e = BigInt('0x' + bytesToHex_(hb));
  for (let ctr = 0; ctr < 50; ctr++) {
    const kb = Utilities.computeHmacSha256Signature(hb.concat([ctr]).concat(Utilities.newBlob(Utilities.getUuid()).getBytes()), hexToBytes_(hex32_(d)));
    const k = EC_.md(BigInt('0x' + bytesToHex_(kb)), EC_.n); if (k === B0_) continue;
    const r = EC_.md(EC_.aff(EC_.mul(k, EC_.G))[0], EC_.n); if (r === B0_) continue;
    const s = EC_.md(EC_.inv(k, EC_.n) * (e + r * d), EC_.n); if (s === B0_) continue;
    return hexToBytes_(hex32_(r) + hex32_(s));
  }
  throw new Error('sign failed');
}
function vapidJwt_(aud) {
  const cache = CacheService.getScriptCache(), ck = 'jwt|' + aud, hit = cache.get(ck);
  if (hit) return hit;
  const enc = o => b64u_(Utilities.newBlob(JSON.stringify(o)).getBytes());
  const unsigned = enc({typ: 'JWT', alg: 'ES256'}) + '.' + enc({aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'mailto:mishkan-shalom@users.noreply.github.com'});
  const jwt = unsigned + '.' + b64u_(es256Sign_(Utilities.newBlob(unsigned).getBytes()));
  cache.put(ck, jwt, 6 * 3600);
  return jwt;
}
/** שולח push ריק למנוי. מחזיר קוד HTTP */
function sendWebPush_(endpoint) {
  const aud = endpoint.match(/^https:\/\/[^/]+/)[0];
  const r = UrlFetchApp.fetch(endpoint, {
    method: 'post', muteHttpExceptions: true, payload: '',
    headers: {TTL: '7200', Urgency: 'high', Authorization: 'vapid t=' + vapidJwt_(aud) + ', k=' + vapidPublic_()}
  });
  return r.getResponseCode();
}
