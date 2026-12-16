/**
 * TipulSmulik - אתר המטפל
 * רץ בחשבון הגוגל של המטפל. רק בעל החשבון יכול להיכנס (פריסה עם גישה "Only myself").
 * כל הנתונים נשמרים בגיליון Google Sheets ובתיקיות Google Drive בחשבון של המטפל.
 */

var APP_NAME = 'TipulSmulik';
var TZ = 'Asia/Jerusalem';

// מבנה הגיליון: [מפתח פנימי, כותרת בעברית]. לא לשנות את סדר העמודות בגיליון.
var SCHEMA = {
  patients: { title: 'מטופלים', cols: [
    ['id', 'מזהה'], ['name', 'שם הילד'], ['birthDate', 'תאריך לידה'], ['parentName', 'שם ההורה'],
    ['parentPhone', 'טלפון הורה'], ['parentEmail', 'מייל הורה'], ['reason', 'סיבת פנייה'],
    ['startDate', 'תאריך התחלה'], ['price', 'מחיר לפגישה'], ['status', 'סטטוס'],
    ['folderId', 'מזהה תיקייה'], ['photoId', 'מזהה תמונה'], ['notes', 'הערות'], ['createdAt', 'נוצר']
  ]},
  sessions: { title: 'פגישות', cols: [
    ['id', 'מזהה'], ['patientId', 'מזהה מטופל'], ['start', 'מועד'], ['duration', 'משך (דקות)'],
    ['eventId', 'מזהה ביומן'], ['attendance', 'מצב'], ['summary', 'סיכום טיפול'], ['score', 'ציון התקדמות'],
    ['domain', 'תחום'], ['share', 'לשתף עם הורה'], ['sentAt', 'נשלח להורה'], ['docId', 'מזהה מסמך סיכום']
  ]},
  payments: { title: 'תשלומים', cols: [
    ['id', 'מזהה'], ['patientId', 'מזהה מטופל'], ['date', 'תאריך'], ['amount', 'סכום'],
    ['method', 'אמצעי תשלום'], ['note', 'הערה']
  ]},
  goals: { title: 'יעדים', cols: [
    ['id', 'מזהה'], ['patientId', 'מזהה מטופל'], ['text', 'יעד'], ['createdAt', 'נוצר'], ['status', 'סטטוס']
  ]},
  links: { title: 'קישורי הורים', cols: [
    ['patientId', 'מזהה מטופל'], ['token', 'קוד גישה'], ['createdAt', 'נוצר'], ['active', 'פעיל']
  ]}
};

var NUMERIC = { price: true, duration: true, score: true, amount: true };

var STATUS_ACTIVE = 'פעיל';
var STATUS_ARCHIVE = 'ארכיון';
var ATT_PLANNED = 'מתוכננת';
var ATT_DONE = 'התקיימה';
var ATT_CANCELED = 'בוטלה';

/* ---------- כניסה לאתר ---------- */

function doGet() {
  ensureSetup_();
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('טיפול שמוליק')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setFaviconUrl('https://ssl.gstatic.com/docs/script/images/favicon.ico');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ---------- התקנה ראשונית ---------- */

/** יוצר תיקיות וגיליון בפעם הראשונה. אפשר להריץ ידנית מהעורך. */
function setup() {
  ensureSetup_();
  var p = props_();
  Logger.log('הגיליון: ' + SpreadsheetApp.openById(p.sheetId).getUrl());
  Logger.log('מזהה הגיליון (להדבקה בדף ההורים): ' + p.sheetId);
}

function ensureSetup_() {
  var sp = PropertiesService.getScriptProperties();
  var p = sp.getProperties();
  if (p.sheetId && p.rootId && p.activeId && p.archiveId) return;

  var root = DriveApp.createFolder(APP_NAME);
  var active = root.createFolder('מטופלים פעילים');
  var archive = root.createFolder('ארכיון');

  var ss = SpreadsheetApp.create(APP_NAME + ' - נתונים');
  DriveApp.getFileById(ss.getId()).moveTo(root);

  var first = true;
  Object.keys(SCHEMA).forEach(function (key) {
    var def = SCHEMA[key];
    var sh = first ? ss.getSheets()[0].setName(def.title) : ss.insertSheet(def.title);
    first = false;
    var labels = def.cols.map(function (c) { return c[1]; });
    sh.getRange(1, 1, 1, labels.length).setValues([labels]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    // טקסט רגיל כדי שתאריכים לא יומרו אוטומטית; עמודות מספריות כמספר
    def.cols.forEach(function (c, i) {
      sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat(NUMERIC[c[0]] ? '0.##' : '@');
    });
  });

  _memo = {};
  sp.setProperties({
    sheetId: ss.getId(), rootId: root.getId(), activeId: active.getId(), archiveId: archive.getId(),
    defaultPrice: p.defaultPrice || '350', defaultDuration: p.defaultDuration || '45',
    therapistName: p.therapistName || 'שמוליק', parentUrl: p.parentUrl || ''
  });
  _memo = {};
}

/* ---------- שכבת נתונים מעל Sheets (מהירה) ----------
 * 1. זיכרון לכל קריאה לשרת (_memo): הגיליון נפתח פעם אחת וכל לשונית נקראת פעם אחת.
 * 2. מטמון (CacheService) ל-2 דקות בין קריאות, כך שמעבר בין מסכים לא קורא שוב מהגיליון.
 *    כל כתיבה של המערכת מוחקת את המטמון של אותה לשונית. שינוי ידני בגיליון יופיע תוך 2 דקות.
 * 3. כתיבה תמיד נעשית מול הנתונים העדכניים בגיליון (לא מהמטמון), בקריאה אחת ובכתיבה אחת.
 */

var CACHE_TTL = 120; // שניות
var CACHE_CHUNK = 30000; // תווים לחתיכה (מגבלת גוגל: 100KB לערך)
var _memo = {};

function props_() {
  if (!_memo.props) _memo.props = PropertiesService.getScriptProperties().getProperties();
  return _memo.props;
}

function ss_() {
  if (!_memo.ss) _memo.ss = SpreadsheetApp.openById(props_().sheetId);
  return _memo.ss;
}

function sheet_(key) {
  _memo.sheets = _memo.sheets || {};
  if (!_memo.sheets[key]) _memo.sheets[key] = ss_().getSheetByName(SCHEMA[key].title);
  return _memo.sheets[key];
}

function cacheKey_(key) {
  return 'rows_' + props_().sheetId + '_' + key;
}

function cacheGet_(name) {
  var c = CacheService.getScriptCache();
  var n = Number(c.get(name + '#n'));
  if (!n) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push(name + '#' + i);
  var parts = c.getAll(keys);
  var str = '';
  for (var j = 0; j < n; j++) {
    if (parts[keys[j]] == null) return null;
    str += parts[keys[j]];
  }
  try { return JSON.parse(str); } catch (e) { return null; }
}

function cachePut_(name, obj) {
  var str = JSON.stringify(obj);
  var n = Math.max(1, Math.ceil(str.length / CACHE_CHUNK));
  if (n > 60) return; // גדול מדי למטמון, פשוט נקרא מהגיליון
  var o = {};
  for (var i = 0; i < n; i++) o[name + '#' + i] = str.substr(i * CACHE_CHUNK, CACHE_CHUNK);
  o[name + '#n'] = String(n);
  try { CacheService.getScriptCache().putAll(o, CACHE_TTL); } catch (e) { /* מטמון לא חובה */ }
}

function invalidate_(key) {
  if (_memo.rows) delete _memo.rows[key];
  try { CacheService.getScriptCache().remove(cacheKey_(key) + '#n'); } catch (e) { /* מטמון לא חובה */ }
}

/** קורא את כל הלשונית בקריאה אחת לגיליון. מחזיר גם את הערכים הגולמיים לכתיבה חזרה. */
function readSheet_(key) {
  var cols = SCHEMA[key].cols;
  var values = sheet_(key).getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (row.slice(0, cols.length).join('') === '') continue;
    var o = { _row: i + 1 };
    for (var j = 0; j < cols.length; j++) {
      var v = row[j];
      if (v === undefined) v = '';
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm");
      o[cols[j][0]] = NUMERIC[cols[j][0]] ? (v === '' ? '' : Number(v)) : String(v);
    }
    rows.push(o);
  }
  return { values: values, rows: rows };
}

function copyRows_(rows) {
  return rows.map(function (r) {
    var c = {};
    for (var k in r) c[k] = r[k];
    return c;
  });
}

/** כל השורות של לשונית. fresh=true עוקף את המטמון (משמש לפני כתיבה). */
function readAll_(key, fresh) {
  if (fresh) return readSheet_(key).rows;
  _memo.rows = _memo.rows || {};
  if (!_memo.rows[key]) {
    var cached = cacheGet_(cacheKey_(key));
    if (cached) {
      _memo.rows[key] = cached;
    } else {
      _memo.rows[key] = readSheet_(key).rows;
      cachePut_(cacheKey_(key), _memo.rows[key]);
    }
  }
  return copyRows_(_memo.rows[key]);
}

function toRow_(key, obj) {
  return SCHEMA[key].cols.map(function (c) {
    var v = obj[c[0]];
    return v === undefined || v === null ? '' : v;
  });
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/** מוסיף כמה שורות בכתיבה אחת */
function insertMany_(key, objs) {
  if (!objs.length) return objs;
  withLock_(function () {
    var sh = sheet_(key);
    var width = SCHEMA[key].cols.length;
    sh.getRange(sh.getLastRow() + 1, 1, objs.length, width)
      .setValues(objs.map(function (o) { return toRow_(key, o); }));
    invalidate_(key);
  });
  return objs;
}

function insert_(key, obj) {
  insertMany_(key, [obj]);
  return obj;
}

/** מעדכן את כל השורות שמתאימות: קריאה אחת וכתיבה אחת, מול הנתונים העדכניים בגיליון.
 *  changes = אובייקט שינויים, או פונקציה שמקבלת שורה ומחזירה את השינויים שלה. */
function update_(key, match, changes) {
  return withLock_(function () {
    var data = readSheet_(key);
    var width = SCHEMA[key].cols.length;
    var hit = data.rows.filter(match);
    if (!hit.length) return [];
    var first = hit[0]._row, last = hit[hit.length - 1]._row;
    var block = data.values.slice(first - 1, last).map(function (r) {
      var row = r.slice(0, width);
      while (row.length < width) row.push('');
      return row;
    });
    hit.forEach(function (r) {
      var ch = typeof changes === 'function' ? changes(r) : changes;
      Object.keys(ch).forEach(function (k) { r[k] = ch[k]; });
      block[r._row - first] = toRow_(key, r);
    });
    sheet_(key).getRange(first, 1, block.length, width).setValues(block);
    invalidate_(key);
    return hit;
  });
}

function deleteRows_(key, match) {
  withLock_(function () {
    var rows = readSheet_(key).rows.filter(match).map(function (r) { return r._row; }).sort(function (a, b) { return b - a; });
    var sh = sheet_(key);
    rows.forEach(function (n) { sh.deleteRow(n); });
    invalidate_(key);
  });
}

function newId_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 10);
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm");
}

function clean_(o) {
  if (Array.isArray(o)) return o.map(clean_);
  var c = {};
  Object.keys(o).forEach(function (k) { if (k !== '_row') c[k] = o[k]; });
  return c;
}

function byId_(key, id) {
  var r = readAll_(key).filter(function (x) { return x.id === id; })[0];
  if (!r) throw new Error('לא נמצא');
  return r;
}

/* ---------- דף אחד: מטופלים והיסטוריית טיפולים ---------- */

/** טיפול שנרשם בהיסטוריה: פגישה שהתקיימה או שיש לה סיכום */
function isEntry_(s) {
  return s.attendance !== ATT_CANCELED && (s.attendance === ATT_DONE || String(s.summary).trim() !== '');
}

function entryOut_(s) {
  return { id: s.id, date: String(s.start).slice(0, 10), time: String(s.start).slice(11, 16), text: String(s.summary || '') };
}

/** כל המטופלים, עם כל הטיפולים של כל אחד (מהחדש לישן), בקריאה אחת לשרת */
function getAll() {
  var byPatient = {};
  readAll_('sessions').filter(isEntry_).forEach(function (s) {
    (byPatient[s.patientId] = byPatient[s.patientId] || []).push(s);
  });
  return readAll_('patients')
    .sort(function (a, b) { return a.name.localeCompare(b.name, 'he'); })
    .map(function (p) {
      var c = clean_(p);
      c.entries = (byPatient[p.id] || [])
        .sort(function (a, b) { return a.start < b.start ? 1 : -1; })
        .map(entryOut_);
      return c;
    });
}

function savePatient(data) {
  var fields = ['name', 'birthDate', 'parentName', 'parentPhone', 'parentEmail', 'reason', 'notes'];
  var clean = {};
  fields.forEach(function (f) { if (data[f] !== undefined) clean[f] = String(data[f]).trim(); });
  if (!clean.name) throw new Error('חובה למלא שם');

  if (data.id) {
    byId_('patients', data.id);
    update_('patients', function (r) { return r.id === data.id; }, clean);
    return data.id;
  }

  var p = {
    id: newId_(), status: STATUS_ACTIVE, folderId: '', photoId: '', createdAt: now_(),
    startDate: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    price: Number(props_().defaultPrice) || 0
  };
  fields.forEach(function (f) { p[f] = clean[f] || ''; });
  insert_('patients', p);
  return p.id;
}

/** מוסיף טיפול להיסטוריה. date בפורמט yyyy-MM-dd */
function addEntry(patientId, date, text) {
  byId_('patients', patientId);
  text = String(text || '').trim();
  if (!text) throw new Error('כתוב מה היה בטיפול');
  var start = entryStart_(date);
  insert_('sessions', {
    id: newId_(), patientId: patientId, start: start, duration: Number(props_().defaultDuration) || 45,
    eventId: '', attendance: ATT_DONE, summary: text, score: '', domain: '', share: 'לא', sentAt: '', docId: ''
  });
  return true;
}

function updateEntry(id, date, text) {
  var s = byId_('sessions', id);
  text = String(text || '').trim();
  if (!text) throw new Error('הטקסט ריק');
  var changes = { summary: text, attendance: ATT_DONE };
  if (date && date !== String(s.start).slice(0, 10)) changes.start = entryStart_(date);
  update_('sessions', function (r) { return r.id === id; }, changes);
  return true;
}

function deleteEntry(id) {
  deleteRows_('sessions', function (r) { return r.id === id; });
  return true;
}

/** תאריך היום מקבל את השעה הנוכחית; תאריך אחר מקבל 12:00, כדי שהסדר יישמר */
function entryStart_(date) {
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  date = String(date || today);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('תאריך לא תקין');
  return date === today ? now_() : date + 'T12:00';
}
