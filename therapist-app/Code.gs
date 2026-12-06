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

/* ---------- חישובים ---------- */

function balanceFor_(patient, sessions, payments) {
  var price = Number(patient.price) || 0;
  var done = sessions.filter(function (s) { return s.patientId === patient.id && s.attendance === ATT_DONE; }).length;
  var paid = payments.filter(function (p) { return p.patientId === patient.id; })
    .reduce(function (sum, p) { return sum + (Number(p.amount) || 0); }, 0);
  return { sessionsDone: done, charged: done * price, paid: paid, due: done * price - paid };
}

function patientCard_(p, sessions, payments) {
  var c = clean_(p);
  c.balance = balanceFor_(p, sessions, payments);
  var nowIso = now_();
  var next = sessions.filter(function (s) {
    return s.patientId === p.id && s.attendance === ATT_PLANNED && s.start >= nowIso;
  }).sort(function (a, b) { return a.start < b.start ? -1 : 1; })[0];
  c.nextSession = next ? next.start : '';
  return c;
}

/* ---------- דשבורד ---------- */

function getDashboard() {
  var patients = readAll_('patients');
  var sessions = readAll_('sessions');
  var payments = readAll_('payments');
  var names = {}, byId = {};
  patients.forEach(function (p) { names[p.id] = p.name; byId[p.id] = p; });
  // פגישה + פרטי הילד וההורה שצריך בחלון הפגישה
  var withPatient = function (s) {
    var c = clean_(s), p = byId[s.patientId] || {};
    c.patientName = p.name || '';
    c.parentName = p.parentName || '';
    c.parentEmail = p.parentEmail || '';
    c.patientStatus = p.status || '';
    return c;
  };

  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var weekEnd = Utilities.formatDate(new Date(Date.now() + 7 * 864e5), TZ, 'yyyy-MM-dd');
  var nowIso = now_();

  var todaySessions = sessions.filter(function (s) {
    return s.start.slice(0, 10) === today && s.attendance !== ATT_CANCELED;
  }).sort(function (a, b) { return a.start < b.start ? -1 : 1; }).map(withPatient);

  var upcoming = sessions.filter(function (s) {
    return s.attendance === ATT_PLANNED && s.start.slice(0, 10) > today && s.start.slice(0, 10) < weekEnd;
  }).sort(function (a, b) { return a.start < b.start ? -1 : 1; })
    .map(function (s) { var c = clean_(s); c.patientName = names[s.patientId] || ''; return c; });

  var needSummary = sessions.filter(function (s) {
    return s.start < nowIso && s.start.slice(0, 10) !== today && s.attendance !== ATT_CANCELED && !String(s.summary).trim();
  }).sort(function (a, b) { return a.start < b.start ? 1 : -1; }).map(withPatient);

  var active = patients.filter(function (p) { return p.status === STATUS_ACTIVE; });
  var debts = active.map(function (p) {
    return { id: p.id, name: p.name, due: balanceFor_(p, sessions, payments).due };
  }).filter(function (d) { return d.due > 0; }).sort(function (a, b) { return b.due - a.due; });

  var month = today.slice(0, 7);
  var monthIncome = payments.filter(function (p) { return String(p.date).slice(0, 7) === month; })
    .reduce(function (s, p) { return s + (Number(p.amount) || 0); }, 0);

  return {
    therapistName: props_().therapistName,
    today: today,
    todaySessions: todaySessions,
    activeCount: active.length,
    upcoming: upcoming,
    needSummary: needSummary.slice(0, 20),
    debts: debts,
    totalDue: debts.reduce(function (s, d) { return s + d.due; }, 0),
    monthIncome: monthIncome
  };
}

/* ---------- מטופלים ---------- */

function listPatients(status) {
  var sessions = readAll_('sessions');
  var payments = readAll_('payments');
  return readAll_('patients')
    .filter(function (p) { return !status || p.status === status; })
    .sort(function (a, b) { return a.name.localeCompare(b.name, 'he'); })
    .map(function (p) { return patientCard_(p, sessions, payments); });
}

function getPatient(id) {
  var p = byId_('patients', id);
  var sessions = readAll_('sessions');
  var payments = readAll_('payments');
  var card = patientCard_(p, sessions, payments);
  card.sessions = clean_(sessions.filter(function (s) { return s.patientId === id; })
    .sort(function (a, b) { return a.start < b.start ? 1 : -1; }));
  card.payments = clean_(payments.filter(function (x) { return x.patientId === id; })
    .sort(function (a, b) { return a.date < b.date ? 1 : -1; }));
  card.goals = clean_(readAll_('goals').filter(function (g) { return g.patientId === id; }));
  card.files = listFiles(id);
  var link = readAll_('links').filter(function (l) { return l.patientId === id && l.active === 'כן'; })[0];
  card.parentLink = link ? parentUrlFor_(link.token) : '';
  card.folderUrl = p.folderId ? 'https://drive.google.com/drive/folders/' + p.folderId : '';
  card.photo = photoOf_(p); // התמונה מגיעה באותה קריאה, בלי סיבוב נוסף לשרת
  return card;
}

function savePatient(data) {
  var fields = ['name', 'birthDate', 'parentName', 'parentPhone', 'parentEmail', 'reason', 'startDate', 'price', 'notes'];
  var clean = {};
  fields.forEach(function (f) { if (data[f] !== undefined) clean[f] = String(data[f]).trim(); });
  if (clean.price !== undefined) clean.price = Number(clean.price) || 0;
  if (!clean.name && !data.id) throw new Error('חובה למלא שם');

  if (data.id) {
    var old = byId_('patients', data.id);
    update_('patients', function (r) { return r.id === data.id; }, clean);
    if (clean.name && clean.name !== old.name && old.folderId) {
      DriveApp.getFolderById(old.folderId).setName(clean.name);
    }
    return data.id;
  }

  var pr = props_();
  var folder = DriveApp.getFolderById(pr.activeId).createFolder(clean.name);
  folder.createFolder('טפסים');
  folder.createFolder('סיכומי טיפול');
  var p = {
    id: newId_(), status: STATUS_ACTIVE, folderId: folder.getId(), photoId: '', createdAt: now_(),
    startDate: clean.startDate || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    price: clean.price === undefined || clean.price === 0 ? Number(pr.defaultPrice) || 0 : clean.price
  };
  fields.forEach(function (f) { if (p[f] === undefined) p[f] = clean[f] || ''; });
  insert_('patients', p);
  return p.id;
}

function archivePatient(id) {
  var p = byId_('patients', id);
  var pr = props_();
  if (p.folderId) DriveApp.getFolderById(p.folderId).moveTo(DriveApp.getFolderById(pr.archiveId));
  update_('patients', function (r) { return r.id === id; }, { status: STATUS_ARCHIVE });
  update_('links', function (l) { return l.patientId === id; }, { active: 'לא' });
  // ביטול פגישות עתידיות: מחיקה מהיומן ועדכון כל השורות בכתיבה אחת
  var nowIso = now_();
  var isFuture = function (s) { return s.patientId === id && s.attendance === ATT_PLANNED && s.start >= nowIso; };
  readAll_('sessions').filter(isFuture).forEach(function (s) {
    var ev = eventFor_(s);
    if (ev) ev.deleteEvent();
  });
  update_('sessions', isFuture, { attendance: ATT_CANCELED, eventId: '' });
  return true;
}

function restorePatient(id) {
  var p = byId_('patients', id);
  if (p.folderId) DriveApp.getFolderById(p.folderId).moveTo(DriveApp.getFolderById(props_().activeId));
  update_('patients', function (r) { return r.id === id; }, { status: STATUS_ACTIVE });
  return true;
}

/* ---------- קבצים ותמונה ---------- */

function subFolder_(patient, name) {
  var parent = DriveApp.getFolderById(patient.folderId);
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function uploadPhoto(id, base64, mime, fileName) {
  var p = byId_('patients', id);
  var blob = Utilities.newBlob(Utilities.base64Decode(base64), mime, fileName || 'photo');
  if (p.photoId) {
    try { DriveApp.getFileById(p.photoId).setTrashed(true); } catch (e) { /* התמונה הקודמת כבר נמחקה */ }
  }
  var file = DriveApp.getFolderById(p.folderId).createFile(blob).setName('תמונה - ' + p.name);
  update_('patients', function (r) { return r.id === id; }, { photoId: file.getId() });
  return photoData(id);
}

/** מחזיר את התמונה כ-data URL (קטנה), כדי שתוצג גם בלי הרשאות נוספות. */
function photoData(id) {
  return photoOf_(byId_('patients', id));
}

/** תמונות של כמה מטופלים בקריאה אחת לשרת: {id: dataUrl} */
function photosData(ids) {
  var want = {};
  (ids || []).forEach(function (id) { want[id] = true; });
  var out = {};
  readAll_('patients').forEach(function (p) { if (want[p.id]) out[p.id] = photoOf_(p); });
  return out;
}

function photoOf_(p) {
  if (!p.photoId) return '';
  try {
    var b = DriveApp.getFileById(p.photoId).getBlob();
    return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  } catch (e) {
    return '';
  }
}

function uploadForm(id, base64, mime, fileName) {
  var p = byId_('patients', id);
  var blob = Utilities.newBlob(Utilities.base64Decode(base64), mime, fileName);
  subFolder_(p, 'טפסים').createFile(blob);
  return listFiles(id);
}

function listFiles(id) {
  var p = byId_('patients', id);
  if (!p.folderId) return [];
  var out = [];
  ['טפסים', 'סיכומי טיפול'].forEach(function (name) {
    var files = subFolder_(p, name).getFiles();
    while (files.hasNext()) {
      var f = files.next();
      out.push({ name: f.getName(), url: f.getUrl(), folder: name,
        date: Utilities.formatDate(f.getDateCreated(), TZ, 'yyyy-MM-dd') });
    }
  });
  return out.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
}

/* ---------- פגישות ויומן ---------- */

/** קובע פגישה אחת, או פגישה שבועית קבועה ל-weeks שבועות. start בפורמט yyyy-MM-ddTHH:mm */
function scheduleSessions(patientId, start, duration, weeks) {
  var p = byId_('patients', patientId);
  if (p.status !== STATUS_ACTIVE) throw new Error('המטופל בארכיון');
  duration = Number(duration) || Number(props_().defaultDuration) || 45;
  weeks = Math.min(Math.max(Number(weeks) || 1, 1), 52);
  var cal = CalendarApp.getDefaultCalendar();
  parseLocal_(start); // בדיקת תקינות
  var m = String(start).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}:\d{2})/);
  var created = [];
  for (var i = 0; i < weeks; i++) {
    // מקדמים בימים לפי לוח השנה ושומרים על אותה שעה מקומית, גם במעבר שעון קיץ/חורף
    var day = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + i * 7));
    var s = parseLocal_(day.toISOString().slice(0, 10) + 'T' + m[4]);
    var e = new Date(s.getTime() + duration * 60000);
    var ev = cal.createEvent('טיפול: ' + p.name, s, e, { description: 'TipulSmulik ' + p.id });
    var row = {
      id: newId_(), patientId: p.id, start: Utilities.formatDate(s, TZ, "yyyy-MM-dd'T'HH:mm"),
      duration: duration, eventId: ev.getId(), attendance: ATT_PLANNED, summary: '', score: '',
      domain: '', share: 'לא', sentAt: '', docId: ''
    };
    created.push(row);
  }
  insertMany_('sessions', created); // כל הפגישות נכתבות לגיליון בבת אחת
  return created.length;
}

function parseLocal_(iso) {
  var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/);
  if (!m) throw new Error('מועד לא תקין');
  // Utilities.parseDate מפרש לפי אזור הזמן של ישראל
  return Utilities.parseDate(m[1] + '-' + m[2] + '-' + m[3] + ' ' + m[4] + ':' + m[5], TZ, 'yyyy-MM-dd HH:mm');
}

function updateSession(data) {
  var allowed = ['attendance', 'summary', 'score', 'domain', 'share'];
  var changes = {};
  allowed.forEach(function (f) { if (data[f] !== undefined) changes[f] = data[f]; });
  if (changes.score !== undefined && changes.score !== '') {
    var n = Number(changes.score);
    if (!(n >= 1 && n <= 10)) throw new Error('הציון צריך להיות בין 1 ל-10');
    changes.score = n;
  }
  var s = byId_('sessions', data.id);
  if (data.start && data.start !== s.start) {
    var start = parseLocal_(data.start);
    var end = new Date(start.getTime() + (Number(s.duration) || 45) * 60000);
    var ev = eventFor_(s);
    if (ev) ev.setTime(start, end);
    changes.start = Utilities.formatDate(start, TZ, "yyyy-MM-dd'T'HH:mm");
  }
  if (changes.attendance === ATT_CANCELED && s.attendance !== ATT_CANCELED) {
    var cev = eventFor_(s);
    if (cev) cev.deleteEvent();
    changes.eventId = '';
  }
  update_('sessions', function (r) { return r.id === data.id; }, changes);
  return true;
}

function eventFor_(s) {
  if (!s.eventId) return null;
  try { return CalendarApp.getDefaultCalendar().getEventById(s.eventId); } catch (e) { return null; }
}

function cancelSession(id) {
  var s = byId_('sessions', id);
  var ev = eventFor_(s);
  if (ev) ev.deleteEvent();
  update_('sessions', function (r) { return r.id === id; }, { attendance: ATT_CANCELED, eventId: '' });
  return true;
}

/** אירועי היומן לשבוע שמתחיל ב-startDate (yyyy-MM-dd), כולל אירועים שלא קשורים למערכת. */
function getWeek(startDate) {
  var start = Utilities.parseDate(startDate + ' 00:00', TZ, 'yyyy-MM-dd HH:mm');
  var end = new Date(start.getTime() + 7 * 864e5);
  var sessions = readAll_('sessions');
  var patients = readAll_('patients');
  var byEvent = {};
  sessions.forEach(function (s) { if (s.eventId) byEvent[s.eventId] = s; });
  var names = {};
  patients.forEach(function (p) { names[p.id] = p.name; });
  return CalendarApp.getDefaultCalendar().getEvents(start, end).map(function (ev) {
    var s = byEvent[ev.getId()];
    return {
      title: ev.getTitle(),
      start: Utilities.formatDate(ev.getStartTime(), TZ, "yyyy-MM-dd'T'HH:mm"),
      end: Utilities.formatDate(ev.getEndTime(), TZ, "yyyy-MM-dd'T'HH:mm"),
      allDay: ev.isAllDayEvent(),
      sessionId: s ? s.id : '',
      patientId: s ? s.patientId : '',
      patientName: s ? names[s.patientId] || '' : '',
      attendance: s ? s.attendance : ''
    };
  });
}

/* ---------- סיכומים להורים ---------- */

/** data (לא חובה): שמירת השינויים בפגישה לפני השליחה, באותה קריאה לשרת */
function sendSummary(sessionId, data) {
  if (data) { data.id = sessionId; updateSession(data); }
  var s = byId_('sessions', sessionId);
  var p = byId_('patients', s.patientId);
  if (!String(s.summary).trim()) throw new Error('אין סיכום לשלוח');
  if (!p.parentEmail) throw new Error('אין מייל הורה בתיק');
  var pr = props_();
  var dateText = formatHe_(s.start);

  var doc = DocumentApp.create('סיכום טיפול - ' + p.name + ' - ' + s.start.slice(0, 10));
  var body = doc.getBody();
  body.appendParagraph('סיכום טיפול - ' + p.name).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('מועד: ' + dateText);
  body.appendParagraph(String(s.summary));
  body.getParagraphs().forEach(function (par) { par.setLeftToRight(false); });
  doc.saveAndClose();
  DriveApp.getFileById(doc.getId()).moveTo(subFolder_(p, 'סיכומי טיפול'));

  var html = '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:15px;line-height:1.6">' +
    '<p>שלום ' + esc_(p.parentName || '') + ',</p>' +
    '<p>מצורף סיכום המפגש של ' + esc_(p.name) + ' מתאריך ' + esc_(dateText) + ':</p>' +
    '<blockquote style="border-right:3px solid #4a7bd0;margin:0;padding:4px 12px;white-space:pre-wrap">' +
    esc_(String(s.summary)) + '</blockquote>' +
    '<p>בברכה,<br>' + esc_(pr.therapistName || '') + '</p></div>';
  MailApp.sendEmail({ to: p.parentEmail, subject: 'סיכום טיפול - ' + p.name + ' - ' + dateText,
    htmlBody: html, name: pr.therapistName || APP_NAME });

  update_('sessions', function (r) { return r.id === sessionId; },
    { sentAt: now_(), share: 'כן', docId: doc.getId() });
  return true;
}

function formatHe_(iso) {
  var d = String(iso);
  return d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4) + (d.length > 10 ? ' ' + d.slice(11, 16) : '');
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

/* ---------- יעדים ---------- */

function addGoal(patientId, text) {
  byId_('patients', patientId);
  if (!String(text).trim()) throw new Error('יעד ריק');
  insert_('goals', { id: newId_(), patientId: patientId, text: String(text).trim(), createdAt: now_(), status: 'בעבודה' });
  return true;
}

function setGoalStatus(id, status) {
  update_('goals', function (g) { return g.id === id; }, { status: status === 'הושג' ? 'הושג' : 'בעבודה' });
  return true;
}

function deleteGoal(id) {
  deleteRows_('goals', function (g) { return g.id === id; });
  return true;
}

/* ---------- תשלומים ---------- */

function addPayment(data) {
  byId_('patients', data.patientId);
  var amount = Number(data.amount);
  if (!(amount > 0)) throw new Error('סכום לא תקין');
  insert_('payments', {
    id: newId_(), patientId: data.patientId,
    date: data.date || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    amount: amount, method: data.method || '', note: data.note || ''
  });
  return true;
}

function deletePayment(id) {
  deleteRows_('payments', function (p) { return p.id === id; });
  return true;
}

function getPayments() {
  var patients = readAll_('patients');
  var sessions = readAll_('sessions');
  var payments = readAll_('payments');
  var names = {};
  patients.forEach(function (p) { names[p.id] = p.name; });
  var byMonth = {};
  payments.forEach(function (p) {
    var m = String(p.date).slice(0, 7);
    byMonth[m] = (byMonth[m] || 0) + (Number(p.amount) || 0);
  });
  return {
    payments: clean_(payments).map(function (p) { p.patientName = names[p.patientId] || ''; return p; })
      .sort(function (a, b) { return a.date < b.date ? 1 : -1; }),
    months: Object.keys(byMonth).sort().reverse().map(function (m) { return { month: m, total: byMonth[m] }; }),
    balances: patients.map(function (p) {
      var b = balanceFor_(p, sessions, payments);
      return { id: p.id, name: p.name, status: p.status, sessionsDone: b.sessionsDone, charged: b.charged, paid: b.paid, due: b.due };
    }).sort(function (a, b) { return b.due - a.due; })
  };
}

/* ---------- קישורי הורים ---------- */

function parentUrlFor_(token) {
  var base = props_().parentUrl;
  if (!base) return '';
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + 'k=' + token;
}

function createParentLink(patientId) {
  var p = byId_('patients', patientId);
  if (p.status !== STATUS_ACTIVE) throw new Error('המטופל בארכיון');
  if (!props_().parentUrl) throw new Error('צריך קודם להגדיר את כתובת דף ההורים בהגדרות');
  update_('links', function (l) { return l.patientId === patientId; }, { active: 'לא' });
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  insert_('links', { patientId: patientId, token: token, createdAt: now_(), active: 'כן' });
  return parentUrlFor_(token);
}

function revokeParentLink(patientId) {
  update_('links', function (l) { return l.patientId === patientId; }, { active: 'לא' });
  return true;
}

/* ---------- הגדרות ---------- */

function getSettings() {
  var p = props_();
  return {
    therapistName: p.therapistName, defaultPrice: p.defaultPrice, defaultDuration: p.defaultDuration,
    parentUrl: p.parentUrl, sheetId: p.sheetId,
    sheetUrl: 'https://docs.google.com/spreadsheets/d/' + p.sheetId,
    rootUrl: 'https://drive.google.com/drive/folders/' + p.rootId
  };
}

function saveSettings(s) {
  var url = String(s.parentUrl || '').trim();
  if (url && !/^https:\/\/script\.google\.com\//.test(url)) throw new Error('כתובת דף ההורים צריכה להתחיל ב-https://script.google.com/');
  PropertiesService.getScriptProperties().setProperties({
    therapistName: String(s.therapistName || '').trim(),
    defaultPrice: String(Number(s.defaultPrice) || 0),
    defaultDuration: String(Number(s.defaultDuration) || 45),
    parentUrl: url
  });
  _memo = {};
  return getSettings();
}
