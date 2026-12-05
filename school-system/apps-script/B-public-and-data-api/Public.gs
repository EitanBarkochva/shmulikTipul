/**
 * פרויקט B – "לוחות ציבוריים ושער נתונים"
 * סקריפט עצמאי (לא צמוד לגיליון) שרץ בשם חשבון בית הספר.
 *
 * 1. doGet  – דפים ציבוריים להטמעה באתר: לוח מבחנים, מערכת שעות לכיתה, צלצולים.
 *             מוחזרים רק שדות ציבוריים. אין כאן שום מידע על תלמידים.
 * 2. doPost – שער נתונים לתצוגה האישית (פרויקט C). מחזיר נתונים רק אחרי אימות
 *             אסימון זהות (ID token) של גוגל, ורק על תלמידים שהמייל המאומת רשום לידם.
 *
 * פריסה: Web app · Execute as: Me · Who has access: Anyone
 * הגדרות (Project Settings > Script properties):
 *   SPREADSHEET_ID – מזהה גיליון הנתונים
 *   GATEWAY_AUD    – ערך ה-aud של פרויקט C (ראו מדריך ההתקנה). בלי זה השער סגור.
 */

var TZ = 'Asia/Jerusalem';
var DAY_ORDER = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי'];

/** קורא הגדרה: קודם מ-Script properties, ואחר כך מהקובץ InstallConfig שנוצר בהתקנה האוטומטית. */
function cfg_(k) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  if (v) return v;
  return (typeof INSTALL_CONFIG !== 'undefined' && INSTALL_CONFIG[k]) || '';
}

/** קיצור ל-cfg_ (הגדרות הסקריפט או INSTALL_CONFIG). */
function prop_(k) { return cfg_(k); }

/** פותח את גיליון הנתונים לפי SPREADSHEET_ID. */
function ss_() {
  var id = prop_('SPREADSHEET_ID');
  if (!id) throw new Error('חסר SPREADSHEET_ID בהגדרות הסקריפט');
  return SpreadsheetApp.openById(id);
}

/** קורא לשונית שלמה לרשימת אובייקטים {כותרת: ערך}, בלי מטמון. תאריכים מומרים ל-yyyy-MM-dd. שורות ריקות מדולגות. */
function readTableRaw_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) return [];
  // קריאה אחת לשרת (getDataRange). getDisplayValues נקרא רק אם יש בלשונית שעה שנשמרה כתאריך (נדיר).
  var range = sh.getDataRange();
  var values = range.getValues(), display = null;
  if (values.length < 2) return [];
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var obj = {}, empty = true;
    for (var c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      var v = values[r][c];
      if (v instanceof Date && v.getFullYear() < 1900 && !display) display = range.getDisplayValues();
      if (v instanceof Date) v = v.getFullYear() < 1900 ? display[r][c] : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
      v = v === null || v === undefined ? '' : String(v).trim();
      if (v !== '') empty = false;
      obj[headers[c]] = v;
    }
    if (!empty) out.push(obj);
  }
  return out;
}

/* =================== מטמון =================== *
 * כדי שהרבה מבקרים בו-זמנית לא יקראו את הגיליון בכל כניסה, כל לשונית נשמרת במטמון
 * למשך CACHE_SECONDS. שינוי בגיליון מופיע באתר תוך הזמן הזה לכל היותר.
 * להצגה מיידית אחרי עדכון גדול: מריצים את clearCache מהעורך.
 */
var CACHE_SECONDS = 120;
var CHUNK_ = 90000; // מגבלת גוגל היא 100KB לערך אחד

/** גרסת המטמון: שינוי הערך CACHE_VER (או הרצת clearCache) מבטל את כל המטמון בבת אחת. */
function cacheVer_() {
  return PropertiesService.getScriptProperties().getProperty('CACHE_VER') || '1';
}
/** מפתח מטמון שכולל את הגרסה. */
function cacheKey_(k) { return 'v' + cacheVer_() + ':' + k; }

/** מנקה את כל המטמון (מעלה את מספר הגרסה, כך שכל המפתחות הישנים נזנחים). */
function clearCache() {
  var props = PropertiesService.getScriptProperties();
  props.setProperty('CACHE_VER', String(Number(cacheVer_()) + 1));
  console.log('המטמון נוקה');
}

/** שומר ערך גדול: דחיסה + חלוקה לחלקים. ערך גדול מדי פשוט לא נשמר. */
function cachePutBig_(key, obj, seconds) {
  try {
    var zipped = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(obj), 'application/json')).getBytes());
    var n = Math.ceil(zipped.length / CHUNK_);
    if (n > 20) return;
    var map = {};
    map[key] = String(n);
    for (var i = 0; i < n; i++) map[key + ':' + i] = zipped.substr(i * CHUNK_, CHUNK_);
    CacheService.getScriptCache().putAll(map, seconds);
  } catch (err) { /* המטמון הוא רק שיפור ביצועים */ }
}

/** קורא ערך גדול שנשמר במטמון בכמה חלקים (ראו cachePutBig_). null אם חסר חלק. */
function cacheGetBig_(key) {
  try {
    var cache = CacheService.getScriptCache();
    var n = Number(cache.get(key));
    if (!n) return null;
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(key + ':' + i);
    var parts = cache.getAll(keys), zipped = '';
    for (var j = 0; j < n; j++) {
      if (!parts[keys[j]]) return null;
      zipped += parts[keys[j]];
    }
    var blob = Utilities.newBlob(Utilities.base64Decode(zipped), 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString());
  } catch (err) { return null; }
}

/** קריאת לשונית עם מטמון משותף לכל המבקרים. */
var TABLE_MEMO_ = {};
function readTable_(name) {
  if (TABLE_MEMO_[name]) return TABLE_MEMO_[name];
  var key = cacheKey_('t:' + name);
  var rows = cacheGetBig_(key);
  if (!rows) {
    rows = readTableRaw_(name);
    cachePutBig_(key, rows, CACHE_SECONDS);
  }
  TABLE_MEMO_[name] = rows;
  return rows;
}

/** מנרמל מייל להשוואה: בלי רווחים ובאותיות קטנות. */
function lower_(s) { return String(s || '').trim().toLowerCase(); }
/** התאריך של היום באזור הזמן של בית הספר (yyyy-MM-dd). */
function todayStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

/* =================== דפים ציבוריים =================== */

/**
 * כתובות להטמעה באתר:
 *   <URL>?page=exams              לוח מבחנים לכל הכיתות
 *   <URL>?page=exams&class=ז1     לוח מבחנים לכיתה אחת
 *   <URL>?page=exams&subject=מתמטיקה  לוח מבחנים למקצוע אחד (לדפי המקצועות)
 *   <URL>?page=timetable&class=ז1 מערכת שעות לכיתה
 *   <URL>?page=bells              מערכת צלצולים
 *   <URL>?page=calendar           לוח שנה (חופשות, אסיפות, טיולים) מהלשונית "לוח שנה"
 *   <URL>?page=ticker             פס הודעות נע
 *   <URL>?page=today              מערכת יומית: מי מלמד בכל שעה, כולל מילוי מקום (ראו Daily.gs)
 */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.page === 'ticker') return tickerPage_(p);
  if (p.page === 'calendar') return calendarPage_(p);
  if (p.page === 'today') return dailyPage_(p);
  var page = ['exams', 'timetable', 'bells'].indexOf(p.page) >= 0 ? p.page : 'exams';
  var cls = String(p['class'] || '').slice(0, 20);
  var t = HtmlService.createTemplateFromFile('Board');
  var safe = function (v) { return JSON.stringify(String(v)).replace(/</g, '\\u003c'); };
  t.page = safe(page);
  t.className = safe(cls);
  t.subject = safe(String(p.subject || '').slice(0, 40));
  t.base = safe(ScriptApp.getService().getUrl());
  t.data = JSON.stringify(boardData_(page, cls)).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle('לוח מבחנים')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** נתוני לוח ציבורי (מבחנים / מערכת / צלצולים) לפי סוג הדף והכיתה, עם מטמון. */
function boardData_(page, cls) {
  var cache = CacheService.getScriptCache();
  var key = cacheKey_('b:' + page + ':' + cls);
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var data;
  if (page === 'timetable') data = timetableData_(cls);
  else if (page === 'bells') data = { bells: bellsData_() };
  else data = examsData_(cls);
  try { cache.put(key, JSON.stringify(data), CACHE_SECONDS); } catch (err) { /* גדול מדי למטמון */ }
  return data;
}

/** מבחנים מהיום והלאה – רק שדות ציבוריים. */
function examsData_(cls) {
  var today = todayStr_();
  var exams = readTable_('מבחנים')
    .filter(function (x) { return x['תאריך'] >= today && (!cls || x['כיתה'] === cls); })
    .sort(function (a, b) { return a['תאריך'] < b['תאריך'] ? -1 : 1; })
    .map(function (x) {
      return { date: x['תאריך'], className: x['כיתה'], subject: x['מקצוע'], topic: x['נושא'],
        material: x['חומר למבחן'], reviewLink: x['קישור לחומרי חזרה'] };
    });
  return { exams: exams, classes: classList_() };
}

/** כל הכיתות שמופיעות במערכת השעות, ממוינות. */
function classList_() {
  var seen = {};
  readTable_('מערכת שעות').forEach(function (r) { if (r['כיתה']) seen[r['כיתה']] = true; });
  return Object.keys(seen).sort();
}

/** כל שורות הצלצולים (כולל הפסקות) לדף הציבורי. */
function bellsData_() {
  return readTable_('צלצולים').map(function (b) {
    return { period: b['שעה'], start: b['שעת התחלה'], end: b['שעת סיום'], type: b['סוג'] || 'שיעור' };
  });
}

/** מערכת שעות לכיתה: טבלה ימים × שעות, עם מקצוע ושם המורה. */
function timetableData_(cls) {
  var names = {};
  readTable_('מורים').forEach(function (t) { names[lower_(t['מייל'])] = t['שם']; });
  var cells = {};
  readTable_('מערכת שעות').forEach(function (r) {
    if (r['כיתה'] !== cls) return;
    var k = r['יום'] + '|' + r['שעה'];
    (cells[k] = cells[k] || []).push({ subject: r['מקצוע'], teacher: names[lower_(r['מייל מורה'])] || '' });
  });
  return { className: cls, days: DAY_ORDER, bells: bellsData_(), cells: cells, classes: classList_() };
}

/* =================== שער הנתונים לתצוגה האישית =================== */

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents);
    var email = verifyIdToken_(body.idToken);
    if (body.action === 'release') {
      out = releaseSubmit_(email, body);
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    if (body.action === 'absence') {
      out = absenceSubmit_(email, body);
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    var pkey = cacheKey_('p:' + email + ':' + String(body.studentId || ''));
    out = cacheGetBig_(pkey);
    if (!out) {
      out = personalData_(email, body.studentId || '');
      cachePutBig_(pkey, out, CACHE_SECONDS);
    }
  } catch (err) {
    out = { error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * מאמת אסימון זהות מול גוגל ומחזיר את המייל המאומת.
 * בודק: חתימה (דרך tokeninfo), aud של פרויקט C, תוקף, ומייל מאומת.
 */
function verifyIdToken_(token) {
  var allowed = prop_('GATEWAY_AUD').split(',').map(function (s) { return s.trim(); }).filter(String);
  if (!allowed.length) throw new Error('השער לא הוגדר (GATEWAY_AUD חסר)');
  if (!token) throw new Error('חסר אסימון זהות');
  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('אסימון זהות לא תקין');
  var info = JSON.parse(res.getContentText());
  if (allowed.indexOf(info.aud) < 0) throw new Error('אסימון ממקור לא מורשה');
  if (['https://accounts.google.com', 'accounts.google.com'].indexOf(info.iss) < 0) throw new Error('מנפיק לא מוכר');
  if (Number(info.exp) * 1000 < Date.now()) throw new Error('פג תוקף ההתחברות, רעננו את הדף');
  if (String(info.email_verified) !== 'true' || !info.email) throw new Error('המייל אינו מאומת');
  return lower_(info.email);
}

/** התלמידים שהמייל רשום לידם: כתלמיד או כהורה 1 / הורה 2. */
function linkedStudents_(email) {
  return readTable_('תלמידים').filter(function (s) {
    return [s['מייל תלמיד'], s['מייל הורה 1'], s['מייל הורה 2']].some(function (m) { return lower_(m) === email; });
  });
}

/** כל המידע של האזור האישי. קודם בודק אילו ילדים רשומים ליד המייל המאומת (כהורה או כתלמיד),
 * ומחזיר מידע רק על אחד מהם. כך הורה לא יכול לראות ילד אחר גם אם ישנה את הבקשה. */
function personalData_(email, studentId) {
  var kids = linkedStudents_(email);
  var list = kids.map(function (s) {
    return { id: s['מזהה תלמיד'], name: s['שם'], className: s['כיתה'], parent: isParentOf_(s, email) };
  });
  if (!kids.length) return { email: email, students: [] };
  var st = studentId ? kids.filter(function (s) { return s['מזהה תלמיד'] === studentId; })[0] : kids[0];
  if (!st) throw new Error('אין הרשאה לתלמיד המבוקש');
  var id = st['מזהה תלמיד'];

  var exams = {};
  readTable_('מבחנים').forEach(function (x) { exams[x['מזהה']] = x; });

  var grades = readTable_('ציונים')
    .filter(function (g) { return g['מזהה תלמיד'] === id && g['ציון'] !== ''; })
    .map(function (g) {
      var x = exams[g['מזהה מבחן']] || {};
      return { date: x['תאריך'] || '', subject: x['מקצוע'] || '', topic: x['נושא'] || '',
        grade: g['ציון'], note: g['הערה'], scan: g['קישור למבחן סרוק'] || '' };
    })
    .sort(function (a, b) { return a.date < b.date ? 1 : -1; });

  var att = readTable_('נוכחות').filter(function (a) { return a['מזהה תלמיד'] === id; });
  var summary = { 'נוכח': 0, 'חיסור': 0, 'איחור': 0 };
  att.forEach(function (a) { if (summary.hasOwnProperty(a['סטטוס'])) summary[a['סטטוס']]++; });
  var events = att.filter(function (a) { return a['סטטוס'] !== 'נוכח'; })
    .map(function (a) { return { date: a['תאריך'], period: a['שעה'], subject: a['מקצוע'], status: a['סטטוס'], note: a['הערה'] }; })
    .sort(function (a, b) { return a.date < b.date ? 1 : -1; })
    .slice(0, 60);

  var today = todayStr_();
  var upcoming = Object.keys(exams).map(function (k) { return exams[k]; })
    .filter(function (x) { return x['כיתה'] === st['כיתה'] && x['תאריך'] >= today; })
    .sort(function (a, b) { return a['תאריך'] < b['תאריך'] ? -1 : 1; })
    .map(function (x) { return { date: x['תאריך'], subject: x['מקצוע'], topic: x['נושא'],
      material: x['חומר למבחן'], reviewLink: x['קישור לחומרי חזרה'] }; });

  return {
    email: email,
    students: list,
    selected: { id: id, name: st['שם'], className: st['כיתה'],
      photo: st['הסכמה לתמונה'] === 'כן' ? photoDataUrl_(st['קישור לתמונה']) : '' },
    grades: grades,
    attendance: { summary: summary, events: events },
    upcoming: upcoming,
    extra: parentExtras_(st)
  };
}

/** תמונת התלמיד כ-data URL מקובץ בדרייב (רק כשיש הסכמה). ריק אם אין גישה. */
function photoDataUrl_(link) {
  var m = /[-\w]{25,}/.exec(String(link || ''));
  if (!m) return '';
  try {
    var f = DriveApp.getFileById(m[0]);
    var blob = f.getThumbnail() || f.getBlob();
    if (blob.getBytes().length > 400000) return '';
    return 'data:' + (blob.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) { return ''; }
}

/** להרצה ידנית מהעורך: בדיקה שהחיבור לגיליון עובד. */
function testConnection() {
  Logger.log('מבחנים קרובים: ' + examsData_('').exams.length);
  Logger.log('כיתות: ' + classList_().join(', '));
}

/** נקרא מהדף הציבורי (google.script.run) להחלפת כיתה. מחזיר רק נתונים ציבוריים. */
function getBoard(page, cls) {
  page = ['exams', 'timetable', 'bells'].indexOf(page) >= 0 ? page : 'exams';
  return boardData_(page, String(cls || '').slice(0, 20));
}


/* ===== פס הודעות נע (page=ticker) =====
 * קורא מהלשונית "הודעות" בגיליון: עמודות "הודעה", "פעיל עד" (תאריך, לא חובה), "קישור" (לא חובה).
 * הודעה שתאריך "פעיל עד" שלה עבר – לא מוצגת. &speed= מספר שניות לסיבוב (ברירת מחדל 25). */
function tickerData_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(cacheKey_('b:ticker'));
  if (hit) return JSON.parse(hit);
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var out = [];
  try {
    readTable_('הודעות').forEach(function (r) {
      var text = String(r['הודעה'] || '').trim();
      if (!text) return;
      var until = r['פעיל עד'];
      if (until instanceof Date) until = Utilities.formatDate(until, TZ, 'yyyy-MM-dd');
      if (until && String(until) < today) return;
      var link = String(r['קישור'] || '').trim();
      if (!/^https:\/\//i.test(link)) link = '';
      out.push({ text: text.slice(0, 300), link: link });
    });
  } catch (err) { /* אין לשונית הודעות */ }
  cache.put(cacheKey_('b:ticker'), JSON.stringify(out), CACHE_SECONDS);
  return out;
}

/** דף פס ההודעות הנע (מהלשונית "הודעות"), להטמעה בראש האתר. */
function tickerPage_(p) {
  var esc = function (v) {
    return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  };
  var speed = Math.min(120, Math.max(5, Number(p.speed) || 25));
  var items = tickerData_().map(function (m) {
    var t = esc(m.text);
    return '<span class="m">' + (m.link ? '<a href="' + esc(m.link) + '" target="_blank" rel="noopener">' + t + '</a>' : t) + '</span>';
  });
  if (!items.length) items = ['<span class="m">ברוכים הבאים לאתר בית הספר</span>'];
  var row = items.join('<span class="sep">•</span>');
  var html = '<!DOCTYPE html><html lang="he" dir="rtl"><head><meta charset="utf-8"><style>' +
    'html,body{margin:0;overflow:hidden;background:#fff;font:600 20px/1.4 system-ui,Arial,sans-serif;color:#1d2a3a}' +
    '.bar{display:flex;align-items:center;height:50px;box-sizing:border-box;border-top:3px solid #1f5fd1;border-bottom:3px solid #1f5fd1;background:#f3f7ff;overflow:hidden}' +
    '.tag{flex:none;background:#1f5fd1;color:#fff;padding:0 16px;height:100%;display:flex;align-items:center;z-index:1}' +
    '.view{flex:1;overflow:hidden;position:relative;height:100%}' +
    '.track{position:absolute;top:50%;display:flex;white-space:nowrap;transform:translateY(-50%);animation:move ' + speed + 's linear infinite;right:100%}' +
    '.view:hover .track{animation-play-state:paused}' +
    '.m{padding:0 8px}.sep{color:#1f5fd1;padding:0 18px}a{color:#1f5fd1;text-decoration:underline}' +
    '@keyframes move{from{right:100%;transform:translate(0,-50%)}to{right:0;transform:translate(100%,-50%)}}' +
    '@media (prefers-reduced-motion:reduce){.track{animation:none;right:0;transform:translateY(-50%);white-space:normal}}' +
    '</style></head><body><div class="bar"><div class="tag">הודעות</div><div class="view"><div class="track">' + row +
    '</div></div></div></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('הודעות')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ===== לוח שנה ציבורי (page=calendar) =====
 * קורא מהלשונית "לוח שנה": תאריך, עד תאריך (לא חובה), אירוע, סוג (חופשה/אסיפה/טיול/מבחן/אירוע), לכיתות (ריק = כולם), קישור.
 * מוצגים אירועים מהיום והלאה, מקובצים לפי חודש. &class=ז1 מסנן לכיתה (אירועים בלי כיתות מוצגים תמיד). */
function calendarData_() {
  var cache = CacheService.getScriptCache();
  var key = cacheKey_('b:calendar');
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var today = todayStr_();
  var out = readTable_('לוח שנה').filter(function (r) {
    var d = String(r['תאריך'] || ''), end = String(r['עד תאריך'] || '') || d;
    return /^\d{4}-\d{2}-\d{2}$/.test(d) && String(r['אירוע'] || '') && end >= today;
  }).map(function (r) {
    var link = String(r['קישור'] || '');
    return { date: r['תאריך'], end: /^\d{4}-\d{2}-\d{2}$/.test(r['עד תאריך'] || '') ? r['עד תאריך'] : '',
      title: String(r['אירוע']).slice(0, 200), kind: String(r['סוג'] || '').slice(0, 20),
      classes: String(r['לכיתות'] || '').slice(0, 100), link: /^https:\/\//i.test(link) ? link : '' };
  }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  try { cache.put(key, JSON.stringify(out), CACHE_SECONDS); } catch (err) { /* גדול מדי למטמון */ }
  return out;
}

/** דף לוח השנה הציבורי, עם סינון לפי כיתה (&class=). */
function calendarPage_(p) {
  var esc = function (v) {
    return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  };
  var cls = String(p['class'] || '').trim().slice(0, 20);
  var months = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר'];
  var days = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];
  var colors = { 'חופשה': '#2e7d32', 'אסיפה': '#6a1b9a', 'טיול': '#ef6c00', 'מבחן': '#c62828' };
  var fmt = function (d) {
    var x = new Date(d + 'T12:00:00');
    return 'יום ' + days[x.getDay()] + ', ' + Number(d.slice(8, 10)) + '.' + Number(d.slice(5, 7));
  };
  var list = calendarData_().filter(function (ev) {
    if (!cls || !ev.classes) return true;
    return ev.classes.split(/[,\s]+/).indexOf(cls) >= 0;
  });
  var body = '', lastMonth = '';
  list.forEach(function (ev) {
    var m = ev.date.slice(0, 7);
    if (m !== lastMonth) {
      if (lastMonth) body += '</ul>';
      body += '<h2>' + months[Number(m.slice(5, 7)) - 1] + ' ' + m.slice(0, 4) + '</h2><ul>';
      lastMonth = m;
    }
    var when = fmt(ev.date) + (ev.end && ev.end !== ev.date ? ' עד ' + fmt(ev.end) : '');
    var title = ev.link ? '<a href="' + esc(ev.link) + '" target="_blank" rel="noopener">' + esc(ev.title) + '</a>' : esc(ev.title);
    var tag = ev.kind ? '<span class="tag" style="background:' + (colors[ev.kind] || '#1f5fd1') + '">' + esc(ev.kind) + '</span>' : '';
    body += '<li><div class="when">' + when + '</div><div class="what">' + tag + title +
      (ev.classes ? '<span class="cls">' + esc(ev.classes) + '</span>' : '') + '</div></li>';
  });
  if (lastMonth) body += '</ul>'; else body = '<p class="empty">אין אירועים קרובים.</p>';
  var html = '<!DOCTYPE html><html lang="he" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>' +
    'body{margin:0;padding:12px 16px;font:16px/1.5 system-ui,Arial,sans-serif;color:#1d2a3a;background:#fff}' +
    'h2{font-size:18px;color:#1f5fd1;border-bottom:2px solid #1f5fd1;padding-bottom:4px;margin:18px 0 8px}' +
    'ul{list-style:none;margin:0;padding:0}li{display:flex;gap:16px;padding:8px 0;border-bottom:1px solid #e3e8f0;flex-wrap:wrap}' +
    '.when{flex:none;width:200px;color:#55637a}.what{flex:1;min-width:180px}' +
    '.tag{color:#fff;border-radius:10px;padding:1px 9px;font-size:13px;margin-left:8px}' +
    '.cls{color:#55637a;font-size:13px;margin-right:8px}a{color:#1f5fd1}.empty{color:#55637a}' +
    '</style></head><body>' + body + '</body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('לוח שנה')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ===== שיחרורון: בקשת הורה לשחרור מוקדם =====
 * נשלח מהאזור האישי (פרויקט C) עם אסימון זהות. רק מי שרשום כהורה 1 / הורה 2 של התלמיד יכול לשלוח.
 * כל בקשה נשמרת כשורה בלשונית "שיחרורים", ומופיעה למורים במערכת הצוות. */
var RELEASE_TAB = 'שיחרורים';
var RELEASE_HEADERS = ['נשלח', 'תאריך שחרור', 'מזהה תלמיד', 'שם התלמיד', 'כיתה', 'שם ההורה', 'מייל ההורה', 'סיבה'];

/** האם המייל רשום כהורה 1 או הורה 2 של התלמיד (תלמיד עצמו לא נחשב הורה). */
function isParentOf_(s, email) {
  return [s['מייל הורה 1'], s['מייל הורה 2']].some(function (m) { return lower_(m) === email; });
}

/** טקסט חופשי לגיליון: מונע פירוש כנוסחה. */
function cellText_(v, max) {
  var t = String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

/** שמירת שיחרורון מההורה: רק הורה רשום, תאריך מהיום ועד חודשיים קדימה, ומגן מנוסחאות. */
function releaseSubmit_(email, body) {
  var st = linkedStudents_(email).filter(function (s) { return s['מזהה תלמיד'] === String(body.studentId || ''); })[0];
  if (!st || !isParentOf_(st, email)) throw new Error('רק הורה שרשום בבית הספר יכול לשלוח שיחרורון לילד שלו');
  var parent = cellText_(body.parentName, 60);
  if (!parent) throw new Error('חסר שם ההורה');
  var date = String(body.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('תאריך לא תקין');
  var today = todayStr_();
  var max = Utilities.formatDate(new Date(Date.now() + 60 * 864e5), TZ, 'yyyy-MM-dd');
  if (date < today) throw new Error('אי אפשר לבחור תאריך שעבר');
  if (date > max) throw new Error('אפשר לשלוח שיחרורון עד חודשיים מראש');
  var values = {
    'נשלח': Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'),
    'תאריך שחרור': date,
    'מזהה תלמיד': st['מזהה תלמיד'], 'שם התלמיד': st['שם'], 'כיתה': st['כיתה'],
    'שם ההורה': parent, 'מייל ההורה': email, 'סיבה': cellText_(body.reason, 300)
  };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = ss_();
    var sh = ss.getSheetByName(RELEASE_TAB);
    if (!sh) {
      sh = ss.insertSheet(RELEASE_TAB);
      sh.setRightToLeft(true);
      sh.getRange(1, 1, 1, RELEASE_HEADERS.length).setValues([RELEASE_HEADERS]).setFontWeight('bold').setBackground('#dfe8f5');
      sh.setFrozenRows(1);
    }
    var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
    var row = headers.map(function (h) { return values.hasOwnProperty(h) ? values[h] : ''; });
    var r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, date: date, student: st['שם'] };
}
