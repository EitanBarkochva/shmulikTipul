/**
 * TipulSmulik - דף ההורים
 * פרויקט נפרד שמציג להורה דף לקריאה בלבד לפי קישור אישי.
 * הפרויקט הזה יכול רק לקרוא נתונים, ואין בו שום פעולה של המטפל.
 */

// להדביק כאן את מזהה הגיליון מתוך מסך "הגדרות" באתר המטפל
var SHEET_ID = 'PASTE_SHEET_ID_HERE';
// השם שיופיע בראש הדף
var THERAPIST_NAME = 'שמוליק';

var TZ = 'Asia/Jerusalem';

// אותו סדר עמודות כמו באתר המטפל
var COLS = {
  'מטופלים': ['id', 'name', 'birthDate', 'parentName', 'parentPhone', 'parentEmail', 'reason', 'startDate', 'price', 'status', 'folderId', 'photoId', 'notes', 'createdAt'],
  'פגישות': ['id', 'patientId', 'start', 'duration', 'eventId', 'attendance', 'summary', 'score', 'domain', 'share', 'sentAt', 'docId'],
  'יעדים': ['id', 'patientId', 'text', 'createdAt', 'status'],
  'קישורי הורים': ['patientId', 'token', 'createdAt', 'active']
};

function doGet(e) {
  var token = String((e && e.parameter && e.parameter.k) || '');
  var data = null;
  if (/^[a-f0-9]{64}$/.test(token)) {
    try { data = load_(token); } catch (err) { console.error(err); data = null; }
  }
  var t = HtmlService.createTemplateFromFile('Parent');
  t.d = data;
  t.therapist = THERAPIST_NAME;
  return t.evaluate()
    .setTitle(data ? 'מעקב טיפול - ' + data.name : 'מעקב טיפול')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag('robots', 'noindex, nofollow');
}

// נתוני הילד נשמרים במטמון ל-5 דקות. בדיקת תוקף הקישור נעשית תמיד מול הגיליון,
// כך שביטול קישור או העברה לארכיון חוסמים מיד.
var CACHE_TTL = 300;
var CACHE_CHUNK = 30000;

/** קריאה אחת לכל לשונית */
function read_(ss, title) {
  var cols = COLS[title];
  var values = ss.getSheetByName(title).getDataRange().getValues().slice(1)
    .filter(function (row) { return row.slice(0, cols.length).join('') !== ''; });
  return values.map(function (row) {
    var o = {};
    cols.forEach(function (c, i) {
      var v = row[i];
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm");
      o[c] = v === undefined ? '' : String(v);
    });
    return o;
  });
}

function cacheGet_(name) {
  var c = CacheService.getScriptCache();
  var n = Number(c.get(name + '#n'));
  if (!n) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push(name + '#' + i);
  var parts = c.getAll(keys), str = '';
  for (var j = 0; j < n; j++) {
    if (parts[keys[j]] == null) return null;
    str += parts[keys[j]];
  }
  try { return JSON.parse(str); } catch (e) { return null; }
}

function cachePut_(name, obj) {
  var str = JSON.stringify(obj);
  var n = Math.max(1, Math.ceil(str.length / CACHE_CHUNK));
  if (n > 60) return;
  var o = {};
  for (var i = 0; i < n; i++) o[name + '#' + i] = str.substr(i * CACHE_CHUNK, CACHE_CHUNK);
  o[name + '#n'] = String(n);
  try { CacheService.getScriptCache().putAll(o, CACHE_TTL); } catch (e) { /* מטמון לא חובה */ }
}

function load_(token) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var link = read_(ss, 'קישורי הורים').filter(function (l) { return l.token === token && l.active === 'כן'; })[0];
  if (!link) return null;
  var key = 'child_' + link.patientId;
  var cached = cacheGet_(key);
  if (cached) return cached;
  var data = loadChild_(ss, link.patientId);
  if (data) cachePut_(key, data);
  return data;
}

function loadChild_(ss, patientId) {
  var link = { patientId: patientId };
  var p = read_(ss, 'מטופלים').filter(function (x) { return x.id === link.patientId && x.status === 'פעיל'; })[0];
  if (!p) return null;

  var nowIso = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm");
  var sessions = read_(ss, 'פגישות').filter(function (s) { return s.patientId === p.id; })
    .sort(function (a, b) { return a.start < b.start ? -1 : 1; });

  var next = sessions.filter(function (s) { return s.attendance === 'מתוכננת' && s.start >= nowIso; })[0];
  var scores = sessions.filter(function (s) { return s.score !== '' && !isNaN(Number(s.score)) && s.attendance !== 'בוטלה'; })
    .map(function (s) { return { date: s.start, score: Number(s.score) }; });
  var summaries = sessions.filter(function (s) {
    return s.share === 'כן' && s.attendance === 'התקיימה' && s.summary.trim();
  }).reverse().map(function (s) { return { date: s.start, text: s.summary }; });
  var goals = read_(ss, 'יעדים').filter(function (g) { return g.patientId === p.id; })
    .map(function (g) { return { text: g.text, done: g.status === 'הושג' }; });

  var photo = '';
  if (p.photoId) {
    try {
      var b = DriveApp.getFileById(p.photoId).getBlob();
      photo = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
    } catch (err) { photo = ''; }
  }

  return {
    name: p.name, photo: photo,
    next: next ? next.start : '',
    sessionsDone: sessions.filter(function (s) { return s.attendance === 'התקיימה'; }).length,
    scores: scores, summaries: summaries, goals: goals
  };
}

var DAYS = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];

function fmt(iso) {
  var d = String(iso);
  return d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4);
}

function fmtNext(iso) {
  var d = Utilities.parseDate(iso.slice(0, 16).replace('T', ' '), TZ, 'yyyy-MM-dd HH:mm');
  var dow = Number(Utilities.formatDate(d, TZ, 'u')) % 7; // 1=שני ... 7=ראשון
  return 'יום ' + DAYS[dow] + ', ' + fmt(iso) + ' בשעה ' + iso.slice(11, 16);
}

/** גרף SVG פשוט של הציונים. כל הטקסט מספרי או תאריכים, אין קלט חופשי. */
function chartSvg(points) {
  var W = 640, H = 220, L = 40, R = 16, T = 16, B = 36, n = points.length;
  var x = function (i) { return n === 1 ? (L + W - R) / 2 : L + i * (W - L - R) / (n - 1); };
  var y = function (v) { return T + (10 - v) * (H - T - B) / 9; };
  var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="גרף התקדמות">';
  [1, 4, 7, 10].forEach(function (v) {
    s += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(v) + '" y2="' + y(v) + '" stroke="#e3e6eb"/>' +
      '<text x="' + (L - 8) + '" y="' + (y(v) + 4) + '" font-size="12" fill="#667085" text-anchor="end">' + v + '</text>';
  });
  s += '<path d="' + points.map(function (p, i) { return (i ? 'L' : 'M') + x(i) + ' ' + y(p.score); }).join(' ') +
    '" fill="none" stroke="#3b6fd8" stroke-width="2.5"/>';
  var step = Math.max(1, Math.ceil(n / 8));
  points.forEach(function (p, i) {
    s += '<circle cx="' + x(i) + '" cy="' + y(p.score) + '" r="4" fill="#3b6fd8"/>';
    if (i % step === 0 || i === n - 1) {
      s += '<text x="' + x(i) + '" y="' + (H - 12) + '" font-size="11" fill="#667085" text-anchor="middle">' + fmt(p.date).slice(0, 5) + '</text>';
    }
  });
  return s + '</svg>';
}
