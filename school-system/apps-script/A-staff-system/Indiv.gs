/* =================== שעות פרטניות =================== *
 * כל מורה רושם כל שעה פרטנית שקיים: תאריך, שעה, משך, כיתה, תלמידים ונושא.
 * המכסה השבועית של כל מורה = מספר השעות במערכת השעות שהמקצוע שלהן מכיל "פרטני".
 * מכסה אחרת למורה מסוים: כותבים מספר בעמודה "שעות פרטניות בשבוע" בלשונית המורים (גוברת על המערכת).
 * "שעה" = שיעור אחד: הדקות שנרשמו מחולקות באורך שיעור רגיל לפי הצלצולים (אצלנו 40 דקות).
 * המורה רואה את ההתקדמות שלו. המנהל רואה את כל המורים: השבוע, החודש, ומי בפיגור.
 * כל שעה היא שורה בלשונית "שעות פרטניות".
 */

var INDIV_SUBJECT_RE_ = /פרטני/;

/** כמה שעות "פרטני" יש לכל מורה במערכת השעות השבועית: {מייל: מספר}. */
function timetableIndivCounts_() {
  var c = {};
  readTable_(SHEETS.TIMETABLE).forEach(function (r) {
    if (!INDIV_SUBJECT_RE_.test(String(r['מקצוע'] || ''))) return;
    var e = lower_(r['מייל מורה']);
    if (e) c[e] = (c[e] || 0) + 1;
  });
  return c;
}

/** {quota, source}: source = 'manual' (עמודה בלשונית המורים) או 'timetable' (ממערכת השעות). */
function indivQuota_(teacherRow, counts) {
  var own = parseFloat(String((teacherRow && teacherRow['שעות פרטניות בשבוע']) || '').replace(',', '.'));
  if (!isNaN(own)) return { quota: own, source: 'manual' };
  counts = counts || timetableIndivCounts_();
  return { quota: counts[lower_(teacherRow && teacherRow['מייל'])] || 0, source: 'timetable' };
}

/** אורך שיעור רגיל בדקות: האורך הנפוץ ביותר בצלצולים (ברירת מחדל 45). */
var PERIOD_MIN_ = 0;
/** אורך שיעור רגיל בדקות (נשמר בזיכרון לריצה אחת). */
function periodMinutes_() {
  if (PERIOD_MIN_) return PERIOD_MIN_;
  var counts = {}, best = 45, n = 0;
  lessonBells_().forEach(function (b) {
    var d = toMinutes_(b.end) - toMinutes_(b.start);
    if (d >= 20 && d <= 120) counts[d] = (counts[d] || 0) + 1;
  });
  Object.keys(counts).forEach(function (k) { if (counts[k] > n) { n = counts[k]; best = Number(k); } });
  PERIOD_MIN_ = best;
  return best;
}

/** בפעם הראשונה: יוצר את הלשונית ואת עמודת המכסה הידנית בלשונית המורים (כמו "הקמת הגיליון"). */
function ensureIndivSetup_() {
  var ss = ss_();
  if (!ss.getSheetByName(SHEETS.INDIV)) {
    var sh = ss.insertSheet(SHEETS.INDIV);
    sh.setRightToLeft(true);
    var h = HEADERS[SHEETS.INDIV];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#dfe8f5');
    sh.setFrozenRows(1);
  }
  var tIdx = headerIndex_(SHEETS.TEACHERS);
  if (!tIdx['שעות פרטניות בשבוע']) {
    var ts = sheet_(SHEETS.TEACHERS);
    ts.getRange(1, ts.getLastColumn() + 1).setValue('שעות פרטניות בשבוע').setFontWeight('bold').setBackground('#dfe8f5');
    dataChanged_(SHEETS.TEACHERS);
  }
}

/** יום ראשון של השבוע שבו נמצא התאריך (yyyy-MM-dd). */
function weekStartStr_(dateStr) {
  var d = parseDate_(dateStr);
  d.setDate(d.getDate() - Number(Utilities.formatDate(d, TZ, 'u')) % 7);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/** מוסיף (או מחסיר) ימים לתאריך בפורמט yyyy-MM-dd. */
function addDaysStr_(dateStr, n) {
  var d = parseDate_(dateStr);
  d.setDate(d.getDate() + n);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/** ממיר שורת שעה פרטנית מהגיליון לאובייקט למסך. */
function indivView_(r) {
  var min = Number(r['משך (דקות)']) || 0;
  return {
    id: r['מזהה'], date: r['תאריך'], time: r['שעה'], minutes: min, className: r['כיתה'],
    students: r['תלמידים'], topic: r['נושא'], note: r['הערה'], teacher: r['מורה'], email: lower_(r['מייל מורה'])
  };
}

/** דקות -> שעות פרטניות (שיעורים), בדיוק של עשירית. */
function hours_(min) { return Math.round(min * 10 / periodMinutes_()) / 10; }

/** סיכום לשבוע ולחודש של מורה אחד, מתוך שורות שכבר סוננו אליו. */
function indivSummary_(rows, quota, today) {
  var ws = weekStartStr_(today), we = addDaysStr_(ws, 6), month = today.slice(0, 7);
  var week = 0, mon = 0;
  rows.forEach(function (r) {
    if (r.date >= ws && r.date <= we) week += r.minutes;
    if (String(r.date).slice(0, 7) === month) mon += r.minutes;
  });
  return { quota: quota, weekHours: hours_(week), monthHours: hours_(mon), weekStart: ws, weekEnd: we, periodMin: periodMinutes_() };
}

/** נתונים ללשונית: המכסה שלי, ההתקדמות, והשעות שרשמתי ב-60 הימים האחרונים. */
function api_indivInit() {
  var me = requireTeacher_();
  ensureIndivSetup_();
  var today = todayStr_();
  var from = addDaysStr_(today, -60);
  var mine = readTable_(SHEETS.INDIV)
    .filter(function (r) { return lower_(r['מייל מורה']) === me.email && String(r['תאריך']) >= from; })
    .map(indivView_)
    .sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : (a.time < b.time ? 1 : -1); });
  var q = indivQuota_(findTeacher_(me.email));
  var summary = indivSummary_(mine, q.quota, today);
  summary.source = q.source;
  return { me: me, today: today, summary: summary, rows: mine };
}

/** תלמידי כיתה לבחירה (מזהה ושם בלבד). */
function api_indivStudents(className) {
  requireTeacher_();
  return studentsOfClass_(String(className || '')).map(function (s) { return { id: s['מזהה תלמיד'], name: s['שם'] }; });
}

/** p = {date, time, minutes, className, studentIds:[], topic, note} */
function api_indivSave(p) {
  var me = requireTeacher_();
  ensureIndivSetup_();
  p = p || {};
  var today = todayStr_();
  var date = String(p.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('בחרו תאריך');
  if (date > today) throw new Error('רושמים שעה פרטנית אחרי שהתקיימה. אי אפשר לרשום תאריך עתידי.');
  if (date < addDaysStr_(today, -60)) throw new Error('אפשר לרשום עד 60 יום אחורה');
  var time = String(p.time || '');
  if (time && !/^\d{1,2}:\d{2}$/.test(time)) throw new Error('שעה לא תקינה');
  var minutes = Math.round(Number(p.minutes));
  if (!(minutes >= 10 && minutes <= 240)) throw new Error('משך השעה צריך להיות בין 10 ל-240 דקות');
  var cls = String(p.className || '');
  var byId = {};
  studentsOfClass_(cls).forEach(function (s) { byId[s['מזהה תלמיד']] = s['שם']; });
  var ids = (p.studentIds || []).map(String).filter(function (id) { return byId.hasOwnProperty(id); });
  if (!ids.length) throw new Error('בחרו לפחות תלמיד אחד');
  if (ids.length > 15) throw new Error('יותר מדי תלמידים לשעה פרטנית אחת');
  var topic = String(p.topic || '').trim();
  if (!topic) throw new Error('כתבו נושא');
  var clean = function (v, max) { v = String(v || '').slice(0, max); return /^[=+\-@]/.test(v) ? "'" + v : v; };
  var obj = {
    'מזהה': 'P' + Date.now().toString(36).toUpperCase(), 'תאריך': parseDate_(date), 'שעה': time ? "'" + time : '',
    'משך (דקות)': minutes, 'מורה': me.name, 'מייל מורה': me.email, 'כיתה': cls,
    'תלמידים': ids.map(function (id) { return byId[id]; }).join(', '), 'מזהי תלמידים': ids.join(', '),
    'נושא': clean(topic, 200), 'הערה': clean(p.note, 300),
    'נרשם ב': Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')
  };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { appendObjects_(SHEETS.INDIV, [obj]); } finally { lock.releaseLock(); }
  return { ok: true, id: obj['מזהה'] };
}

/** מחיקה: המורה שרשם, או מנהל. */
function api_indivDelete(id) {
  var me = requireTeacher_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = readTable_(SHEETS.INDIV).filter(function (x) { return x['מזהה'] === String(id); })[0];
    if (!r) throw new Error('הרישום לא נמצא');
    if (!me.isAdmin && lower_(r['מייל מורה']) !== me.email) throw new Error('אפשר למחוק רק רישום שלך');
    deleteRows_(SHEETS.INDIV, [r._row]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/**
 * מעקב למנהל לחודש (yyyy-MM): לכל מורה – מכסה שבועית, השבוע הנוכחי, סה"כ בחודש,
 * הנדרש עד היום (מכסה × מספר השבועות שהתחילו בחודש עד היום), ופירוט השעות.
 */
function api_indivReport(month) {
  var me = requireAdmin_();
  ensureIndivSetup_();
  var today = todayStr_();
  month = /^\d{4}-\d{2}$/.test(String(month || '')) ? String(month) : today.slice(0, 7);
  var first = month + '-01';
  var last = Utilities.formatDate(new Date(Number(month.slice(0, 4)), Number(month.slice(5, 7)), 0), TZ, 'yyyy-MM-dd');
  var until = last < today ? last : today;
  var weeks = 0;
  if (first <= until) {
    for (var ws = weekStartStr_(first); ws <= until; ws = addDaysStr_(ws, 7)) weeks++;
  }
  var all = readTable_(SHEETS.INDIV).map(indivView_);
  var counts = timetableIndivCounts_();
  var rows = readTable_(SHEETS.TEACHERS).filter(function (t) { return t['מייל']; }).map(function (t) {
    var email = lower_(t['מייל']);
    var mine = all.filter(function (r) { return r.email === email; });
    var inMonth = mine.filter(function (r) { return String(r.date).slice(0, 7) === month; })
      .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    var q = indivQuota_(t, counts), quota = q.quota;
    var s = indivSummary_(mine, quota, today);
    var monthHours = hours_(inMonth.reduce(function (n, r) { return n + r.minutes; }, 0));
    var required = Math.round(quota * weeks * 10) / 10;
    var students = {};
    inMonth.forEach(function (r) { String(r.students || '').split(/,\s*/).forEach(function (n) { if (n) students[n] = 1; }); });
    return {
      name: t['שם'] || email, email: email, quota: quota, source: q.source, weekHours: s.weekHours,
      monthHours: monthHours, required: required, sessions: inMonth.length, students: Object.keys(students).length,
      rows: inMonth.map(function (r) { return { date: r.date, time: r.time, minutes: r.minutes, className: r.className, students: r.students, topic: r.topic }; })
    };
  }).sort(function (a, b) { return a.name.localeCompare(b.name, 'he'); });
  return { month: month, weeks: weeks, weekStart: weekStartStr_(today), periodMin: periodMinutes_(), rows: rows };
}
