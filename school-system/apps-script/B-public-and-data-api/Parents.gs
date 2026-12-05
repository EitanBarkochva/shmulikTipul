/* ===== מסך הורים: מידע נוסף על הילד באזור האישי =====
 * נקרא מתוך personalData_ אחרי שכבר נבדק שהמייל המאומת רשום ליד התלמיד.
 * מחזיר רק מידע על הילד עצמו ועל הכיתה שלו:
 *   מחנך/ת, מערכת היום (כולל מילוי מקום), שעות פרטניות שהילד השתתף בהן, אירועים קרובים לכיתה.
 * בשעות הפרטניות לא נשלחים שמות של תלמידים אחרים שהיו באותה שעה. */

function homeroomOf_(cls) {
  return readTable_('מורים').filter(function (t) {
    return String(t['מחנך כיתה'] || '').split(/[,\s]+/).indexOf(cls) >= 0;
  }).map(function (t) { return String(t['שם'] || ''); }).filter(String);
}

/** מערכת היום (או יום ראשון הקרוב בשבת) לכיתה אחת, לפי סדר הצלצולים. */
function classDay_(cls) {
  var w = weekDates_(todayStr_());
  var data = dailyWeekData_(w.dates);
  var day = data.days[w.selected] || {};
  var lessons = [];
  data.bells.forEach(function (b) {
    var list = day[cls + '|' + b.period];
    if (!list) return;
    list.forEach(function (c) {
      lessons.push({ period: b.period, start: b.start, end: b.end, subject: c.s, teacher: c.t, sub: c.r ? 1 : 0, open: c.p ? 1 : 0 });
    });
  });
  return { date: w.selected, isToday: w.selected === todayStr_(), lessons: lessons };
}

/** שעות פרטניות שהילד השתתף בהן ב-120 הימים האחרונים. רק תאריך, מורה, נושא ומשך – בלי שמות ילדים אחרים ובלי הערות המורה. */
function childIndiv_(id) {
  var from = new Date();
  from.setDate(from.getDate() - 120);
  var fromStr = Utilities.formatDate(from, TZ, 'yyyy-MM-dd');
  return readTable_('שעות פרטניות').filter(function (r) {
    return String(r['תאריך'] || '') >= fromStr &&
      String(r['מזהי תלמידים'] || '').split(/,\s*/).indexOf(String(id)) >= 0;
  }).map(function (r) {
    return { date: r['תאריך'], teacher: r['מורה'], topic: String(r['נושא'] || '').slice(0, 200), minutes: Number(r['משך (דקות)']) || 0 };
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
}

/** אירועים מלוח השנה לחודשיים הקרובים: של כל בית הספר, או שהכיתה רשומה בהם. */
function classEvents_(cls) {
  var limit = new Date();
  limit.setDate(limit.getDate() + 60);
  var lim = Utilities.formatDate(limit, TZ, 'yyyy-MM-dd');
  return calendarData_().filter(function (ev) {
    if (ev.date > lim) return false;
    return !ev.classes || ev.classes.split(/[,\s]+/).indexOf(cls) >= 0;
  }).slice(0, 12);
}

/** כל המידע הנוסף למסך ההורים. כל חלק עטוף ב-safe: תקלה בחלק אחד לא מפילה את כל הדף. */
function parentExtras_(st) {
  var safe = function (f, dflt) { try { return f(); } catch (e) { return dflt; } };
  var cls = st['כיתה'], base = safe(function () { return ScriptApp.getService().getUrl(); }, '');
  return {
    homeroom: safe(function () { return homeroomOf_(cls); }, []),
    day: safe(function () { return classDay_(cls); }, null),
    indiv: safe(function () { return childIndiv_(st['מזהה תלמיד']); }, []),
    events: safe(function () { return classEvents_(cls); }, []),
    absences: safe(function () { return childAbsences_(st['מזהה תלמיד']); }, []),
    absReasons: ABS_STUDENT_REASONS_,
    links: {
      today: base + '?page=today&class=' + encodeURIComponent(cls),
      timetable: base + '?page=timetable&class=' + encodeURIComponent(cls),
      calendar: base + '?page=calendar&class=' + encodeURIComponent(cls)
    }
  };
}

/* ===== דיווח היעדרות של תלמיד מההורה =====
 * רק מי שרשום כהורה 1 / הורה 2 של התלמיד. נשמר בלשונית "היעדרויות" (אותה לשונית של מערכת הצוות). */
var ABS_TAB_B_ = 'היעדרויות';
var ABS_HEADERS_B_ = ['מזהה', 'סוג', 'שם', 'מייל מורה', 'מזהה תלמיד', 'כיתה', 'מתאריך', 'עד תאריך',
  'סיבה', 'פירוט', 'דווח ע"י', 'מייל המדווח', 'נשלח', 'סטטוס'];
var ABS_STUDENT_REASONS_ = ['מחלה', 'אירוע משפחתי', 'תור לרופא / טיפול', 'נסיעה', 'אחר'];

/** מוסיף ימים לתאריך yyyy-MM-dd (גרסה של פרויקט B). */
function addDaysB_(dateStr, n) {
  var d = new Date(dateStr + 'T12:00:00');
  d.setDate(d.getDate() + n);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/** שמירת דיווח היעדרות מההורה: בודק שהמייל המאומת הוא הורה של הילד, תאריכים וסיבה, ומגן מנוסחאות. */
function absenceSubmit_(email, body) {
  var st = linkedStudents_(email).filter(function (s) { return s['מזהה תלמיד'] === String(body.studentId || ''); })[0];
  if (!st || !isParentOf_(st, email)) throw new Error('רק הורה שרשום בבית הספר יכול לדווח על היעדרות של הילד שלו');
  var parent = cellText_(body.parentName, 60);
  if (!parent) throw new Error('חסר שם ההורה');
  var from = String(body.from || ''), to = String(body.to || body.from || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('בחרו תאריכים');
  if (to < from) throw new Error('תאריך הסיום לפני תאריך ההתחלה');
  var today = todayStr_();
  if (from < addDaysB_(today, -14)) throw new Error('אפשר לדווח עד שבועיים אחורה');
  if (from > addDaysB_(today, 120)) throw new Error('אפשר לדווח עד 4 חודשים מראש');
  if (to > addDaysB_(from, 60)) throw new Error('דיווח אחד יכול להיות עד 60 יום');
  var reason = String(body.reason || '');
  if (ABS_STUDENT_REASONS_.indexOf(reason) < 0) throw new Error('בחרו סיבה');
  var note = cellText_(body.note, 300);
  if (reason === 'אחר' && !note) throw new Error('כתבו פירוט לסיבה "אחר"');
  var values = {
    'מזהה': 'H' + Date.now().toString(36).toUpperCase(), 'סוג': 'תלמיד', 'שם': st['שם'],
    'מזהה תלמיד': st['מזהה תלמיד'], 'כיתה': st['כיתה'], 'מתאריך': from, 'עד תאריך': to,
    'סיבה': reason, 'פירוט': note, 'דווח ע"י': parent + ' (הורה)', 'מייל המדווח': email,
    'נשלח': Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), 'סטטוס': 'חדש'
  };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = ss_();
    var sh = ss.getSheetByName(ABS_TAB_B_);
    if (!sh) {
      sh = ss.insertSheet(ABS_TAB_B_);
      sh.setRightToLeft(true);
      sh.getRange(1, 1, 1, ABS_HEADERS_B_.length).setValues([ABS_HEADERS_B_]).setFontWeight('bold').setBackground('#dfe8f5');
      sh.setFrozenRows(1);
    }
    var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
    var row = headers.map(function (h) { return values.hasOwnProperty(h) ? values[h] : ''; });
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, from: from, to: to, student: st['שם'], studentId: st['מזהה תלמיד'], reason: reason, note: String(note).replace(/^'/, ''), by: values['דווח ע"י'] };
}

/** היעדרויות מדווחות של הילד: מחודש אחורה ואילך. */
function childAbsences_(id) {
  var from = addDaysB_(todayStr_(), -30);
  return readTableRaw_(ABS_TAB_B_).filter(function (r) {
    return r['סוג'] === 'תלמיד' && r['מזהה תלמיד'] === String(id) && String(r['עד תאריך'] || r['מתאריך']) >= from;
  }).map(function (r) {
    return { from: r['מתאריך'], to: r['עד תאריך'] || r['מתאריך'], reason: r['סיבה'], note: String(r['פירוט'] || '').replace(/^'/, ''),
      by: r['דווח ע"י'], status: r['סטטוס'] || 'חדש' };
  }).sort(function (a, b) { return a.from < b.from ? 1 : -1; });
}
