/* =================== היעדרויות =================== *
 * טופס היעדרות למורים ולתלמידים: מתאריך, עד תאריך, סיבה ופירוט.
 * - מורה מדווח על עצמו במערכת הצוות. מנהל יכול לדווח גם על מורה אחר.
 * - היעדרות תלמיד: ההורה מדווח מהאזור האישי (פרויקט B כותב לאותה לשונית),
 *   ובמערכת הצוות המחנך של הכיתה או מנהל יכולים לדווח.
 * - מנהל רואה את כל ההיעדרויות ומסמן "טופל". מחנך רואה את היעדרויות התלמידים בכיתה שלו.
 * - בהיעדרות של מורה יש כפתורים שפותחים בקשת מילוי מקום לכל יום.
 * - בדף הנוכחות, תלמיד עם היעדרות מדווחת מסומן מראש "חיסור" (אם עוד לא נשמרה נוכחות).
 * כל היעדרות היא שורה בלשונית "היעדרויות" (נוצרת לבד בפעם הראשונה).
 */
var ABS_TAB_ = 'היעדרויות';
var ABS_HEADERS_ = ['מזהה', 'סוג', 'שם', 'מייל מורה', 'מזהה תלמיד', 'כיתה', 'מתאריך', 'עד תאריך',
  'סיבה', 'פירוט', 'דווח ע"י', 'מייל המדווח', 'נשלח', 'סטטוס'];
var ABS_REASONS_ = {
  'מורה': ['מחלה', 'מילואים', 'השתלמות', 'אירוע משפחתי', 'יום אישי', 'אחר'],
  'תלמיד': ['מחלה', 'אירוע משפחתי', 'תור לרופא / טיפול', 'נסיעה', 'אחר']
};

/** יוצר את הלשונית "היעדרויות" עם הכותרות, אם היא עוד לא קיימת. נקרא בכל כניסה ללשונית. */
function ensureAbsSetup_() {
  var ss = ss_();
  if (ss.getSheetByName(ABS_TAB_)) return;
  var sh = ss.insertSheet(ABS_TAB_);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, ABS_HEADERS_.length).setValues([ABS_HEADERS_]).setFontWeight('bold').setBackground('#dfe8f5');
  sh.setFrozenRows(1);
}

/** ממיר שורה מהגיליון לאובייקט שנשלח למסך (שמות שדות באנגלית, סטטוס ברירת מחדל "חדש"). */
function absView_(r) {
  return {
    id: r['מזהה'], kind: r['סוג'], name: r['שם'], email: lower_(r['מייל מורה']), studentId: r['מזהה תלמיד'],
    className: r['כיתה'], from: r['מתאריך'], to: r['עד תאריך'] || r['מתאריך'], reason: r['סיבה'], note: r['פירוט'],
    by: r['דווח ע"י'], byEmail: lower_(r['מייל המדווח']), sent: r['נשלח'], status: r['סטטוס'] || 'חדש'
  };
}

/** הכיתות שהמורה מחנך (מהעמודה "מחנך כיתה"), כרשימה. אפשר כמה כיתות מופרדות בפסיק. */
function homeroomClasses_(me) {
  return String(me.homeroom || '').split(/[,\s]+/).filter(String);
}

/** ימי לימודים (ראשון–שישי) בטווח, החל מהיום, עד 10 ימים: למילוי מקום. */
function absSchoolDays_(from, to, today) {
  var out = [], d = parseDate_(from < today ? today : from);
  for (var i = 0; i < 70 && out.length < 10; i++) {
    var s = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    if (s > to) break;
    if (Number(Utilities.formatDate(d, TZ, 'u')) !== 6) out.push(s);
    d.setDate(d.getDate() + 1);
  }
  return out;
}

/** נתונים ללשונית ההיעדרויות. ההרשאות: מנהל רואה הכל, מחנך רואה את תלמידי הכיתה שלו, מורה רואה רק את שלו. מחזיר גם ימים לכפתורי מילוי מקום. */
function api_absInit() {
  var me = requireTeacher_();
  ensureAbsSetup_();
  var today = todayStr_();
  var from = addDaysStr_(today, -30);
  var mine = homeroomClasses_(me);
  var rows = readTable_(ABS_TAB_).map(absView_).filter(function (a) {
    if (a.to < from) return false;
    if (me.isAdmin) return true;
    if (a.kind === 'מורה') return a.email === me.email;
    return mine.indexOf(a.className) >= 0 || a.byEmail === me.email;
  }).sort(function (a, b) { return a.from < b.from ? 1 : a.from > b.from ? -1 : 0; });
  rows.forEach(function (a) {
    a.canDelete = me.isAdmin || a.byEmail === me.email || (a.kind === 'מורה' && a.email === me.email);
    if (a.kind === 'מורה' && a.to >= today) a.subDays = absSchoolDays_(a.from, a.to, today);
  });
  return {
    me: me, today: today, reasons: ABS_REASONS_, rows: rows, homeroom: mine,
    teachers: me.isAdmin ? teachersList_() : [],
    studentClasses: me.isAdmin ? null : mine
  };
}

/** p = {kind:'מורה'|'תלמיד', teacherEmail, className, studentId, from, to, reason, note} */
function api_absSave(p) {
  var me = requireTeacher_();
  ensureAbsSetup_();
  p = p || {};
  var kind = p.kind === 'תלמיד' ? 'תלמיד' : 'מורה';
  var today = todayStr_();
  var from = String(p.from || ''), to = String(p.to || p.from || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('בחרו תאריכים');
  if (to < from) throw new Error('תאריך הסיום לפני תאריך ההתחלה');
  if (from < addDaysStr_(today, -30)) throw new Error('אפשר לדווח עד 30 יום אחורה');
  if (from > addDaysStr_(today, 180)) throw new Error('אפשר לדווח עד חצי שנה מראש');
  if (to > addDaysStr_(from, 90)) throw new Error('היעדרות אחת יכולה להיות עד 90 יום');
  var reason = String(p.reason || '');
  if (ABS_REASONS_[kind].indexOf(reason) < 0) throw new Error('בחרו סיבה');
  var note = String(p.note || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, 300);
  if (reason === 'אחר' && !note) throw new Error('כתבו פירוט לסיבה "אחר"');
  if (/^[=+\-@]/.test(note)) note = "'" + note;
  var obj = {
    'מזהה': 'H' + Date.now().toString(36).toUpperCase(), 'סוג': kind, 'מתאריך': from, 'עד תאריך': to,
    'סיבה': reason, 'פירוט': note, 'דווח ע"י': me.name, 'מייל המדווח': me.email,
    'נשלח': Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), 'סטטוס': 'חדש'
  };
  if (kind === 'מורה') {
    var email = lower_(p.teacherEmail || me.email);
    if (email !== me.email && !me.isAdmin) throw new Error('אפשר לדווח רק על ההיעדרות שלך');
    var t = findTeacher_(email);
    if (!t) throw new Error('המורה לא נמצא בלשונית המורים');
    obj['שם'] = t['שם'] || email; obj['מייל מורה'] = email;
  } else {
    var cls = String(p.className || '');
    if (!me.isAdmin && homeroomClasses_(me).indexOf(cls) < 0) throw new Error('רק המחנך של הכיתה או מנהל יכולים לדווח על היעדרות תלמיד. הורים מדווחים מהאזור האישי.');
    var st = studentsOfClass_(cls).filter(function (s) { return s['מזהה תלמיד'] === String(p.studentId || ''); })[0];
    if (!st) throw new Error('בחרו תלמיד');
    obj['שם'] = st['שם']; obj['מזהה תלמיד'] = st['מזהה תלמיד']; obj['כיתה'] = cls;
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(ABS_TAB_);
    var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
    var row = headers.map(function (h) { return obj.hasOwnProperty(h) ? obj[h] : ''; });
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    dataChanged_(ABS_TAB_);
  } finally { lock.releaseLock(); }
  var out = { ok: true, id: obj['מזהה'] };
  if (kind === 'מורה' && to >= today) { out.email = obj['מייל מורה']; out.subDays = absSchoolDays_(from, to, today); }
  return out;
}

/** מוצא שורת היעדרות לפי מזהה (כולל מספר השורה _row לעדכון/מחיקה). זורק שגיאה אם לא נמצאה. */
function findAbs_(id) {
  var r = readTable_(ABS_TAB_).filter(function (x) { return x['מזהה'] === String(id); })[0];
  if (!r) throw new Error('הדיווח לא נמצא');
  return r;
}

/** מחיקת דיווח: מנהל, מי שדיווח, או המורה עצמו בהיעדרות שלו. נעול כדי ששתי מחיקות לא יתנגשו. */
function api_absDelete(id) {
  var me = requireTeacher_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = findAbs_(id), a = absView_(r);
    if (!(me.isAdmin || a.byEmail === me.email || (a.kind === 'מורה' && a.email === me.email))) throw new Error('אפשר למחוק רק דיווח שלך');
    deleteRows_(ABS_TAB_, [r._row]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** מנהל: סימון "טופל" / ביטול הסימון. */
function api_absHandle(id, done) {
  requireAdmin_();
  var r = findAbs_(id);
  updateRow_(ABS_TAB_, r._row, { 'סטטוס': done ? 'טופל' : 'חדש' });
  return { ok: true };
}

/** תלמידים עם היעדרות מדווחת בתאריך: {מזהה: סיבה}. משמש את דף הנוכחות. */
function reportedAbsences_(date) {
  var out = {};
  if (!ss_().getSheetByName(ABS_TAB_)) return out;
  readTable_(ABS_TAB_).forEach(function (r) {
    if (r['סוג'] !== 'תלמיד' || !r['מזהה תלמיד']) return;
    var from = String(r['מתאריך']), to = String(r['עד תאריך'] || from);
    if (date >= from && date <= to) out[r['מזהה תלמיד']] = r['סיבה'] + (r['פירוט'] ? ': ' + r['פירוט'] : '');
  });
  return out;
}
