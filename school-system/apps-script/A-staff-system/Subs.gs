/* =================== מילוי מקום =================== *
 * 1. מורה או מנהל פותחים בקשה: מורה חסר, תאריך, השיעורים שלו (ממערכת השעות) ורשימת מורים לפנות אליהם.
 * 2. כל מורה שהתבקש רואה את הבקשה במערכת הצוות. הראשון שלוחץ "אני מחליף/ה" מקבל את השיעור.
 * 3. המנהל מאשר או דוחה. רק החלפה שאושרה נספרת בדוח החודשי לתשלום.
 * כל שיעור הוא שורה בלשונית "מילוי מקום".
 */

function teachersList_() {
  return readTable_(SHEETS.TEACHERS)
    .filter(function (t) { return t['מייל']; })
    .map(function (t) { return { email: lower_(t['מייל']), name: t['שם'] || t['מייל'] }; })
    .sort(function (a, b) { return a.name.localeCompare(b.name, 'he'); });
}

/** שם המורה לפי מייל (או המייל עצמו אם אין שם). */
function teacherName_(email) {
  var t = findTeacher_(email);
  return t ? (t['שם'] || email) : email;
}

/** ממיר שורת מילוי מקום לאובייקט למסך, כולל דגלים: התבקשתי? לקחתי? אפשר לבטל? */
function subView_(r, me) {
  var asked = String(r['מורים שהתבקשו'] || '').split(/[,\s]+/).map(lower_).filter(String);
  var takerEmail = lower_(r['מייל ממלא מקום']);
  return {
    id: r['מזהה'], row: r._row, date: r['תאריך'], period: String(r['שעה']), className: r['כיתה'], subject: r['מקצוע'],
    absent: r['מורה חסר'], absentEmail: lower_(r['מייל מורה חסר']), status: r['סטטוס'], taker: r['ממלא מקום'],
    takerEmail: takerEmail, note: r['הערה'], openedBy: lower_(r['נפתח ע"י']), askedCount: asked.length,
    askedMe: asked.indexOf(me.email) >= 0, mine: takerEmail === me.email,
    canCancel: me.isAdmin || lower_(r['נפתח ע"י']) === me.email,
    asked: (me.isAdmin || lower_(r['נפתח ע"י']) === me.email) ? asked : []
  };
}

/** נתונים למסך: רשימת מורים, הבקשות שרלוונטיות למשתמש, ולמנהל – הכול. */
function api_subInit() {
  var me = requireTeacher_();
  var from = Utilities.formatDate(new Date(Date.now() - 14 * 864e5), TZ, 'yyyy-MM-dd');
  var rows = readTable_(SHEETS.SUBS).filter(function (r) { return String(r['תאריך']) >= from; })
    .map(function (r) { return subView_(r, me); })
    .filter(function (v) { return me.isAdmin || v.askedMe || v.mine || v.openedBy === me.email || v.absentEmail === me.email; })
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : Number(a.period) - Number(b.period); });
  return { me: me, teachers: teachersList_(), periods: lessonBells_(), today: todayStr_(), requests: rows };
}

/** השיעורים של המורה החסר באותו יום, ומי מהמורים פנוי בכל אחת מהשעות. */
function api_subLessons(absentEmail, dateStr) {
  requireTeacher_();
  var date = parseDate_(dateStr);
  absentEmail = lower_(absentEmail);
  var lessons = lessonsForDay_(absentEmail, date);
  var day = dayName_(date);
  var busy = {}; // period -> {email:true}
  readTable_(SHEETS.TIMETABLE).forEach(function (r) {
    if (r['יום'] !== day) return;
    var p = String(r['שעה']);
    (busy[p] = busy[p] || {})[lower_(r['מייל מורה'])] = true;
  });
  // מי שכבר לקח מילוי מקום באותה שעה – לא פנוי
  readTable_(SHEETS.SUBS).forEach(function (r) {
    if (r['תאריך'] !== dateStr || ['נלקח', 'אושר'].indexOf(r['סטטוס']) < 0) return;
    var p = String(r['שעה']);
    (busy[p] = busy[p] || {})[lower_(r['מייל ממלא מקום'])] = true;
  });
  var busyOut = {};
  Object.keys(busy).forEach(function (p) { busyOut[p] = Object.keys(busy[p]); });
  return { lessons: lessons, busy: busyOut };
}

/** פותח בקשה: שורה לכל שיעור. p = {absentEmail, date, lessons:[{period,className,subject}], ask:[emails], note} */
function api_subCreate(p) {
  var me = requireTeacher_();
  var date = parseDate_(p.date);
  if (String(p.date) < todayStr_()) throw new Error('אי אפשר לפתוח בקשה לתאריך שעבר');
  var absent = findTeacher_(lower_(p.absentEmail));
  if (!absent) throw new Error('המורה החסר לא נמצא בלשונית המורים');
  var valid = {};
  teachersList_().forEach(function (t) { valid[t.email] = true; });
  var ask = (p.ask || []).map(lower_).filter(function (e) { return valid[e] && e !== lower_(absent['מייל']); });
  if (!ask.length) throw new Error('בחרו לפחות מורה אחד לפנות אליו');
  var lessons = (p.lessons || []).filter(function (l) { return l && String(l.period) && l.className; });
  if (!lessons.length) throw new Error('בחרו לפחות שיעור אחד');
  if (lessons.length > 12) throw new Error('יותר מדי שיעורים בבקשה אחת');
  var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  var base = 'S' + Date.now().toString(36).toUpperCase();
  var objs = lessons.map(function (l, i) {
    return {
      'מזהה': base + '-' + (i + 1), 'תאריך': date, 'שעה': String(l.period).slice(0, 10),
      'כיתה': String(l.className).slice(0, 20), 'מקצוע': String(l.subject || '').slice(0, 40),
      'מורה חסר': absent['שם'] || absent['מייל'], 'מייל מורה חסר': lower_(absent['מייל']),
      'מורים שהתבקשו': ask.join(', '), 'סטטוס': 'פתוח', 'הערה': String(p.note || '').slice(0, 300),
      'נפתח ע"י': me.email, 'נפתח ב': stamp
    };
  });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { appendObjects_(SHEETS.SUBS, objs); } finally { lock.releaseLock(); }
  return { created: objs.length, ids: objs.map(function (o) { return o['מזהה']; }) };
}

/** מוצא בקשת מילוי מקום לפי מזהה, או זורק שגיאה. */
function findSub_(id) {
  var r = readTable_(SHEETS.SUBS).filter(function (x) { return x['מזהה'] === id; })[0];
  if (!r) throw new Error('הבקשה לא נמצאה');
  return r;
}

/** מורה שהתבקש לוקח את השיעור. הראשון מקבל. */
function api_subAccept(id) {
  var me = requireTeacher_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = findSub_(id);
    var asked = String(r['מורים שהתבקשו'] || '').split(/[,\s]+/).map(lower_);
    if (asked.indexOf(me.email) < 0 && !me.isAdmin) throw new Error('הבקשה הזו לא נשלחה אליך');
    if (r['סטטוס'] !== 'פתוח') throw new Error(r['סטטוס'] === 'נלקח' || r['סטטוס'] === 'אושר'
      ? 'מורה אחר כבר לקח את השיעור הזה' : 'הבקשה כבר לא פתוחה');
    updateRow_(SHEETS.SUBS, r._row, { 'סטטוס': 'נלקח', 'ממלא מקום': me.name, 'מייל ממלא מקום': me.email,
      'נלקח ב': Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm') });
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** המנהל מאשר או דוחה החלפה שנלקחה. דחייה מחזירה את הבקשה למצב פתוח. */
function api_subDecide(id, approve) {
  var me = requireAdmin_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = findSub_(id);
    if (r['סטטוס'] !== 'נלקח' && !(r['סטטוס'] === 'אושר' && !approve)) throw new Error('אפשר לאשר רק החלפה שמורה לקח');
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    if (approve) updateRow_(SHEETS.SUBS, r._row, { 'סטטוס': 'אושר', 'החלטת מנהל ע"י': me.email, 'החלטה ב': stamp });
    else updateRow_(SHEETS.SUBS, r._row, { 'סטטוס': 'פתוח', 'ממלא מקום': '', 'מייל ממלא מקום': '', 'נלקח ב': '',
      'החלטת מנהל ע"י': me.email, 'החלטה ב': stamp });
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** ביטול בקשה (מי שפתח אותה או מנהל). */
function api_subCancel(id) {
  var me = requireTeacher_();
  var r = findSub_(id);
  if (!me.isAdmin && lower_(r['נפתח ע"י']) !== me.email) throw new Error('רק מי שפתח את הבקשה או מנהל יכולים לבטל');
  if (r['סטטוס'] === 'אושר' && !me.isAdmin) throw new Error('החלפה שאושרה יכול לבטל רק מנהל');
  updateRow_(SHEETS.SUBS, r._row, { 'סטטוס': 'בוטל' });
  return { ok: true };
}

/** דוח לתשלום: החלפות שאושרו בחודש (yyyy-MM). מנהל רואה את כולם, מורה רק את עצמו. */
function api_subReport(month) {
  var me = requireTeacher_();
  month = /^\d{4}-\d{2}$/.test(String(month || '')) ? String(month) : todayStr_().slice(0, 7);
  var by = {};
  readTable_(SHEETS.SUBS).forEach(function (r) {
    if (r['סטטוס'] !== 'אושר' || String(r['תאריך']).slice(0, 7) !== month) return;
    var e = lower_(r['מייל ממלא מקום']);
    if (!me.isAdmin && e !== me.email) return;
    var o = (by[e] = by[e] || { email: e, name: r['ממלא מקום'] || e, count: 0, lessons: [] });
    o.count++;
    o.lessons.push({ date: r['תאריך'], period: String(r['שעה']), className: r['כיתה'], subject: r['מקצוע'], absent: r['מורה חסר'] });
  });
  var list = Object.keys(by).map(function (k) {
    by[k].lessons.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : Number(a.period) - Number(b.period); });
    return by[k];
  }).sort(function (a, b) { return b.count - a.count; });
  return { month: month, rows: list, total: list.reduce(function (s, x) { return s + x.count; }, 0) };
}
