/* =================== הסעות =================== *
 * טבלת הסעות ואחראי הסעות: כל שורה היא קו הסעה ביום מסוים (או בכל יום).
 * כל הצוות רואה. רק מנהל מערכת יכול להוסיף, לערוך ולמחוק (נבדק בשרת).
 * הנתונים בלשונית "הסעות" (נוצרת לבד בפעם הראשונה).
 */
var TR_TAB_ = 'הסעות';
var TR_HEADERS_ = ['מזהה', 'יום', 'כיוון', 'קו / יעד', 'שעה', 'חברה / נהג', 'טלפון נהג',
  'אחראי הסעה', 'מייל אחראי', 'טלפון אחראי', 'הערות', 'עודכן ע"י', 'עודכן ב'];
var TR_DAYS_ = ['כל יום', 'ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי'];
var TR_DIRS_ = ['הלוך (בוקר)', 'חזור (צהריים)'];

/** יוצר את הלשונית "הסעות" עם הכותרות, בפעם הראשונה שמישהו פותח את המסך. */
function ensureTrSetup_() {
  var ss = ss_();
  if (ss.getSheetByName(TR_TAB_)) return;
  var sh = ss.insertSheet(TR_TAB_);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, TR_HEADERS_.length).setValues([TR_HEADERS_]).setFontWeight('bold').setBackground('#dfe8f5');
  sh.setFrozenRows(1);
  sh.getRange(2, 1, 500, TR_HEADERS_.length).setNumberFormat('@');
}

/** ממיר שורת הסעה לאובייקט למסך. מסיר את הגרש (') שמונע מהגיליון להפוך טלפון/שעה למספר. */
function trView_(r) {
  var u = function (v) { return String(v || '').replace(/^'/, ''); };
  return {
    id: r['מזהה'], day: r['יום'] || 'כל יום', dir: r['כיוון'], route: u(r['קו / יעד']), time: u(r['שעה']),
    company: u(r['חברה / נהג']), companyPhone: u(r['טלפון נהג']), staff: r['אחראי הסעה'], staffEmail: lower_(r['מייל אחראי']),
    staffPhone: u(r['טלפון אחראי']), note: u(r['הערות']), updatedBy: r['עודכן ע"י'], updatedAt: r['עודכן ב']
  };
}

/** רק מנהל מערכת ("מנהל מערכת" = כן בלשונית המורים) יכול לשנות הסעות. זו ההגנה האמיתית – לא המסך. */
function requireTrAdmin_() {
  var me = requireTeacher_();
  if (!me.isAdmin) throw new Error('רק מנהל מערכת יכול לערוך את טבלת ההסעות');
  return me;
}

/** טבלת ההסעות לכל הצוות (קריאה בלבד), ממוינת לפי יום, כיוון ושעה. canEdit אומר למסך אם להציג טופס עריכה. */
function api_trInit() {
  var me = requireTeacher_();
  ensureTrSetup_();
  var order = {};
  TR_DAYS_.forEach(function (d, i) { order[d] = i; });
  var rows = readTable_(TR_TAB_).map(trView_).sort(function (a, b) {
    return (order[a.day] || 0) - (order[b.day] || 0) || String(a.dir).localeCompare(String(b.dir), 'he') ||
      String(a.time).localeCompare(String(b.time)) || String(a.route).localeCompare(String(b.route), 'he');
  });
  rows.forEach(function (r) { r.mine = !!r.staffEmail && r.staffEmail === me.email; });
  return { me: me, canEdit: !!me.isAdmin, days: TR_DAYS_, dirs: TR_DIRS_, rows: rows, teachers: me.isAdmin ? teachersList_() : [] };
}

/** מנהל בלבד. p = {id?, day, dir, route, time, company, companyPhone, staffEmail, staffPhone, note} */
function api_trSave(p) {
  var me = requireTrAdmin_();
  ensureTrSetup_();
  p = p || {};
  var clean = function (v, max) { v = String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); return /^[=+\-@]/.test(v) ? "'" + v : v; };
  var day = TR_DAYS_.indexOf(String(p.day)) >= 0 ? String(p.day) : 'כל יום';
  var dir = TR_DIRS_.indexOf(String(p.dir)) >= 0 ? String(p.dir) : '';
  if (!dir) throw new Error('בחרו כיוון');
  var route = clean(p.route, 80);
  if (!route) throw new Error('כתבו קו או יעד');
  var time = String(p.time || '');
  if (time && !/^\d{1,2}:\d{2}$/.test(time)) throw new Error('שעה לא תקינה');
  var phone = function (v) { v = String(v || '').trim(); if (v && !/^[0-9+\-\s()]{6,20}$/.test(v)) throw new Error('מספר טלפון לא תקין: ' + v); return v ? "'" + v : ''; };
  var staffName = '', staffEmail = lower_(p.staffEmail);
  if (staffEmail) {
    var t = findTeacher_(staffEmail);
    if (!t) throw new Error('האחראי לא נמצא בלשונית המורים');
    staffName = t['שם'] || staffEmail;
  }
  var obj = {
    'יום': day, 'כיוון': dir, 'קו / יעד': route, 'שעה': time ? "'" + time : '',
    'חברה / נהג': clean(p.company, 80), 'טלפון נהג': phone(p.companyPhone),
    'אחראי הסעה': staffName, 'מייל אחראי': staffEmail, 'טלפון אחראי': phone(p.staffPhone),
    'הערות': clean(p.note, 300), 'עודכן ע"י': me.name, 'עודכן ב': Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')
  };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (p.id) {
      var r = readTable_(TR_TAB_).filter(function (x) { return x['מזהה'] === String(p.id); })[0];
      if (!r) throw new Error('השורה לא נמצאה');
      updateRow_(TR_TAB_, r._row, obj);
      obj['מזהה'] = r['מזהה'];
    } else {
      obj['מזהה'] = 'T' + Date.now().toString(36).toUpperCase();
      appendObjects_(TR_TAB_, [obj]);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, id: obj['מזהה'] };
}

/** מחיקת הסעה – מנהל בלבד. */
function api_trDelete(id) {
  requireTrAdmin_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = readTable_(TR_TAB_).filter(function (x) { return x['מזהה'] === String(id); })[0];
    if (!r) throw new Error('השורה לא נמצאה');
    deleteRows_(TR_TAB_, [r._row]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
