/**
 * אפליקציית הצוות: נוכחות, מבחנים, ציונים, תוכנית שנתית.
 *
 * בחשבון Gmail רגיל (המצב הנוכחי): הדף מוגש מפרויקט C בכתובת  <כתובת C>?app=staff
 * והפונקציות כאן נקראות דרך doPost שב-Api.gs, אחרי אימות זהות המורה.
 * בחשבון Workspace אפשר גם לפתוח ישירות את doGet שכאן (פריסה "בתוך הדומיין").
 * בכל מקרה המורה חייב להופיע בלשונית "מורים".
 */

/**
 * הכתובת של פרויקט A משמשת רק כשרת (doPost ב-Api.gs). אין כאן דף HTML בכוונה:
 * דף HtmlService היה חושף לכל גולש את google.script.run של כל הפונקציות בפרויקט.
 * מורים נכנסים דרך פרויקט C בכתובת  <כתובת C>?app=staff
 */
function doGet(e) {
  return ContentService.createTextOutput('מערכת הצוות נמצאת בקישור "מערכת צוות" באתר הצוות.');
}

/** מכניס קובץ HTML לתוך תבנית (לשימוש עתידי בתבניות מפוצלות). */
function include_(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/** מייל המשתמש: מאומת דרך שער ה-API (Api.gs), או מ-Session בחשבון Workspace. */
function currentEmail_() {
  if (VERIFIED_EMAIL_) return VERIFIED_EMAIL_;
  return lower_(Session.getActiveUser().getEmail());
}

/** השורה של המורה בלשונית המורים לפי מייל, או null. זו הבדיקה שקובעת מי נחשב "צוות". */
function findTeacher_(email) {
  if (!email) return null;
  return readTable_(SHEETS.TEACHERS).filter(function (t) { return lower_(t['מייל']) === email; })[0] || null;
}

/** כל פונקציית api_ מתחילה כאן: מוודאת שהמשתמש הוא איש צוות. */
function requireTeacher_() {
  var email = currentEmail_();
  var t = findTeacher_(email);
  if (!t) throw new Error('אין הרשאה: החשבון ' + (email || '(לא מזוהה)') + ' אינו רשום בלשונית המורים.');
  return { email: email, name: t['שם'], isAdmin: t['מנהל מערכת'] === 'כן', homeroom: t['מחנך כיתה'] };
}

/** שעות השיעור מהלשונית "צלצולים" בלי ההפסקות: [{period, start, end}]. */
function lessonBells_() {
  return readTable_(SHEETS.BELLS)
    .filter(function (b) { return b['סוג'] !== 'הפסקה' && b['שעה'] !== ''; })
    .map(function (b) { return { period: String(b['שעה']), start: b['שעת התחלה'], end: b['שעת סיום'] }; });
}

/** שם היום בעברית (ראשון..שבת) לתאריך, כפי שהוא כתוב בלשונית מערכת השעות. */
function dayName_(date) {
  return DAY_NAMES_BY_U[Number(Utilities.formatDate(date, TZ, 'u'))];
}

/** השיעורים של מורה ביום מסוים, לפי מערכת השעות והצלצולים. */
function lessonsForDay_(email, date) {
  var day = dayName_(date);
  var bells = {};
  lessonBells_().forEach(function (b) { bells[b.period] = b; });
  return readTable_(SHEETS.TIMETABLE)
    .filter(function (r) { return lower_(r['מייל מורה']) === email && r['יום'] === day; })
    .map(function (r) {
      var b = bells[String(r['שעה'])] || {};
      return { period: String(r['שעה']), start: b.start || '', end: b.end || '',
        className: r['כיתה'], subject: r['מקצוע'] };
    })
    .sort(function (a, b) { return Number(a.period) - Number(b.period); });
}

/** השיעור הנוכחי (או זה שמתחיל בעוד כמה דקות). */
function currentLesson_(lessons, now) {
  var grace = settingNumber_('דקות לפני תחילת שיעור', 10);
  var nowMin = toMinutes_(Utilities.formatDate(now, TZ, 'HH:mm'));
  for (var i = 0; i < lessons.length; i++) {
    var s = toMinutes_(lessons[i].start), e = toMinutes_(lessons[i].end);
    if (!isNaN(s) && !isNaN(e) && nowMin >= s - grace && nowMin < e) return lessons[i];
  }
  return null;
}

/** רשימה בלי כפילויות ובלי ערכים ריקים, ממוינת. */
function unique_(arr) {
  var seen = {}, out = [];
  arr.forEach(function (x) { if (x && !seen[x]) { seen[x] = true; out.push(x); } });
  return out.sort();
}

/** הטעינה הראשונית של מערכת הצוות: מי אני, השיעורים שלי היום, השיעור הנוכחי, כיתות, מקצועות ושעות.
 * מריץ פעם אחת גם את עדכון הצלצולים (ensureSchoolBells_). */
function api_init() {
  var me = requireTeacher_();
  try { ensureSchoolBells_(); } catch (e) { console.log('bells: ' + e); }
  var now = new Date();
  var lessons = lessonsForDay_(me.email, now);
  var tt = readTable_(SHEETS.TIMETABLE);
  var teacherRow = findTeacher_(me.email);
  var subjects = unique_(tt.map(function (r) { return r['מקצוע']; })
    .concat(String(teacherRow['מקצועות'] || '').split(/[,،]/).map(function (s) { return s.trim(); })));
  return {
    me: me,
    schoolName: settings_()['שם בית הספר'] || '',
    today: todayStr_(),
    dayName: dayName_(now),
    lessons: lessons,
    current: currentLesson_(lessons, now),
    classes: unique_(readTable_(SHEETS.STUDENTS).map(function (s) { return s['כיתה']; })),
    subjects: subjects,
    periods: lessonBells_(),
    statuses: ATTENDANCE_STATUSES
  };
}

/** תלמידי כיתה מהלשונית "תלמידים", ממוינים לפי שם. */
function studentsOfClass_(className) {
  return readTable_(SHEETS.STUDENTS)
    .filter(function (s) { return s['כיתה'] === className; })
    .sort(function (a, b) { return a['שם'].localeCompare(b['שם'], 'he'); });
}

/** נושא השיעור מהתוכנית השנתית. */
function planTopic_(email, className, subject, dateStr) {
  var rows = readTable_(SHEETS.PLAN).filter(function (p) {
    return p['כיתה'] === className && p['תאריך'] === dateStr;
  });
  var best = rows.filter(function (p) { return lower_(p['מייל מורה']) === email && (!subject || p['מקצוע'] === subject); })[0]
    || rows.filter(function (p) { return p['מקצוע'] === subject; })[0];
  return best ? best['נושא השיעור'] : '';
}

/** טוען שיעור לסימון נוכחות: תלמידים, סטטוס קיים, נושא. */
function api_getLesson(req) {
  var me = requireTeacher_();
  parseDate_(req.date);
  var existing = {};
  var existingTopic = '';
  readTable_(SHEETS.ATTENDANCE).forEach(function (a) {
    if (a['תאריך'] === req.date && String(a['שעה']) === String(req.period) && a['כיתה'] === req.className) {
      existing[a['מזהה תלמיד']] = { status: a['סטטוס'], note: a['הערה'] };
      existingTopic = existingTopic || a['נושא'];
    }
  });
  var reported = {};
  try { reported = reportedAbsences_(req.date); } catch (e) { reported = {}; }
  var students = studentsOfClass_(req.className).map(function (s) {
    var ex = existing[s['מזהה תלמיד']], rep = reported[s['מזהה תלמיד']];
    return { id: s['מזהה תלמיד'], name: s['שם'], reported: rep || '',
      status: ex ? ex.status : rep ? 'חיסור' : 'נוכח', note: ex ? ex.note : rep ? 'היעדרות מדווחת: ' + rep : '',
      hasPhoto: s['הסכמה לתמונה'] === 'כן' && !!driveIdFromUrl_(s['קישור לתמונה']) };
  });
  return {
    students: students,
    alreadySaved: Object.keys(existing).length > 0,
    topic: existingTopic || planTopic_(me.email, req.className, req.subject, req.date)
  };
}

/** תמונות תלמידים (רק בהסכמה), כ-data URL קטן. נטען בנפרד כדי לא לעכב את הרשימה. */
function api_getPhotos(className) {
  requireTeacher_();
  var out = {};
  studentsOfClass_(className).forEach(function (s) {
    if (s['הסכמה לתמונה'] !== 'כן') return;
    var url = photoDataUrl_(s['קישור לתמונה']);
    if (url) out[s['מזהה תלמיד']] = url;
  });
  return out;
}

/** תמונת תלמיד קטנה כ-data URL (רק אם יש הסכמה לתמונה). אם הקובץ לא נגיש מחזיר ריק. */
function photoDataUrl_(link) {
  var id = driveIdFromUrl_(link);
  if (!id) return '';
  try {
    var f = DriveApp.getFileById(id);
    var blob = f.getThumbnail() || f.getBlob();
    if (blob.getBytes().length > 400000) return '';
    return 'data:' + (blob.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    return '';
  }
}

/** שומר נוכחות לשיעור. שמירה חוזרת מעדכנת את אותן שורות. */
function api_saveAttendance(p) {
  var me = requireTeacher_();
  parseDate_(p.date);
  if (!p.className || !p.period) throw new Error('חסרים כיתה או שעה');
  var validIds = {};
  studentsOfClass_(p.className).forEach(function (s) { validIds[s['מזהה תלמיד']] = s['שם']; });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var existingRows = {};
    readTable_(SHEETS.ATTENDANCE).forEach(function (a) {
      if (a['תאריך'] === p.date && String(a['שעה']) === String(p.period) && a['כיתה'] === p.className) {
        existingRows[a['מזהה תלמיד']] = a._row;
      }
    });
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    var toAppend = [], toUpdate = [];
    p.records.forEach(function (r) {
      if (!validIds.hasOwnProperty(r.id)) return; // מתעלמים מתלמיד שלא בכיתה
      if (ATTENDANCE_STATUSES.indexOf(r.status) < 0) throw new Error('סטטוס לא תקין: ' + r.status);
      var obj = {
        'תאריך': parseDate_(p.date), 'שעה': String(p.period), 'כיתה': p.className,
        'מקצוע': p.subject || '', 'נושא': p.topic || '', 'מזהה תלמיד': r.id,
        'שם תלמיד': validIds[r.id], 'סטטוס': r.status, 'הערה': r.note || '',
        'נרשם ע"י': me.email, 'עודכן ב': stamp
      };
      var row = existingRows[r.id];
      if (row) {
        toUpdate.push({ row: row, values: rowFromObject_(SHEETS.ATTENDANCE, obj) });
      } else {
        toAppend.push(obj);
      }
    });
    writeRows_(SHEETS.ATTENDANCE, toUpdate); // שורות קיימות – בכתיבה אחת לכל בלוק רצוף
    appendObjects_(SHEETS.ATTENDANCE, toAppend);
    dataChanged_(SHEETS.ATTENDANCE);
  } finally {
    lock.releaseLock();
  }
  var absent = p.records.filter(function (r) { return r.status !== 'נוכח'; }).length;
  return { ok: true, message: 'נשמר. ' + absent + ' חיסורים/איחורים.' };
}

/* ---------- מבחנים ---------- */

function canEditExam_(me, exam) {
  return me.isAdmin || lower_(exam['מייל מורה']) === me.email;
}

/** מבחנים מחודש אחורה ואילך, עם סימון אילו מהם המורה רשאי לערוך. */
function api_listExams(className) {
  var me = requireTeacher_();
  var from = new Date(); from.setDate(from.getDate() - 30);
  var fromStr = Utilities.formatDate(from, TZ, 'yyyy-MM-dd');
  return readTable_(SHEETS.EXAMS)
    .filter(function (e) { return e['תאריך'] >= fromStr && (!className || e['כיתה'] === className); })
    .sort(function (a, b) { return a['תאריך'] < b['תאריך'] ? -1 : 1; })
    .map(function (e) {
      return { id: e['מזהה'], date: e['תאריך'], className: e['כיתה'], subject: e['מקצוע'],
        topic: e['נושא'], material: e['חומר למבחן'], reviewLink: e['קישור לחומרי חזרה'],
        warning: e['אזהרת עומס'], canEdit: canEditExam_(me, e) };
    });
}

/** בדיקת עומס לפני שמירה (הדף מציג את האזהרות ומבקש אישור). */
function api_checkExam(exam) {
  requireTeacher_();
  validateExam_(exam);
  return examLoadWarnings_(exam, readTable_(SHEETS.EXAMS), exam.id || '');
}

/** שמירת מבחן חדש, או עריכה של קיים (רק מי שיצר אותו או מנהל). בדיקת העומס עצמה נעשית קודם ב-api_checkExam. */
function api_saveExam(exam) {
  var me = requireTeacher_();
  if (exam.id) {
    var existing = readTable_(SHEETS.EXAMS).filter(function (e) { return e['מזהה'] === exam.id; })[0];
    if (!existing) throw new Error('המבחן לא נמצא');
    if (!canEditExam_(me, existing)) throw new Error('אפשר לערוך רק מבחנים שלך');
    exam.teacherEmail = existing['מייל מורה'];
  } else {
    exam.teacherEmail = me.email;
  }
  return saveExamInternal_(exam);
}

/** מחיקת מבחן: רק מי שיצר אותו או מנהל, ורק אם עוד אין לו ציונים. אחר כך מחושבות מחדש אזהרות העומס. */
function api_deleteExam(id) {
  var me = requireTeacher_();
  var exam = readTable_(SHEETS.EXAMS).filter(function (e) { return e['מזהה'] === id; })[0];
  if (!exam) throw new Error('המבחן לא נמצא');
  if (!canEditExam_(me, exam)) throw new Error('אפשר למחוק רק מבחנים שלך');
  var hasGrades = readTable_(SHEETS.GRADES).some(function (g) { return g['מזהה מבחן'] === id && g['ציון'] !== ''; });
  if (hasGrades) throw new Error('למבחן כבר יש ציונים, ולכן אי אפשר למחוק אותו');
  deleteRows_(SHEETS.EXAMS, [exam._row]);
  recheckAllExams_(true);
  return true;
}

/* ---------- ציונים ---------- */

function api_gradeSheet(examId) {
  var me = requireTeacher_();
  var exam = readTable_(SHEETS.EXAMS).filter(function (e) { return e['מזהה'] === examId; })[0];
  if (!exam) throw new Error('המבחן לא נמצא');
  var existing = {};
  readTable_(SHEETS.GRADES).forEach(function (g) {
    if (g['מזהה מבחן'] === examId) existing[g['מזהה תלמיד']] = g;
  });
  return {
    exam: { id: examId, date: exam['תאריך'], className: exam['כיתה'], subject: exam['מקצוע'], topic: exam['נושא'] },
    canEdit: canEditExam_(me, exam),
    students: studentsOfClass_(exam['כיתה']).map(function (s) {
      var g = existing[s['מזהה תלמיד']] || {};
      return { id: s['מזהה תלמיד'], name: s['שם'], grade: g['ציון'] || '', note: g['הערה'] || '',
        scan: g['קישור למבחן סרוק'] || '' };
    })
  };
}

/** שמירת ציונים למבחן (רק מי שיצר אותו או מנהל): ציון 0–100. שורה קיימת מתעדכנת, וחדשה נוספת רק אם יש ציון. */
function api_saveGrades(examId, rows) {
  var me = requireTeacher_();
  var exam = readTable_(SHEETS.EXAMS).filter(function (e) { return e['מזהה'] === examId; })[0];
  if (!exam) throw new Error('המבחן לא נמצא');
  if (!canEditExam_(me, exam)) throw new Error('אפשר להזין ציונים רק למבחנים שלך');
  var names = {};
  studentsOfClass_(exam['כיתה']).forEach(function (s) { names[s['מזהה תלמיד']] = s['שם']; });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var existing = {};
    readTable_(SHEETS.GRADES).forEach(function (g) {
      if (g['מזהה מבחן'] === examId) existing[g['מזהה תלמיד']] = g._row;
    });
    var toAppend = [], toUpdate = [], saved = 0;
    rows.forEach(function (r) {
      if (!names.hasOwnProperty(r.id)) return;
      var grade = String(r.grade == null ? '' : r.grade).trim();
      if (grade !== '') {
        var n = Number(grade);
        if (isNaN(n) || n < 0 || n > 100) throw new Error('ציון לא תקין עבור ' + names[r.id] + ': ' + grade);
        grade = n;
      }
      if (existing[r.id]) {
        toUpdate.push({ row: existing[r.id], fields: { 'ציון': grade, 'הערה': r.note || '' } });
        saved++;
      } else if (grade !== '') {
        toAppend.push({ 'מזהה מבחן': examId, 'מזהה תלמיד': r.id, 'שם תלמיד': names[r.id],
          'ציון': grade, 'הערה': r.note || '' });
        saved++;
      }
    });
    updateRows_(SHEETS.GRADES, toUpdate); // ציונים קיימים – קריאה וכתיבה אחת לכל בלוק רצוף
    appendObjects_(SHEETS.GRADES, toAppend);
    return { ok: true, message: 'נשמרו ' + saved + ' ציונים' };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- תוכנית שנתית ---------- */

function api_listPlan() {
  var me = requireTeacher_();
  return readTable_(SHEETS.PLAN)
    .filter(function (p) { return lower_(p['מייל מורה']) === me.email; })
    .sort(function (a, b) { return a['תאריך'] < b['תאריך'] ? -1 : 1; })
    .map(function (p) {
      return { row: p._row, className: p['כיתה'], subject: p['מקצוע'], date: p['תאריך'], topic: p['נושא השיעור'] };
    });
}

/** הוספת שורות לתוכנית השנתית של המורה (תאריך, כיתה, מקצוע, נושא). שורות חסרות מדולגות. */
function api_addPlan(rows) {
  var me = requireTeacher_();
  var objs = rows.filter(function (r) { return r.date && r.className && r.topic; }).map(function (r) {
    return { 'מייל מורה': me.email, 'כיתה': r.className, 'מקצוע': r.subject || '',
      'תאריך': parseDate_(r.date), 'נושא השיעור': r.topic };
  });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { appendObjects_(SHEETS.PLAN, objs); } finally { lock.releaseLock(); }
  return objs.length;
}

/** מחיקת שורת תוכנית – רק אם השורה עדיין שייכת למורה ותואמת למה שמוצג אצלו. */
function api_deletePlan(item) {
  var me = requireTeacher_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = readTable_(SHEETS.PLAN).filter(function (p) { return p._row === item.row; })[0];
    if (!row || lower_(row['מייל מורה']) !== me.email || row['תאריך'] !== item.date ||
        row['כיתה'] !== item.className || row['נושא השיעור'] !== item.topic) {
      throw new Error('השורה השתנתה בינתיים. רעננו את הדף ונסו שוב.');
    }
    deleteRows_(SHEETS.PLAN, [item.row]);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** שיחרורון: בקשות שחרור מהיום והלאה, לכל הכיתות (המסך מאפשר סינון לפי כיתה). */
function api_listReleases() {
  requireTeacher_();
  var today = todayStr_();
  return readTable_(SHEETS.RELEASES)
    .filter(function (r) { return String(r['תאריך שחרור']) >= today; })
    .sort(function (a, b) {
      return a['תאריך שחרור'] < b['תאריך שחרור'] ? -1 : a['תאריך שחרור'] > b['תאריך שחרור'] ? 1 : (a['כיתה'] < b['כיתה'] ? -1 : 1);
    })
    .map(function (r) {
      return { date: r['תאריך שחרור'], className: r['כיתה'], student: r['שם התלמיד'], parent: r['שם ההורה'],
        reason: r['סיבה'], sent: r['נשלח'] };
    });
}

/* =================== דשבורד למנהל =================== */

/** רק מי שמסומן "מנהל מערכת = כן" בלשונית המורים. */
function requireAdmin_() {
  var me = requireTeacher_();
  if (!me.isAdmin) throw new Error('הדשבורד פתוח רק למנהלים (עמודה "מנהל מערכת" = כן בלשונית המורים)');
  return me;
}

/** אחוז עם ספרה אחת אחרי הנקודה; null אם המכנה 0. */
function pct_(a, b) { return b ? Math.round(a * 1000 / b) / 10 : null; }

/**
 * נוכחות לפי יום: אחוז הנוכחות = (נוכח + איחור) מתוך כל הרישומים של אותו יום.
 * dateStr ריק = היום. מחזיר גם מגמה של 14 ימי הלימוד האחרונים שיש בהם רישום.
 */
function api_dashboard(dateStr) {
  requireAdmin_();
  var day = /^\d{4}-\d{2}-\d{2}$/.test(String(dateStr || '')) ? String(dateStr) : todayStr_();
  var students = readTable_(SHEETS.STUDENTS);
  var classes = unique_(students.map(function (s) { return s['כיתה']; })).sort();
  var classSize = {};
  students.forEach(function (s) { classSize[s['כיתה']] = (classSize[s['כיתה']] || 0) + 1; });

  // ---- נוכחות ----
  var att = readTable_(SHEETS.ATTENDANCE);
  var byDay = {}; // day -> class -> counts
  att.forEach(function (a) {
    var d = a['תאריך'], c = a['כיתה'];
    if (!d || !c) return;
    var o = ((byDay[d] = byDay[d] || {})[c] = byDay[d][c] || { total: 0, present: 0, absent: 0, late: 0, absentees: {} });
    o.total++;
    if (a['סטטוס'] === 'נוכח') o.present++;
    else if (a['סטטוס'] === 'איחור') { o.present++; o.late++; }
    else if (a['סטטוס'] === 'חיסור') { o.absent++; o.absentees[a['שם תלמיד']] = (o.absentees[a['שם תלמיד']] || 0) + 1; }
  });
  var today = byDay[day] || {};
  var sum = { total: 0, present: 0, absent: 0, late: 0 };
  var perClass = classes.map(function (c) {
    var o = today[c];
    if (!o) return { className: c, size: classSize[c] || 0, recorded: false };
    sum.total += o.total; sum.present += o.present; sum.absent += o.absent; sum.late += o.late;
    var names = Object.keys(o.absentees).sort(function (x, y) { return o.absentees[y] - o.absentees[x]; });
    return { className: c, size: classSize[c] || 0, recorded: true, pct: pct_(o.present, o.total),
      absent: o.absent, late: o.late, records: o.total,
      absentees: names.map(function (n) { return { name: n, lessons: o.absentees[n] }; }) };
  });
  var days = Object.keys(byDay).filter(function (d) { return d <= day; }).sort().slice(-14);
  var trend = days.map(function (d) {
    var t = 0, p = 0, row = { date: d, classes: {} };
    Object.keys(byDay[d]).forEach(function (c) {
      var o = byDay[d][c]; t += o.total; p += o.present; row.classes[c] = pct_(o.present, o.total);
    });
    row.pct = pct_(p, t);
    return row;
  });

  // ---- ציונים ----
  var exams = {};
  readTable_(SHEETS.EXAMS).forEach(function (e) { exams[e['מזהה']] = e; });
  var g = {}; // class -> data
  readTable_(SHEETS.GRADES).forEach(function (r) {
    var e = exams[r['מזהה מבחן']];
    var v = r['ציון'] === '' ? NaN : Number(r['ציון']);
    if (!e || isNaN(v)) return;
    var c = e['כיתה'];
    var G = (g[c] = g[c] || { all: [], subjects: {}, exams: {}, students: {} });
    G.all.push(v);
    (G.subjects[e['מקצוע']] = G.subjects[e['מקצוע']] || []).push(v);
    (G.exams[e['מזהה']] = G.exams[e['מזהה']] || { exam: e, vals: [] }).vals.push(v);
    (G.students[r['שם תלמיד']] = G.students[r['שם תלמיד']] || []).push(v);
  });
  var avg = function (a) { return a.length ? Math.round(a.reduce(function (x, y) { return x + y; }, 0) * 10 / a.length) / 10 : null; };
  var grades = classes.filter(function (c) { return g[c]; }).map(function (c) {
    var G = g[c];
    return {
      className: c, avg: avg(G.all), count: G.all.length,
      failing: G.all.filter(function (v) { return v < 55; }).length,
      subjects: Object.keys(G.subjects).sort().map(function (s) {
        return { subject: s, avg: avg(G.subjects[s]), count: G.subjects[s].length };
      }),
      exams: Object.keys(G.exams).map(function (id) {
        var x = G.exams[id];
        return { date: x.exam['תאריך'], subject: x.exam['מקצוע'], topic: x.exam['נושא'], avg: avg(x.vals),
          count: x.vals.length, min: Math.min.apply(null, x.vals), max: Math.max.apply(null, x.vals) };
      }).sort(function (a, b) { return a.date < b.date ? 1 : -1; }),
      students: Object.keys(G.students).map(function (n) {
        return { name: n, avg: avg(G.students[n]), count: G.students[n].length };
      }).sort(function (a, b) { return a.avg - b.avg; })
    };
  });

  return {
    date: day, classes: classes,
    attendance: { pct: pct_(sum.present, sum.total), absent: sum.absent, late: sum.late, records: sum.total,
      perClass: perClass, trend: trend },
    grades: grades
  };
}
