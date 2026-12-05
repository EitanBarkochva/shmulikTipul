/**
 * מבחנים: מזהים, בדיקת עומס, שמירה.
 */

/** מזהה מבחן חדש בפורמט E-0001 (מונה בלשונית ההגדרות, תחת נעילה). */
function nextExamId_() {
  var n = settingNumber_('מונה מבחנים', 0) + 1;
  // אם מישהו הזין מזהים ידנית – מוודאים שלא נוצר כפול
  var used = {};
  readTable_(SHEETS.EXAMS).forEach(function (e) { used[e['מזהה']] = true; });
  var id;
  do { id = 'E-' + ('000' + n).slice(-4); n++; } while (used[id]);
  setSetting_('מונה מבחנים', String(n - 1));
  return id;
}

/** תחילת השבוע (יום ראשון) של תאריך yyyy-MM-dd, כמחרוזת. */
function weekStart_(dateStr) {
  var d = parseDate_(dateStr);
  d.setDate(d.getDate() - d.getDay());
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/**
 * מחזיר רשימת אזהרות עומס למבחן מוצע.
 * exams – רשימת המבחנים הקיימת (מ-readTable_), excludeId – מזהה המבחן עצמו בעריכה.
 */
function examLoadWarnings_(exam, exams, excludeId) {
  var maxDay = settingNumber_('מקסימום מבחנים ביום לכיתה', 1);
  var maxWeek = settingNumber_('מקסימום מבחנים בשבוע לכיתה', 3);
  var sameClass = exams.filter(function (e) {
    return e['כיתה'] === exam.className && e['מזהה'] !== excludeId;
  });
  var sameDay = sameClass.filter(function (e) { return e['תאריך'] === exam.date; });
  var ws = weekStart_(exam.date);
  var sameWeek = sameClass.filter(function (e) {
    return e['תאריך'] && weekStart_(e['תאריך']) === ws;
  });
  var w = [];
  if (sameDay.length + 1 > maxDay) {
    w.push('ביום הזה כבר ' + (sameDay.length === 1 ? 'יש מבחן' : 'יש ' + sameDay.length + ' מבחנים') +
      ' לכיתה ' + exam.className + ': ' +
      sameDay.map(function (e) { return e['מקצוע']; }).join(', '));
  }
  if (sameWeek.length + 1 > maxWeek) {
    w.push('בשבוע הזה יהיו ' + (sameWeek.length + 1) + ' מבחנים לכיתה ' + exam.className +
      ' (המקסימום שנקבע: ' + maxWeek + ')');
  }
  return w;
}

/** בדיקת שדות חובה (תאריך, כיתה, מקצוע, נושא) ותקינות התאריך. זורק שגיאה בעברית שמוצגת למורה. */
function validateExam_(exam) {
  ['date', 'className', 'subject', 'topic'].forEach(function (k) {
    if (!exam[k] || !String(exam[k]).trim()) throw new Error('חסר שדה חובה: ' +
      { date: 'תאריך', className: 'כיתה', subject: 'מקצוע', topic: 'נושא' }[k]);
  });
  parseDate_(exam.date);
}

/** שומר מבחן חדש (או מעדכן אם יש exam.id) ומחזיר את המזהה. */
function saveExamInternal_(exam) {
  validateExam_(exam);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var exams = readTable_(SHEETS.EXAMS);
    var warnings = examLoadWarnings_(exam, exams, exam.id || '');
    var fields = {
      'תאריך': parseDate_(exam.date), 'כיתה': exam.className, 'מקצוע': exam.subject,
      'נושא': exam.topic, 'חומר למבחן': exam.material || '',
      'קישור לחומרי חזרה': exam.reviewLink || '', 'מייל מורה': exam.teacherEmail,
      'אזהרת עומס': warnings.join(' | ')
    };
    if (exam.id) {
      var existing = exams.filter(function (e) { return e['מזהה'] === exam.id; })[0];
      if (!existing) throw new Error('המבחן ' + exam.id + ' לא נמצא');
      updateRow_(SHEETS.EXAMS, existing._row, fields);
    } else {
      fields['מזהה'] = nextExamId_();
      appendObjects_(SHEETS.EXAMS, [fields]);
      exam.id = fields['מזהה'];
    }
  } finally {
    lock.releaseLock();
  }
  recheckAllExams_(true);
  return exam.id;
}

/** מחשב מחדש את עמודת "אזהרת עומס" לכל המבחנים ומסמן בצבע. */
function recheckAllExams() { recheckAllExams_(false); }

/** מחשב מחדש את אזהרות העומס לכל המבחנים ומסמן אותן בגיליון. silent=true בלי הודעה (אחרי שמירה/מחיקה). */
function recheckAllExams_(silent) {
  var exams = readTable_(SHEETS.EXAMS);
  var idx = headerIndex_(SHEETS.EXAMS);
  var sh = sheet_(SHEETS.EXAMS);
  var conflicts = 0;
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || !idx['אזהרת עומס']) return;
  // מהירות: במקום שתי כתיבות לכל מבחן, קוראים פעם אחת את עמודת האזהרות ואת הצבעים,
  // משנים בזיכרון, וכותבים כל אחד מהם פעם אחת.
  var warnRange = sh.getRange(2, idx['אזהרת עומס'], lastRow - 1, 1);
  var warns = warnRange.getValues();
  var bgRange = sh.getRange(2, 1, lastRow - 1, lastCol);
  var bgs = bgRange.getBackgrounds();
  var changed = false;
  exams.forEach(function (e) {
    if (!e['תאריך'] || !e['כיתה']) return;
    var others = exams.filter(function (o) { return o._row !== e._row; });
    var w = examLoadWarnings_({ date: e['תאריך'], className: e['כיתה'] }, others, '__none__');
    var text = w.join(' | ');
    var i = e._row - 2, color = text ? '#fde2e1' : '#ffffff';
    if (String(warns[i][0]) !== text) { warns[i][0] = text; changed = true; }
    for (var c = 0; c < lastCol; c++) if (bgs[i][c] !== color) { bgs[i][c] = color; changed = true; }
    if (text) conflicts++;
  });
  if (changed) { warnRange.setValues(warns); bgRange.setBackgrounds(bgs); dataChanged_(SHEETS.EXAMS); }
  if (!silent) toast_(conflicts ? conflicts + ' מבחנים עם אזהרת עומס (מסומנים באדום)' : 'אין התנגשויות במבחנים');
}

/**
 * טריגר פשוט: כשמנהל המערכת עורך ישירות את לשונית המבחנים –
 * נותנים מזהה לשורה חדשה ובודקים עומס מחדש.
 */
function onEdit(e) {
  try {
    var sh = e.range.getSheet();
    if (sh.getName() !== SHEETS.EXAMS || e.range.getRow() < 2) return;
    var idx = headerIndex_(SHEETS.EXAMS);
    for (var r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
      var idCell = sh.getRange(r, idx['מזהה']);
      var hasData = sh.getRange(r, idx['תאריך']).getValue() && sh.getRange(r, idx['כיתה']).getValue();
      if (hasData && !idCell.getValue()) idCell.setValue(nextExamId_());
    }
    recheckAllExams_(true);
  } catch (err) {
    Logger.log(err);
  }
}
