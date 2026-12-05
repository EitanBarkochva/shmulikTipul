/**
 * הקמת הגיליון, נתוני דוגמה, טריגרים וגיבוי.
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('מערכת בית הספר')
    .addItem('1. הקמת הגיליון (לשוניות וכותרות)', 'setupSpreadsheet')
    .addItem('2. מילוי נתוני דוגמה בדויים', 'fillDemoData')
    .addSeparator()
    .addItem('בדיקת עומס מבחנים מחדש', 'recheckAllExams')
    .addItem('שיוך מבחנים סרוקים', 'linkScannedExams')
    .addItem('גיבוי עכשיו', 'backupSpreadsheet')
    .addSeparator()
    .addItem('התקנת טריגרים (גיבוי יומי, סריקות)', 'installTriggers')
    .addToUi();
}

/** יוצר את כל הלשוניות החסרות עם כותרות, עיצוב ובדיקות קלט. בטוח להריץ שוב. */
function setupSpreadsheet() {
  var ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.setRightToLeft(true);
    var headers = HEADERS[name];
    var existing = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    var existingSet = {};
    existing.forEach(function (h) { if (h) existingSet[String(h).trim()] = true; });
    // מוסיף רק כותרות חסרות, בלי לגעת בעמודות שבית הספר הוסיף
    var missing = headers.filter(function (h) { return !existingSet[h]; });
    if (missing.length) {
      var startCol = existing.filter(String).length ? sh.getLastColumn() + 1 : 1;
      sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn())
      .setFontWeight('bold').setBackground('#dfe8f5');
  });

  // עמודות שעה כטקסט, כדי ש-08:00 יישאר 08:00
  var bellIdx = headerIndex_(SHEETS.BELLS);
  ['שעת התחלה', 'שעת סיום'].forEach(function (h) {
    sheet_(SHEETS.BELLS).getRange(2, bellIdx[h], 200, 1).setNumberFormat('@');
  });

  // בדיקות קלט
  setValidation_(SHEETS.TIMETABLE, 'יום', DAY_ORDER);
  setValidation_(SHEETS.ATTENDANCE, 'סטטוס', ATTENDANCE_STATUSES);
  setValidation_(SHEETS.STUDENTS, 'הסכמה לתמונה', ['כן', 'לא']);
  setValidation_(SHEETS.TEACHERS, 'מנהל מערכת', ['כן', 'לא']);
  setValidation_(SHEETS.BELLS, 'סוג', ['שיעור', 'הפסקה']);

  // הגדרות ברירת מחדל
  var current = settings_();
  var toAdd = DEFAULT_SETTINGS.filter(function (s) { return !current.hasOwnProperty(s[0]); })
    .map(function (s) { return { 'מפתח': s[0], 'ערך': s[1], 'הסבר': s[2] }; });
  appendObjects_(SHEETS.SETTINGS, toAdd);

  // שורת דוגמה ללוח השנה, רק אם הלשונית ריקה
  if (sheet_(SHEETS.EVENTS).getLastRow() < 2) {
    appendObjects_(SHEETS.EVENTS, [{ 'תאריך': todayStr_(), 'עד תאריך': '', 'אירוע': 'דוגמה: אסיפת הורים (למחוק ולמלא אירועים אמיתיים)',
      'סוג': 'אסיפה', 'לכיתות': '', 'קישור': '' }]);
  }
  // הודעה ראשונה לפס ההודעות, רק אם הלשונית ריקה
  if (sheet_(SHEETS.NEWS).getLastRow() < 2) {
    appendObjects_(SHEETS.NEWS, [{ 'הודעה': 'ברוכים הבאים לאתר החדש שלנו!', 'פעיל עד': '', 'קישור': '' }]);
  }

  // מוחק את "גיליון1" הריק אם קיים
  ['Sheet1', 'גיליון1'].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
  toast_('הגיליון הוקם. אפשר להזין נתונים.');
}

/** רשימה נפתחת בעמודה (למשל יום / סוג / סטטוס), כדי שיוזנו רק ערכים שהקוד מכיר. */
function setValidation_(sheetName, header, list) {
  var idx = headerIndex_(sheetName)[header];
  if (!idx) return;
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true)
    .setAllowInvalid(false).build();
  sheet_(sheetName).getRange(2, idx, 999, 1).setDataValidation(rule);
}

/** הודעה קטנה בפינת הגיליון; אם אין גיליון פתוח (טריגר) – נכתבת ליומן. */
function toast_(msg) {
  try { ss_().toast(msg, 'מערכת בית הספר', 6); } catch (e) { Logger.log(msg); }
}

/**
 * ממלא נתוני דוגמה בדויים לגמרי (שמות וכתובות מומצאים),
 * ומוסיף את המשתמש שמריץ כמורה וכהורה – כדי שאפשר יהיה לבדוק את דף הנוכחות ואת התצוגה האישית.
 * אין להריץ על גיליון שכבר יש בו נתונים אמיתיים.
 */
function fillDemoData() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert('נתוני דוגמה',
    'יתווספו תלמידים, מורים ומערכת שעות בדויים. להמשיך?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  var me = Session.getActiveUser().getEmail() || 'teacher@example.org';
  var students = [];
  var names7a = ['נועה כהן', 'איתי לוי', 'מאיה פרץ', 'יונתן אברהם', 'שירה מזרחי'];
  var names7b = ['עומר ביטון', 'תמר שפירא', 'אריאל דהן', 'הילה גולן', 'רון אדלר'];
  names7a.forEach(function (n, i) {
    students.push({ 'מזהה תלמיד': String(1001 + i), 'שם': n, 'כיתה': 'ז1',
      'מייל תלמיד': 'student' + (1001 + i) + '@example.org',
      'מייל הורה 1': i < 2 ? me : 'parent' + (1001 + i) + 'a@example.org',
      'טלפון הורה 1': '050-000000' + i,
      'מייל הורה 2': 'parent' + (1001 + i) + 'b@example.org', 'טלפון הורה 2': '052-000000' + i,
      'תאריך לידה': parseDate_('2013-0' + (i + 1) + '-1' + i), 'הסכמה לתמונה': 'לא' });
  });
  names7b.forEach(function (n, i) {
    students.push({ 'מזהה תלמיד': String(2001 + i), 'שם': n, 'כיתה': 'ז2',
      'מייל תלמיד': 'student' + (2001 + i) + '@example.org',
      'מייל הורה 1': 'parent' + (2001 + i) + 'a@example.org', 'טלפון הורה 1': '050-100000' + i,
      'מייל הורה 2': '', 'טלפון הורה 2': '',
      'תאריך לידה': parseDate_('2013-1' + (i % 3) + '-0' + (i + 1)), 'הסכמה לתמונה': 'לא' });
  });
  appendObjects_(SHEETS.STUDENTS, students);

  appendObjects_(SHEETS.TEACHERS, [
    { 'שם': 'המורה שמריץ את הבדיקה', 'מייל': me, 'מקצועות': 'מתמטיקה, מדעים', 'מחנך כיתה': 'ז1', 'מנהל מערכת': 'כן' },
    { 'שם': 'רינה (מורה לדוגמה)', 'מייל': 'rina@example.org', 'מקצועות': 'אנגלית', 'מחנך כיתה': 'ז2', 'מנהל מערכת': 'לא' }
  ]);

  var bells = schoolBellRows_(); // מערכת הצלצולים האמיתית (Bells.gs)
  appendObjects_(SHEETS.BELLS, bells);

  // מערכת שעות: המורה הבודק מלמד בכל שעה, לסירוגין ז1 / ז2, כדי שדף הנוכחות תמיד יציג שיעור
  var tt = [];
  DAY_ORDER.slice(0, 5).forEach(function (day) {
    for (var p = 1; p <= 8; p++) {
      tt.push({ 'מייל מורה': me, 'יום': day, 'שעה': String(p),
        'כיתה': p % 2 ? 'ז1' : 'ז2', 'מקצוע': p % 2 ? 'מתמטיקה' : 'מדעים' });
    }
    tt.push({ 'מייל מורה': 'rina@example.org', 'יום': day, 'שעה': '1', 'כיתה': 'ז2', 'מקצוע': 'אנגלית' });
  });
  appendObjects_(SHEETS.TIMETABLE, tt);

  // תוכנית שנתית: שבועיים קדימה
  var topics = ['שברים פשוטים', 'צמצום והרחבה', 'חיבור שברים', 'חיסור שברים', 'כפל שברים',
    'מספרים מעורבים', 'בעיות מילוליות', 'חזרה למבחן', 'מבחן', 'משוב על המבחן'];
  var plan = [];
  for (var d = 0; d < 14; d++) {
    var date = new Date(); date.setDate(date.getDate() + d);
    var day = new Date(date.getFullYear(), date.getMonth(), date.getDate());
    plan.push({ 'מייל מורה': me, 'כיתה': 'ז1', 'מקצוע': 'מתמטיקה', 'תאריך': day, 'נושא השיעור': topics[d % topics.length] });
    plan.push({ 'מייל מורה': me, 'כיתה': 'ז2', 'מקצוע': 'מדעים', 'תאריך': day, 'נושא השיעור': 'מבנה התא – חלק ' + (d + 1) });
  }
  appendObjects_(SHEETS.PLAN, plan);

  // שני מבחנים באותו יום לז1 – כדי לראות את אזהרת העומס
  var inWeek = new Date(); inWeek.setDate(inWeek.getDate() + 7);
  var examDay = Utilities.formatDate(inWeek, TZ, 'yyyy-MM-dd');
  saveExamInternal_({ date: examDay, className: 'ז1', subject: 'מתמטיקה', topic: 'שברים',
    material: 'פרקים 1–3 בחוברת', reviewLink: '', teacherEmail: me });
  saveExamInternal_({ date: examDay, className: 'ז1', subject: 'אנגלית', topic: 'Present Simple',
    material: 'Unit 4', reviewLink: '', teacherEmail: 'rina@example.org' });
  var past = new Date(); past.setDate(past.getDate() - 10);
  var pastId = saveExamInternal_({ date: Utilities.formatDate(past, TZ, 'yyyy-MM-dd'), className: 'ז1',
    subject: 'מתמטיקה', topic: 'מספרים שלמים', material: '', reviewLink: '', teacherEmail: me });
  var grades = names7a.map(function (n, i) {
    return { 'מזהה מבחן': pastId, 'מזהה תלמיד': String(1001 + i), 'שם תלמיד': n,
      'ציון': [92, 78, 85, 64, 100][i], 'הערה': i === 3 ? 'כדאי לחזור על סימנים' : '' };
  });
  appendObjects_(SHEETS.GRADES, grades);
  recheckAllExams();
  toast_('נתוני הדוגמה נוספו.');
}

/** טריגרים: גיבוי יומי ב-02:00, שיוך סריקות כל שעה. */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['backupSpreadsheet', 'linkScannedExams'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('backupSpreadsheet').timeBased().everyDays(1).atHour(2).inTimezone(TZ).create();
  ScriptApp.newTrigger('linkScannedExams').timeBased().everyHours(1).create();
  toast_('הטריגרים הותקנו: גיבוי יומי ושיוך סריקות כל שעה.');
}

/** יוצר עותק מלא של הגיליון בתיקיית הגיבויים, ושומר רק את 30 הגיבויים האחרונים. */
function backupSpreadsheet() {
  var file = DriveApp.getFileById(ss_().getId());
  var folderId = settings_()['מזהה תיקיית גיבויים'];
  var folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
  var name = 'גיבוי – ' + ss_().getName() + ' – ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  file.makeCopy(name, folder);
  if (folderId) {
    var prefix = 'גיבוי – ' + ss_().getName();
    var files = [], it = folder.getFiles();
    while (it.hasNext()) { var f = it.next(); if (f.getName().indexOf(prefix) === 0) files.push(f); }
    files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
    files.slice(30).forEach(function (f) { f.setTrashed(true); });
  }
}
