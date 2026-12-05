/**
 * שיוך מבחנים סרוקים לשורת הציון ושיתוף רק עם התלמיד והוריו.
 *
 * מוסכמת שמות: המורה מעלה לתיקיית הסריקות קובץ בשם
 *   <מזהה מבחן>_<מזהה תלמיד>   למשל: E-0012_1003.pdf
 * הסקריפט מוצא את שורת הציון, כותב בה קישור, ומשתף את הקובץ בצפייה
 * עם מייל התלמיד ומיילי ההורים בלבד. קבצים ששויכו מועברים לתת-תיקייה "שויכו".
 */
function linkScannedExams() {
  var folderId = settings_()['מזהה תיקיית מבחנים סרוקים'];
  if (!folderId) { toast_('לא הוגדרה תיקיית מבחנים סרוקים בלשונית ההגדרות'); return; }
  var folder = DriveApp.getFolderById(folderId);
  var doneIt = folder.getFoldersByName('שויכו');
  var done = doneIt.hasNext() ? doneIt.next() : folder.createFolder('שויכו');

  var grades = readTable_(SHEETS.GRADES);
  var students = {};
  readTable_(SHEETS.STUDENTS).forEach(function (s) { students[s['מזהה תלמיד']] = s; });

  var linked = 0, problems = [];
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    var m = /^([^_]+)_([^_.]+)/.exec(f.getName());
    if (!m) { problems.push(f.getName() + ': שם לא בפורמט מזהה-מבחן_מזהה-תלמיד'); continue; }
    var examId = m[1].trim(), studentId = m[2].trim();
    var row = grades.filter(function (g) {
      return g['מזהה מבחן'] === examId && g['מזהה תלמיד'] === studentId;
    })[0];
    var st = students[studentId];
    if (!row || !st) { problems.push(f.getName() + ': לא נמצאה שורת ציון מתאימה'); continue; }

    // הקובץ פרטי: מבטלים שיתוף בקישור ומשתפים רק אנשים מסוימים
    try { f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) { /* אולי כבר פרטי */ }
    [st['מייל תלמיד'], st['מייל הורה 1'], st['מייל הורה 2']].forEach(function (email) {
      if (!email) return;
      try { f.addViewer(email); } catch (e) { problems.push(f.getName() + ': לא ניתן לשתף עם ' + email); }
    });
    updateRow_(SHEETS.GRADES, row._row, { 'קישור למבחן סרוק': f.getUrl() });
    f.moveTo(done);
    linked++;
  }
  if (problems.length) Logger.log(problems.join('\n'));
  toast_('שויכו ' + linked + ' סריקות' + (problems.length ? '. בעיות: ' + problems.length + ' (ראו יומן הביצוע)' : ''));
}
