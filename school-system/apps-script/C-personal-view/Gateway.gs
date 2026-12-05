/**
 * פרויקט C – "כניסה עם חשבון גוגל": האזור האישי לתלמידים ולהורים, ומערכת הצוות למורים.
 *
 * הסקריפט רץ בשם המשתמש שנכנס (ולא בשם בית הספר), ולכן אין לו שום גישה לגיליון.
 * כל מה שהוא עושה: מקבל מגוגל אסימון זהות חתום של המשתמש, ושולח אותו לשער הנתונים (פרויקט B).
 * השער מאמת את האסימון ומחזיר נתונים רק על הילדים שהמייל רשום לידם.
 * כך ההורים והתלמידים מזוהים לפי חשבון הגוגל שלהם, בלי סיסמה נוספת, והגיליון לא משותף עם אף אחד.
 *
 * פריסה: Web app · Execute as: User accessing the web app · Who has access: Anyone with a Google account
 * הגדרות (Script properties):
 *   BACKEND_URL       – כתובת ה-Web app של פרויקט B (מסתיימת ב-/exec)
 *   STAFF_BACKEND_URL – כתובת ה-Web app של פרויקט A (מערכת הצוות)
 * כתובות:  <כתובת C>            = האזור האישי לתלמידים ולהורים
 *          <כתובת C>?app=staff  = מערכת הצוות למורים
 */

/** קורא הגדרה: קודם מ-Script properties, ואחר כך מהקובץ InstallConfig שנוצר בהתקנה האוטומטית. */
function cfg_(k) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  if (v) return v;
  return (typeof INSTALL_CONFIG !== 'undefined' && INSTALL_CONFIG[k]) || '';
}

/** מציג את האזור האישי, או את מערכת הצוות כשבכתובת יש ?app=staff. */
function doGet(e) {
  var staff = e && e.parameter && e.parameter.app === 'staff';
  return HtmlService.createHtmlOutputFromFile(staff ? 'Staff' : 'Personal')
    .setTitle(staff ? 'מערכת צוות' : 'האזור האישי')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** שולח בקשה עם אסימון הזהות של המשתמש לאחד השרתים (B או A) ומחזיר את התשובה. */
function postWithIdentity_(propName, body) {
  var url = cfg_(propName);
  if (!url) throw new Error('המערכת עדיין לא הוגדרה (' + propName + ' חסר)');
  var token = ScriptApp.getIdentityToken();
  if (!token) throw new Error('לא התקבל אסימון זהות. ודאו שאישרתם את ההרשאות.');
  body.idToken = token;
  var res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
    followRedirects: true
  });
  var data;
  try { data = JSON.parse(res.getContentText()); } catch (e) { throw new Error('שגיאה בחיבור לשרת (' + res.getResponseCode() + ')'); }
  if (data.error) throw new Error(data.error);
  return data;
}

/** האזור האישי: studentId ריק = הילד הראשון ברשימה. */
function getMyData(studentId) {
  return postWithIdentity_('BACKEND_URL', { studentId: String(studentId || '') });
}

/** שיחרורון: שולח בקשת שחרור מוקדם של הורה לשער הנתונים. */
function submitRelease(form) {
  form = form || {};
  return postWithIdentity_('BACKEND_URL', {
    action: 'release', studentId: String(form.studentId || ''), parentName: String(form.parentName || ''),
    date: String(form.date || ''), reason: String(form.reason || '')
  });
}

/** דיווח היעדרות של תלמיד מההורה. */
function submitAbsence(form) {
  form = form || {};
  return postWithIdentity_('BACKEND_URL', {
    action: 'absence', studentId: String(form.studentId || ''), parentName: String(form.parentName || ''),
    from: String(form.from || ''), to: String(form.to || ''), reason: String(form.reason || ''), note: String(form.note || '')
  });
}

/** כתובת האתר הזה, לבניית קישורים (למשל קישור למילוי מקום). */
function getAppUrl() {
  return ScriptApp.getService().getUrl();
}

/** מערכת הצוות: מעביר קריאה לפרויקט A (STAFF_BACKEND_URL). */
function callStaffApi(fn, args) {
  return postWithIdentity_('STAFF_BACKEND_URL', { fn: String(fn), args: args || [] }).result;
}

/**
 * להרצה חד-פעמית מהעורך בזמן ההתקנה:
 * מדפיס ביומן את ערך ה-aud של הפרויקט, שאותו מעתיקים להגדרה GATEWAY_AUD בפרויקטים A ו-B.
 */
function showGatewayAud() {
  var token = ScriptApp.getIdentityToken();
  var payload = JSON.parse(Utilities.newBlob(
    Utilities.base64DecodeWebSafe(token.split('.')[1] + '==='.slice((token.split('.')[1].length + 3) % 4))
  ).getDataAsString());
  console.log('GATEWAY_AUD = ' + payload.aud);
  console.log('מייל מזוהה: ' + payload.email);
}
