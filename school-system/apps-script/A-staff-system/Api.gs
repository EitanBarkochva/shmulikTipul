/**
 * שער API למערכת הצוות – מאפשר לעבוד עם חשבון Gmail רגיל (בלי דומיין).
 *
 * בחשבון Gmail רגיל, גוגל לא מוסר לסקריפט שרץ "בשם הבעלים" את המייל של מי שנכנס.
 * לכן דף הצוות מוגש מפרויקט C (שרץ בשם המורה), והוא שולח לכאן אסימון זהות חתום של גוגל.
 * כאן מאמתים את האסימון, ורק אז מריצים את פונקציית ה-api_ בשם המייל המאומת.
 *
 * פריסה: Web app · Execute as: Me · Who has access: Anyone
 * Script properties: GATEWAY_AUD – אותו ערך כמו בפרויקט B.
 */

var VERIFIED_EMAIL_ = '';

/** קורא הגדרה: קודם מ-Script properties, ואחר כך מהקובץ InstallConfig שנוצר בהתקנה האוטומטית. */
function cfg_(k) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  if (v) return v;
  return (typeof INSTALL_CONFIG !== 'undefined' && INSTALL_CONFIG[k]) || '';
}


var ALLOWED_API_ = ['api_init', 'api_getLesson', 'api_getPhotos', 'api_saveAttendance',
  'api_listExams', 'api_checkExam', 'api_saveExam', 'api_deleteExam',
  'api_gradeSheet', 'api_saveGrades', 'api_listPlan', 'api_addPlan', 'api_deletePlan',
  'api_listReleases', 'api_dashboard',
  'api_subInit', 'api_subLessons', 'api_subCreate', 'api_subAccept', 'api_subDecide', 'api_subCancel', 'api_subReport',
  'api_indivInit', 'api_indivStudents', 'api_indivSave', 'api_indivDelete', 'api_indivReport',
  'api_absInit', 'api_absSave', 'api_absDelete', 'api_absHandle',
  'api_trInit', 'api_trSave', 'api_trDelete'];

/** נקודת הכניסה של פרויקט C: מאמת את אסימון הזהות, בודק שהפונקציה ברשימת ALLOWED_API_, ומריץ אותה בשם המשתמש המאומת.
 * פונקציה חדשה למסך הצוות חייבת להתווסף ל-ALLOWED_API_, אחרת תתקבל השגיאה "פעולה לא מוכרת". */
function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents);
    VERIFIED_EMAIL_ = verifyIdToken_(body.idToken);
    if (ALLOWED_API_.indexOf(body.fn) < 0) throw new Error('פעולה לא מוכרת');
    var fn = globalThis[body.fn];
    out = { result: fn.apply(null, Array.isArray(body.args) ? body.args : []) };
  } catch (err) {
    out = { error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** מאמת אסימון זהות של גוגל ומחזיר מייל מאומת (אימות שהצליח נשמר במטמון 5 דקות). */
function verifyIdToken_(token) {
  var allowed = cfg_('GATEWAY_AUD')
    .split(',').map(function (s) { return s.trim(); }).filter(String);
  if (!allowed.length) throw new Error('השער לא הוגדר (GATEWAY_AUD חסר)');
  if (!token) throw new Error('חסר אסימון זהות');
  var cache = CacheService.getScriptCache();
  var key = 'tok:' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  var hit = cache.get(key);
  if (hit) return hit;
  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('אסימון זהות לא תקין');
  var info = JSON.parse(res.getContentText());
  if (allowed.indexOf(info.aud) < 0) throw new Error('אסימון ממקור לא מורשה');
  if (['https://accounts.google.com', 'accounts.google.com'].indexOf(info.iss) < 0) throw new Error('מנפיק לא מוכר');
  var secondsLeft = Number(info.exp) - Date.now() / 1000;
  if (secondsLeft <= 0) throw new Error('פג תוקף ההתחברות, רעננו את הדף');
  if (String(info.email_verified) !== 'true' || !info.email) throw new Error('המייל אינו מאומת');
  var email = lower_(info.email);
  cache.put(key, email, Math.max(1, Math.min(300, Math.floor(secondsLeft))));
  return email;
}
