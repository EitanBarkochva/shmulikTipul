/* =================== מערכת הצלצולים של בית הספר =================== *
 * 12 שיעורים של 40 דקות. כל זמן בין שיעורים הוא הפסקה.
 * בפעם הראשונה שמישהו נכנס למערכת הצוות אחרי העדכון, הלשונית "צלצולים" נכתבת מחדש לפי הרשימה הזו
 * (פעם אחת בלבד, לפי SCHOOL_BELLS_VER_). אחר כך אפשר לערוך את הלשונית ידנית והיא לא תידרס.
 */
var SCHOOL_BELLS_VER_ = '2026-11-29';
var SCHOOL_BELLS_ = [
  ['1', '08:30', '09:10'], ['2', '09:10', '09:50'], ['3', '10:20', '11:00'], ['4', '11:00', '11:40'],
  ['5', '11:55', '12:35'], ['6', '12:35', '13:15'], ['7', '14:00', '14:40'], ['8', '14:40', '15:20'],
  ['9', '15:40', '16:20'], ['10', '16:20', '17:00'], ['11', '17:20', '18:00'], ['12', '18:00', '18:40']
];

/** שורות ללשונית: שיעורים, ושורת הפסקה בכל פער בין שיעור לשיעור. */
function schoolBellRows_() {
  var out = [];
  SCHOOL_BELLS_.forEach(function (b, i) {
    var prev = SCHOOL_BELLS_[i - 1];
    if (prev && prev[2] !== b[1]) out.push({ 'שעה': '', 'שעת התחלה': prev[2], 'שעת סיום': b[1], 'סוג': 'הפסקה' });
    out.push({ 'שעה': b[0], 'שעת התחלה': b[1], 'שעת סיום': b[2], 'סוג': 'שיעור' });
  });
  return out;
}

/** כותב את מערכת הצלצולים ללשונית פעם אחת בלבד (לפי SCHOOL_BELLS_VER בהגדרות הסקריפט). נקרא מ-api_init.
 * לשינוי עתידי של הצלצולים מהקוד: לעדכן את SCHOOL_BELLS_ ולשנות את SCHOOL_BELLS_VER_ לתאריך חדש. */
function ensureSchoolBells_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCHOOL_BELLS_VER') === SCHOOL_BELLS_VER_) return false;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (props.getProperty('SCHOOL_BELLS_VER') === SCHOOL_BELLS_VER_) return false;
    var sh = sheet_(SHEETS.BELLS);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), 1)).clearContent();
    appendObjects_(SHEETS.BELLS, schoolBellRows_());
    props.setProperty('SCHOOL_BELLS_VER', SCHOOL_BELLS_VER_);
    PERIOD_MIN_ = 0;
  } finally { lock.releaseLock(); }
  return true;
}
