/**
 * פונקציות עזר לקריאה וכתיבה של הלשוניות.
 */

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/** מחזיר לשונית לפי שם, או שגיאה ברורה אם היא חסרה. */
function sheet_(name) {
  if (SHEET_MEMO_[name]) return SHEET_MEMO_[name];
  var sh = ss_().getSheetByName(name);
  if (sh) SHEET_MEMO_[name] = sh;
  if (!sh) throw new Error('הלשונית "' + name + '" לא נמצאה. הריצו "הקמת הגיליון" מהתפריט.');
  return sh;
}

/** מנרמל ערך תא: תאריך -> yyyy-MM-dd, שעה -> HH:mm, אחרת מחרוזת חתוכה. */
function normCell_(value, display) {
  if (value instanceof Date) {
    if (value.getFullYear() < 1900) return String(display).trim(); // ערך של שעה בלבד
    return Utilities.formatDate(value, TZ, 'yyyy-MM-dd');
  }
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

/* ---------- מהירות: זיכרון לריצה אחת ----------
 * כל קריאה מהמסך היא ריצה נפרדת של הסקריפט. בתוך ריצה אחת אותה לשונית נקראת לפעמים כמה פעמים
 * (למשל לשונית המורים: פעם לבדיקת הרשאה ופעם לרשימת המורים). לכן שומרים כאן את מה שכבר נקרא:
 * הלשוניות (SHEET_MEMO_), התוכן (TABLE_MEMO_) והכותרות (HEADER_MEMO_).
 * כל כתיבה דרך appendObjects_ / updateRow_ / deleteRows_ קוראת ל-dataChanged_ ומוחקת את הזיכרון של אותה לשונית.
 * קוד שכותב לגיליון ישירות (sh.getRange(...).setValues) חייב לקרוא אחר כך ל-dataChanged_(שם הלשונית).
 * בין ריצות לא נשמר כלום, כך שהנתונים תמיד עדכניים. */
var SHEET_MEMO_ = {}, TABLE_MEMO_ = {}, HEADER_MEMO_ = {};

/** מוחק את הזיכרון של לשונית אחרי כתיבה אליה (בלי שם = הכל). */
function dataChanged_(name) {
  if (name) { delete TABLE_MEMO_[name]; delete HEADER_MEMO_[name]; }
  else { TABLE_MEMO_ = {}; HEADER_MEMO_ = {}; }
}

/**
 * קורא לשונית כמערך אובייקטים לפי שמות הכותרות.
 * לכל אובייקט נוסף השדה _row (מספר השורה בגיליון).
 * קריאה אחת לגיליון לכל הלשונית (getValues). getDisplayValues – שמכפיל את זמן הקריאה – נקרא רק אם יש
 * בלשונית תא של שעה בלבד (תאריך לפני 1900), כי רק שם צריך את הטקסט המוצג ("08:30").
 * התוצאה נשמרת לריצה הנוכחית; מקבלים עותק של המערך, ואסור לשנות את האובייקטים שבתוכו.
 */
function readTable_(name) {
  if (TABLE_MEMO_[name]) return TABLE_MEMO_[name].slice();
  var sh = sheet_(name);
  // getDataRange = קריאה אחת לשרת במקום שלוש (שורה אחרונה, עמודה אחרונה, טווח)
  var range = sh.getDataRange();
  var values = range.getValues();
  if (values.length < 2) { HEADER_MEMO_[name] = values[0] || []; TABLE_MEMO_[name] = []; return []; }
  var display = null;
  var headers = values[0].map(function (h) { return String(h).trim(); });
  HEADER_MEMO_[name] = values[0];
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var obj = { _row: r + 1 };
    var empty = true;
    for (var c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      var raw = values[r][c];
      if (raw instanceof Date && raw.getFullYear() < 1900 && !display) display = range.getDisplayValues();
      var v = normCell_(raw, display ? display[r][c] : '');
      if (v !== '') empty = false;
      obj[headers[c]] = v;
    }
    if (!empty) out.push(obj);
  }
  TABLE_MEMO_[name] = out;
  return out.slice();
}

/** שורת הכותרות של לשונית (נקראת מהגיליון פעם אחת לריצה). */
function headersOf_(name) {
  if (!HEADER_MEMO_[name]) {
    var sh = sheet_(name);
    HEADER_MEMO_[name] = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  }
  return HEADER_MEMO_[name];
}

/** מחזיר מפה: שם כותרת -> מספר עמודה (מ-1). */
function headerIndex_(name) {
  var map = {};
  headersOf_(name).forEach(function (h, i) { if (h) map[String(h).trim()] = i + 1; });
  return map;
}

/** בונה שורה לפי סדר העמודות בגיליון מתוך אובייקט {כותרת: ערך}. */
function rowFromObject_(name, obj) {
  return headersOf_(name).map(function (h) {
    var key = String(h).trim();
    return obj.hasOwnProperty(key) ? obj[key] : '';
  });
}

/** מוסיף שורות בסוף לשונית. כל אובייקט הוא {כותרת: ערך}; הסדר נקבע לפי הכותרות בגיליון, לא לפי האובייקט. */
function appendObjects_(name, objects) {
  if (!objects.length) return;
  var sh = sheet_(name);
  var rows = objects.map(function (o) { return rowFromObject_(name, o); });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  dataChanged_(name);
}

/**
 * מעדכן שדות בשורה קיימת.
 * שדה אחד או שניים – כתיבה לכל תא. יותר משניים – כתיבה אחת לכל הטווח שבין העמודה הראשונה לאחרונה:
 * קוראים את הטווח (ערכים ונוסחאות), משנים רק את השדות המבוקשים, תא עם נוסחה נשאר נוסחה, וכותבים פעם אחת.
 */
function updateRow_(name, rowNumber, fields) {
  var idx = headerIndex_(name);
  var sh = sheet_(name);
  var cols = Object.keys(fields).filter(function (k) { return idx[k]; });
  if (cols.length <= 2) {
    cols.forEach(function (k) { sh.getRange(rowNumber, idx[k]).setValue(fields[k]); });
  } else {
    var nums = cols.map(function (k) { return idx[k]; });
    var c1 = Math.min.apply(null, nums), c2 = Math.max.apply(null, nums);
    var range = sh.getRange(rowNumber, c1, 1, c2 - c1 + 1);
    var vals = range.getValues()[0], forms = range.getFormulas()[0];
    var row = vals.map(function (v, i) { return forms[i] ? forms[i] : v; });
    cols.forEach(function (k) { row[idx[k] - c1] = fields[k]; });
    range.setValues([row]);
  }
  dataChanged_(name);
}

/** כותב שורות שלמות במקומן: items = [{row: מספר שורה, values: [...]}].
 * שורות רצופות נכתבות בפעולה אחת (למשל עדכון נוכחות של כל הכיתה = קריאה אחת לגיליון במקום אחת לכל תלמיד). */
function writeRows_(name, items) {
  if (!items.length) return;
  var sh = sheet_(name);
  var list = items.slice().sort(function (a, b) { return a.row - b.row; });
  var width = list.reduce(function (m, it) { return Math.max(m, it.values.length); }, 0);
  var i = 0;
  while (i < list.length) {
    var block = [list[i]];
    while (i + 1 < list.length && list[i + 1].row === block[block.length - 1].row + 1) { i++; block.push(list[i]); }
    sh.getRange(block[0].row, 1, block.length, width).setValues(block.map(function (it) {
      var v = it.values.slice(); while (v.length < width) v.push(''); return v;
    }));
    i++;
  }
  dataChanged_(name);
}

/** מעדכן כמה שדות בכמה שורות: items = [{row, fields: {כותרת: ערך}}].
 * שורות רצופות: קוראים את הבלוק פעם אחת, משנים בזיכרון וכותבים פעם אחת. נוסחאות קיימות נשמרות. */
function updateRows_(name, items) {
  if (!items.length) return;
  if (items.length === 1) { updateRow_(name, items[0].row, items[0].fields); return; }
  var idx = headerIndex_(name), sh = sheet_(name);
  var nums = [];
  items.forEach(function (it) { Object.keys(it.fields).forEach(function (k) { if (idx[k]) nums.push(idx[k]); }); });
  if (!nums.length) return;
  var c1 = Math.min.apply(null, nums), c2 = Math.max.apply(null, nums);
  var list = items.slice().sort(function (a, b) { return a.row - b.row; });
  var i = 0;
  while (i < list.length) {
    var block = [list[i]];
    while (i + 1 < list.length && list[i + 1].row === block[block.length - 1].row + 1) { i++; block.push(list[i]); }
    var range = sh.getRange(block[0].row, c1, block.length, c2 - c1 + 1);
    var vals = range.getValues(), forms = range.getFormulas();
    var out = vals.map(function (row, r) { return row.map(function (v, c) { return forms[r][c] ? forms[r][c] : v; }); });
    block.forEach(function (it, r) {
      Object.keys(it.fields).forEach(function (k) { if (idx[k]) out[r][idx[k] - c1] = it.fields[k]; });
    });
    range.setValues(out);
    i++;
  }
  dataChanged_(name);
}

/** מוחק שורות. שורות רצופות נמחקות בפעולה אחת; מהגבוה לנמוך כדי לא לשבש את המספור. */
function deleteRows_(name, rowNumbers) {
  var sh = sheet_(name);
  var rows = rowNumbers.slice().sort(function (a, b) { return b - a; });
  var i = 0;
  while (i < rows.length) {
    var end = rows[i], start = end;
    while (i + 1 < rows.length && rows[i + 1] === start - 1) { i++; start = rows[i]; }
    if (start === end) sh.deleteRow(start); else sh.deleteRows(start, end - start + 1);
    i++;
  }
  dataChanged_(name);
}

/** תאריך yyyy-MM-dd -> אובייקט Date בחצות (לפי אזור הזמן של הסקריפט). */
function parseDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  if (!m) throw new Error('תאריך לא תקין: ' + s);
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

/** התאריך של היום באזור הזמן של בית הספר, בפורמט yyyy-MM-dd (כך נשמרים ומושווים כל התאריכים). */
function todayStr_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

/** מנרמל מייל או טקסט להשוואה: בלי רווחים ובאותיות קטנות. */
function lower_(s) { return String(s || '').trim().toLowerCase(); }

/** קורא את לשונית ההגדרות כמפה. */
function settings_() {
  var map = {};
  readTable_(SHEETS.SETTINGS).forEach(function (r) { map[r['מפתח']] = r['ערך']; });
  return map;
}

/** מעדכן ערך קיים בלשונית ההגדרות לפי המפתח. */
function setSetting_(key, value) {
  var rows = readTable_(SHEETS.SETTINGS);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i]['מפתח'] === key) { updateRow_(SHEETS.SETTINGS, rows[i]._row, { 'ערך': value }); return; }
  }
  appendObjects_(SHEETS.SETTINGS, [{ 'מפתח': key, 'ערך': value, 'הסבר': '' }]);
}

/** קורא הגדרה מספרית; אם היא ריקה או לא מספר, מחזיר את ברירת המחדל. */
function settingNumber_(key, fallback) {
  var v = settings_()[key];
  var n = Number(v);
  return (v === undefined || v === '' || isNaN(n)) ? fallback : n;
}

/** "08:15" -> 495 דקות מחצות */
function toMinutes_(hhmm) {
  var m = /^(\d{1,2}):(\d{2})/.exec(String(hhmm));
  return m ? Number(m[1]) * 60 + Number(m[2]) : NaN;
}

/** מוציא מזהה קובץ דרייב מתוך קישור. */
function driveIdFromUrl_(url) {
  var m = /[-\w]{25,}/.exec(String(url || ''));
  return m ? m[0] : '';
}
