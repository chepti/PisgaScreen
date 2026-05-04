/**
 * גיליון "לוח" ↔ יומן
 * מיזוג: אירועים חדשים נוספים; לשורות קיימות (לפי eventId) מתעדכנות רק start/end מהיומן.
 * כותרת/מנחה/חדר מהגיליון לא נדרסים. אין מחיקה אוטומטית של שורות.
 *
 * טאב "תמונות" (אופציונלי): עמודה A — קישורי https לתמונות לסליידשואו (שורה לכל קישור).
 */

var SHEET_TAB = 'לוח';
var SHEET_IMAGES_TAB = 'תמונות';

var SHEET_MERGE_INTERVAL_MS = 90 * 1000;

/** שורה 1 חייבת להיות כותרות — אם חסר/שגוי, נכתבות כותרות סטנדרטיות */
function ensureScheduleHeaders_(sh) {
  var top = sh.getRange(1, 1, 1, 7).getValues()[0];
  var first = String(top[0] || '')
    .trim()
    .toLowerCase();
  if (first !== 'eventid') {
    sh.getRange(1, 1, 1, 7).setValues([['eventId', 'date', 'start', 'end', 'title', 'facilitator', 'room']]);
    sh.setFrozenRows(1);
  }
}

/** תא תאריך בגיליון → yyyy-MM-dd בירושלים */
function cellToDayKey_(cell) {
  if (cell instanceof Date) {
    return Utilities.formatDate(cell, 'Asia/Jerusalem', 'yyyy-MM-dd');
  }
  return String(cell || '').trim();
}

/** תא שעה בגיליון → מחרוזת HH:mm בירושלים (ל-parseSheetTime_) */
function cellToHHmm_(cell) {
  if (cell instanceof Date) {
    return Utilities.formatDate(cell, 'Asia/Jerusalem', 'HH:mm');
  }
  var s = String(cell || '').trim();
  var m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) {
    var hh = parseInt(m[1], 10);
    var mm = m[2];
    return (hh < 10 ? '0' : '') + hh + ':' + mm;
  }
  return s;
}

/** @return {GoogleAppsScript.Spreadsheet.Sheet|null} */
function getOrCreateScheduleSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id || !String(id).trim()) return null;
  var ss = SpreadsheetApp.openById(String(id).trim());
  var sh = ss.getSheetByName(SHEET_TAB);
  if (sh) {
    ensureScheduleHeaders_(sh);
    return sh;
  }
  sh = ss.insertSheet(SHEET_TAB);
  sh.appendRow(['eventId', 'date', 'start', 'end', 'title', 'facilitator', 'room']);
  sh.setFrozenRows(1);
  return sh;
}

function todayKeyJerusalem_() {
  return Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
}

function parseDayKeyToStart_(dayKey) {
  var p = String(dayKey).split('-');
  var y = parseInt(p[0], 10);
  var m = parseInt(p[1], 10) - 1;
  var d = parseInt(p[2], 10);
  return new Date(y, m, d, 0, 0, 0, 0);
}

/**
 * מיזוג אירועי היום מהיומן לגיליון (מוגבל בזמן בין ריצות).
 * @return {boolean} בוצע מיזוג (לא דילוג בגלל throttle)
 */
function ensureSheetMergedForJerusalemToday_() {
  var sh = getOrCreateScheduleSheet_();
  if (!sh) return false;
  var props = PropertiesService.getScriptProperties();
  var now = Date.now();
  var last = parseInt(props.getProperty('SHEET_LAST_MERGE_MS') || '0', 10);
  if (now - last < SHEET_MERGE_INTERVAL_MS) return false;

  var dayKey = todayKeyJerusalem_();
  var calId = getCalendarId_();
  var cal = CalendarApp.getCalendarById(calId);
  if (!cal) {
    props.setProperty('SHEET_LAST_MERGE_MS', String(now));
    return false;
  }

  var start = parseDayKeyToStart_(dayKey);
  var end = new Date(start.getTime() + 24 * 60 * 60 * 1000);
  var events = cal.getEvents(start, end);

  var lastRow = sh.getLastRow();
  /** @type {Object<string, number>} eventId → מספר שורה בגיליון */
  var rowByEventId = {};
  if (lastRow >= 2) {
    var data = sh.getRange(2, 1, lastRow, 7).getValues();
    for (var r = 0; r < data.length; r++) {
      var row = data[r];
      var eid = String(row[0] || '').trim();
      if (!eid || cellToDayKey_(row[1]) !== dayKey) continue;
      rowByEventId[eid] = r + 2;
    }
  }

  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    var raw = String(ev.getTitle() || '').trim();
    if (shouldHideEventTitle_(raw)) continue;
    var id = String(ev.getId());
    var parsed = parseCalendarEvent_(ev);
    var sHH = Utilities.formatDate(ev.getStartTime(), 'Asia/Jerusalem', 'HH:mm');
    var eHH = Utilities.formatDate(ev.getEndTime(), 'Asia/Jerusalem', 'HH:mm');
    if (rowByEventId[id]) {
      var si = rowByEventId[id];
      sh.getRange(si, 3, si, 4).setValues([[sHH, eHH]]);
    } else {
      sh.appendRow([id, dayKey, sHH, eHH, parsed.title, parsed.facilitator, parsed.room]);
    }
  }

  props.setProperty('SHEET_LAST_MERGE_MS', String(now));
  return true;
}

/**
 * קריאת שורות להיום מהגיליון "לוח"
 * @return {ScheduleRow[]}
 */
function readScheduleRowsFromSheet_() {
  var sh = getOrCreateScheduleSheet_();
  if (!sh) return [];
  var dayKey = todayKeyJerusalem_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var data = sh.getRange(2, 1, last, 7).getValues();
  var rows = [];
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (cellToDayKey_(row[1]) !== dayKey) continue;
    var rawTitle = String(row[4] || '').trim();
    if (shouldHideEventTitle_(rawTitle)) continue;
    var startT = parseSheetTime_(dayKey, cellToHHmm_(row[2]));
    var endT = parseSheetTime_(dayKey, cellToHHmm_(row[3]));
    if (!startT || !endT) continue;
    rows.push({
      title: String(row[4] || ''),
      facilitator: String(row[5] || ''),
      room: String(row[6] || ''),
      start: startT.getTime(),
      end: endT.getTime(),
      startLabel: formatTimeLabel_(startT),
      endLabel: formatTimeLabel_(endT)
    });
  }
  rows.sort(function (a, b) {
    return a.start - b.start;
  });
  return rows;
}

/**
 * קישורי תמונה מטאב "תמונות" (עמודה A, עד 16 שורות).
 * @return {string[]}
 */
function getSlideshowUrlsFromSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id || !String(id).trim()) return [];
  try {
    var ss = SpreadsheetApp.openById(String(id).trim());
    var sh = ss.getSheetByName(SHEET_IMAGES_TAB);
    if (!sh) return [];
    var last = sh.getLastRow();
    if (last < 1) return [];
    var n = Math.min(last, 20);
    var vals = sh.getRange(1, 1, n, 1).getValues();
    var out = [];
    for (var i = 0; i < vals.length; i++) {
      var u = String(vals[i][0] || '').trim();
      if (!u || u.indexOf('http') !== 0) continue;
      if (!/^https?:\/\//i.test(u)) continue;
      out.push(u);
      if (out.length >= 16) break;
    }
    return out;
  } catch (e) {
    return [];
  }
}

function parseSheetTime_(dayKey, hm) {
  var t = String(hm || '').trim();
  if (!/^\d{1,2}:\d{2}$/.test(t)) return null;
  try {
    return Utilities.parseDate(String(dayKey) + ' ' + t, 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm');
  } catch (e) {
    return null;
  }
}

/**
 * מאולץ מיזוג מהיומן (מתעלם ממגבלת ה־90 שנ׳)
 */
function forceResyncTodayFromCalendar() {
  PropertiesService.getScriptProperties().deleteProperty('SHEET_LAST_MERGE_MS');
  ensureSheetMergedForJerusalemToday_();
}
