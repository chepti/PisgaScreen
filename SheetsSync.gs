/**
 * סנכרון יומן → גיליון (יום אחד לכל פעם שמתחלף תאריך בירושלים)
 * מזהה עמודות לפי שורת כותרות. יוצר גיליון "לוח" אם חסר.
 */

var SHEET_TAB = 'לוח';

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
 * אם היום בירושלים אינו עוד מסומן — ממלא את הגיליון מאירועי היומן
 * @return {boolean} בוצע סנכרון
 */
function ensureSheetSyncedForJerusalemToday_() {
  var sh = getOrCreateScheduleSheet_();
  if (!sh) return false;
  var props = PropertiesService.getScriptProperties();
  var dayKey = todayKeyJerusalem_();
  if (props.getProperty('SHEET_LAST_DAY') === dayKey) {
    var fromCal = fetchTodayRowsFromCalendar_();
    if (readScheduleRowsFromSheet_().length === 0 && fromCal.length > 0) {
      props.deleteProperty('SHEET_LAST_DAY');
    } else {
      return false;
    }
  }

  var calId = getCalendarId_();
  var cal = CalendarApp.getCalendarById(calId);
  if (!cal) {
    props.setProperty('SHEET_LAST_DAY', dayKey);
    return true;
  }
  var start = parseDayKeyToStart_(dayKey);
  var end = new Date(start.getTime() + 24 * 60 * 60 * 1000);
  var events = cal.getEvents(start, end);
  var rows = [];
  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    var raw = String(ev.getTitle() || '').trim();
    if (shouldHideEventTitle_(raw)) continue;
    var parsed = parseCalendarEvent_(ev);
    rows.push([
      String(ev.getId()),
      dayKey,
      Utilities.formatDate(ev.getStartTime(), 'Asia/Jerusalem', 'HH:mm'),
      Utilities.formatDate(ev.getEndTime(), 'Asia/Jerusalem', 'HH:mm'),
      parsed.title,
      parsed.facilitator,
      parsed.room
    ]);
  }
  rows.sort(function (a, b) {
    var ta = parseSheetTime_(dayKey, a[2]);
    var tb = parseSheetTime_(dayKey, b[2]);
    if (!ta || !tb) return 0;
    return ta.getTime() - tb.getTime();
  });
  var last = sh.getLastRow();
  /* getRange(row, col, numRows, numCols) — השלישי הוא מספר שורות, לא שורה אחרונה */
  if (last > 1) sh.getRange(2, 1, last - 1, 7).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 7).setValues(rows);

  props.setProperty('SHEET_LAST_DAY', dayKey);
  return true;
}

/**
 * קריאת שורות להיום — ניתן לעריכה ידנית בגיליון (עד יום המחרת בחצות, הסנכרון מאוחר)
 * @return {ScheduleRow[]}
 */
function readScheduleRowsFromSheet_() {
  var sh = getOrCreateScheduleSheet_();
  if (!sh) return [];
  var dayKey = todayKeyJerusalem_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var data = sh.getRange(2, 1, last - 1, 7).getValues();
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
 * מאולץ סנכרון מחדש מהיומן (תפריט / טריגר) — משכתב את היום
 */
function forceResyncTodayFromCalendar() {
  PropertiesService.getScriptProperties().deleteProperty('SHEET_LAST_DAY');
  ensureSheetSyncedForJerusalemToday_();
}
