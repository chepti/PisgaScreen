/**
 * לוח פסגה — יישומון Web ל-Apps Script
 *
 * איפה מדביקים מזהים (לא בקוד — בפרויקט Apps Script):
 * 1. פתחו את הפרויקט ב-script.google.com
 * 2. שמאל למטה: ⚙️ "הגדרות הפרויקט" (Project settings)
 * 3. למטה בסעיף "Script Properties" — "הוספת מאפיין סקריפט" (Add script property)
 * 4. בשדה "Property" כותבים את השם המדויק, ב-"Value" מדביקים את המזהה
 *
 * מאפיינים אפשריים:
 * - CALENDAR_ID — מזהה יומן (ברירת מחדל בקוד: mazkirutpisga@jerschools.org.il אם לא הגדרתם)
 * - SHEET_ID — מזהה גיליון Google Sheets (מופיע בכתובת הדפדפן כשהגיליון פתוח:
 *   https://docs.google.com/spreadsheets/d/XXXXXXXX/edit → ה-XXXXXXXX הוא SHEET_ID)
 * - DRIVE_FOLDER_ID — מזהה תיקייה ב-Google Drive (בכתובת: .../folders/YYYYYYYY). תמונות לסליידשואו:
 *   עד 5 קבצים; עד ~550KB כ-data URL; גדולים — קישור uc; כולל תת־תיקיות (עומק 2). זיהוי MIME לפי שם אם Drive מחזיר octet-stream.
 *
 * ללא SHEET_ID — הנתונים נמשכים ישירות מהיומן. עם SHEET_ID — נוצרת שורת כותרות ב"לוח" אם חסרה,
 * סנכרון יומי מהיומן, ואם הגיליון ריק/שגוי או שגיאה — נפילה אוטומטית לתצוגה מהיומן.
 *
 * תאריך: hebcal — עברי באותיות (heDateParts) | לועזי בעברית (למשל י״ז אייר תשפ״ו | 4 במאי 2026)
 *
 * הסתרת אירועים: כותרת שמתחילה במקף (-, –, —, ־) לא תוצג
 */

var PROP_CALENDAR_ID = 'CALENDAR_ID';
var DEFAULT_CALENDAR_ID = 'mazkirutpisga@jerschools.org.il';

/** @typedef {{title:string,facilitator:string,room:string,start:number,end:number,startLabel:string,endLabel:string}} ScheduleRow */

function doGet() {
  var t = HtmlService.createTemplateFromFile('Index');
  t.initialPayload = jsonForHtmlScript_(getTodaySchedulePayload());
  return t.evaluate()
    .setTitle('לוח יומי — פסגה')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * JSON בטוח להטמעה בתוך תגית script
 * @param {Object} obj
 * @return {string}
 */
function jsonForHtmlScript_(obj) {
  return JSON.stringify(obj)
    .replace(/</g, '\\u003c')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

/**
 * @return {Object}
 */
function getTodaySchedulePayload() {
  var props = PropertiesService.getScriptProperties();
  var hasSheet = !!(props.getProperty('SHEET_ID') && String(props.getProperty('SHEET_ID')).trim());

  /** @type {ScheduleRow[]} */
  var rows = [];
  var ok = true;
  var errMsg = '';

  if (hasSheet) {
    try {
      ensureSheetSyncedForJerusalemToday_();
      rows = readScheduleRowsFromSheet_();
      if (rows.length === 0) {
        rows = fetchTodayRowsFromCalendar_();
      }
    } catch (e) {
      try {
        rows = fetchTodayRowsFromCalendar_();
        if (rows.length > 0) {
          ok = true;
          errMsg = '';
        } else {
          ok = false;
          errMsg = String(e && e.message ? e.message : e);
        }
      } catch (e2) {
        ok = false;
        errMsg = String(e && e.message ? e.message : e);
      }
    }
  } else {
    var cal = CalendarApp.getCalendarById(getCalendarId_());
    if (!cal) {
      ok = false;
      errMsg = 'יומן לא נמצא. בדקו את CALENDAR_ID.';
    } else {
      try {
        rows = fetchTodayRowsFromCalendar_();
      } catch (e2) {
        ok = false;
        errMsg = String(e2 && e2.message ? e2.message : e2);
      }
    }
  }

  var meta = {
    serverNow: Date.now(),
    hebrew: getHebrewDateLinesForJerusalemToday_(),
    slideshowUrls: getDrivePublicImageUrls_()
  };

  if (!ok) {
    return Object.assign({ ok: false, error: errMsg || 'שגיאה בטעינת נתונים', rows: [] }, meta);
  }
  return Object.assign({ ok: true, rows: rows }, meta);
}

/** @return {ScheduleRow[]} */
function fetchTodayRowsFromCalendar_() {
  var calId = getCalendarId_();
  var cal = CalendarApp.getCalendarById(calId);
  if (!cal) return [];
  var start = startOfTodayJerusalem_();
  var end = new Date(start.getTime() + 24 * 60 * 60 * 1000);
  var events = cal.getEvents(start, end);
  var rows = [];
  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    var raw = String(ev.getTitle() || '').trim();
    if (shouldHideEventTitle_(raw)) continue;
    var parsed = parseCalendarEvent_(ev);
    rows.push({
      title: parsed.title,
      facilitator: parsed.facilitator,
      room: parsed.room,
      start: ev.getStartTime().getTime(),
      end: ev.getEndTime().getTime(),
      startLabel: formatTimeLabel_(ev.getStartTime()),
      endLabel: formatTimeLabel_(ev.getEndTime())
    });
  }
  rows.sort(function (a, b) {
    return a.start - b.start;
  });
  return rows;
}

/**
 * אירוע להסתרה: כותרת שמתחילה במקף (ASCII או מקף עברי/en dash)
 * @param {string} raw
 * @return {boolean}
 */
function shouldHideEventTitle_(raw) {
  var s = String(raw || '').replace(/^\uFEFF/, '').trim();
  if (!s) return true;
  var c0 = s.charAt(0);
  return c0 === '-' || c0 === '\u2013' || c0 === '\u2014' || c0 === '\u05BE';
}

function getCalendarId_() {
  var p = PropertiesService.getScriptProperties().getProperty(PROP_CALENDAR_ID);
  if (p && String(p).trim()) return String(p).trim();
  return DEFAULT_CALENDAR_ID;
}

function startOfTodayJerusalem_() {
  var key = todayKeyJerusalem_();
  return parseDayKeyToStart_(key);
}

/** שעות בפורמט 24 שעות, אזור ירושלים */
function formatTimeLabel_(d) {
  return Utilities.formatDate(d, 'Asia/Jerusalem', 'HH:mm');
}

/**
 * תווית לועזית בעברית (יום חודש שנה)
 */
function gregorianDateHebrewLabel_(gy, gm, gd) {
  var months = [
    'ינואר',
    'פברואר',
    'מרץ',
    'אפריל',
    'מאי',
    'יוני',
    'יולי',
    'אוגוסט',
    'ספטמבר',
    'אוקטובר',
    'נובמבר',
    'דצמבר'
  ];
  return gd + ' ב' + months[gm - 1] + ' ' + gy;
}

/** מסיר ניקוד ממחרוזת עברית */
function stripHebrewNiqqud_(s) {
  return String(s || '').replace(/[\u0591-\u05C7]/g, '');
}

/**
 * שורת תאריך מ-hebcal: אותיות עבריות (heDateParts) | לועזי בעברית
 * @return {{line1:string,line2:string}}
 */
function getHebrewDateLinesForJerusalemToday_() {
  var empty = { line1: '', line2: '' };
  try {
    var tz = 'Asia/Jerusalem';
    var parts = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd').split('-');
    var gy = parseInt(parts[0], 10);
    var gm = parseInt(parts[1], 10);
    var gd = parseInt(parts[2], 10);
    var url =
      'https://www.hebcal.com/converter?cfg=json&gy=' +
      gy +
      '&gm=' +
      gm +
      '&gd=' +
      gd +
      '&g2h=1';
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) return empty;
    var j = JSON.parse(res.getContentText());
    var heb = '';
    if (j.heDateParts && j.heDateParts.d && j.heDateParts.m && j.heDateParts.y) {
      heb = String(j.heDateParts.d) + ' ' + String(j.heDateParts.m) + ' ' + String(j.heDateParts.y);
    } else {
      heb = stripHebrewNiqqud_(String(j.hebrew || '').trim());
    }
    var greg = gregorianDateHebrewLabel_(gy, gm, gd);
    return { line1: heb + ' | ' + greg, line2: '' };
  } catch (e) {
    return empty;
  }
}

function inferImageMimeFromName_(name) {
  var n = String(name || '').toLowerCase();
  if (n.endsWith('.png')) return 'image/png';
  if (n.endsWith('.jpg') || n.endsWith('.jpeg')) return 'image/jpeg';
  if (n.endsWith('.gif')) return 'image/gif';
  if (n.endsWith('.webp')) return 'image/webp';
  if (n.endsWith('.bmp')) return 'image/bmp';
  if (n.endsWith('.svg')) return 'image/svg+xml';
  return 'image/jpeg';
}

function guessImageMime_(blob, fileName) {
  var mt = String(blob.getContentType() || '').toLowerCase();
  if (mt.indexOf('image/') === 0) return mt;
  if (!mt || mt === 'application/octet-stream') return inferImageMimeFromName_(fileName);
  return mt;
}

function isLikelyImageFile_(file) {
  var mt = String(file.getMimeType() || '').toLowerCase();
  if (mt.indexOf('image/') === 0) return true;
  var n = String(file.getName() || '').toLowerCase();
  return /\.(png|jpe?g|gif|webp|bmp|svg|avif)$/i.test(n);
}

/**
 * @param {GoogleAppsScript.Drive.Folder} folder
 * @param {number} depth
 * @param {number} maxDepth
 * @param {GoogleAppsScript.Drive.File[]} out
 */
function collectImagesFromFolderRecursive_(folder, depth, maxDepth, out) {
  var it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (isLikelyImageFile_(f)) out.push(f);
  }
  if (depth >= maxDepth) return;
  var fit = folder.getFolders();
  while (fit.hasNext()) {
    collectImagesFromFolderRecursive_(fit.next(), depth + 1, maxDepth, out);
  }
}

/**
 * תמונות לסליידשואו מתיקיית Drive (כולל תת־תיקיות עד עומק 2).
 * קבצים עד ~800KB כ-data URL; גדולים יותר — uc?export=view (דורש תיקייה/קובץ פתוחים לצפייה).
 * @return {string[]}
 */
function getDrivePublicImageUrls_() {
  var fid = PropertiesService.getScriptProperties().getProperty('DRIVE_FOLDER_ID');
  if (!fid || !String(fid).trim()) return [];
  var MAX_FILES = 5;
  var MAX_BYTES = 550000;
  try {
    var folder = DriveApp.getFolderById(String(fid).trim());
    var files = [];
    collectImagesFromFolderRecursive_(folder, 0, 2, files);
    files.sort(function (a, b) {
      return String(a.getName()).localeCompare(String(b.getName()), 'he');
    });
    var out = [];
    for (var i = 0; i < files.length && out.length < MAX_FILES; i++) {
      var file = files[i];
      var blob = file.getBlob();
      var n = blob.getBytes().length;
      if (n === 0) continue;
      var mt = guessImageMime_(blob, file.getName());
      if (mt.indexOf('image/') !== 0) continue;
      if (n <= MAX_BYTES) {
        out.push('data:' + mt + ';base64,' + Utilities.base64Encode(blob.getBytes()));
      } else {
        var id = file.getId();
        out.push('https://drive.google.com/uc?export=view&id=' + id);
      }
    }
    return out;
  } catch (e) {
    return [];
  }
}

/**
 * @param {GoogleAppsScript.Calendar.CalendarEvent} ev
 * @return {{title:string,facilitator:string,room:string}}
 */
function parseCalendarEvent_(ev) {
  var rawTitle = String(ev.getTitle() || '').trim();
  var loc = String(ev.getLocation() || '').trim();
  var desc = String(ev.getDescription() || '').trim();

  if (rawTitle.indexOf('|') !== -1) {
    var parts = rawTitle.split('|').map(function (s) {
      return String(s || '').trim();
    });
    return {
      title: parts[0] || rawTitle,
      facilitator: parts[1] || '',
      room: parts[2] || loc || ''
    };
  }

  if (loc) {
    var fac = firstLine_(desc);
    return {
      title: stripNoiseFromTitle_(rawTitle),
      facilitator: fac,
      room: loc
    };
  }

  return parseLegacyTitle_(rawTitle);
}

function firstLine_(text) {
  if (!text) return '';
  var line = text.split(/\r?\n/)[0] || '';
  return String(line).trim();
}

function stripNoiseFromTitle_(t) {
  return String(t || '')
    .replace(/0?5\d[\d\-\s]{7,}/g, ' ')
    .replace(/\(\s*\d+\s*איש\s*\)/gi, ' ')
    .replace(/\d+\s*איש\b/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * @param {string} raw
 */
function parseLegacyTitle_(raw) {
  var t = String(raw || '').trim();
  if (!t) return { title: '', facilitator: '', room: '' };

  var room = '';
  var roomMatch = t.match(/חדר\s+([א-תA-Za-z]+(?:\s+או\s+[א-תA-Za-z]+)?)/);
  if (roomMatch) {
    room = 'חדר ' + roomMatch[1].trim();
    t = t.replace(roomMatch[0], ' ').trim();
  }

  t = t.replace(/0?5\d[\d\-\s]{7,}/g, ' ').trim();
  t = t.replace(/\(\s*\d+\s*איש\s*\)/gi, ' ');
  t = t.replace(/\d+\s*איש\b/gi, ' ');
  t = t.replace(/\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}\s*(am|pm)?/gi, ' ');
  t = t.replace(/\d{1,2}\s*-\s*\d{1,2}\s*(am|pm)?/gi, ' ');
  t = t.replace(/\s+/g, ' ').trim();

  var facilitator = '';
  var words = t.split(/\s+/).filter(Boolean);
  if (words.length >= 3) {
    var last = words[words.length - 1];
    var prev = words[words.length - 2];
    if (/^[א-ת]+$/.test(last) && /^[א-ת]+$/.test(prev)) {
      facilitator = prev + ' ' + last;
      words = words.slice(0, -2);
      t = words.join(' ').trim();
    }
  }

  return { title: t || raw, facilitator: facilitator, room: room };
}
