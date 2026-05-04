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
 * - DRIVE_FOLDER_ID — (אופציונלי) תיקיית Drive לתמונות; אם יש טאב "תמונות" בגיליון — קודם משתמשים בקישורים שם.
 *
 * ללא SHEET_ID — הנתונים נמשכים ישירות מהיומן. עם SHEET_ID — גיליון "לוח" הוא מקור התצוגה (אין נפילה אוטומטית ליומן כשאין שורות).
 * מיזוג מהיומן (בערך כל 90 שנ׳): שורות חדשות; לפי eventId מתעדכנות רק start/end.
 *
 * תאריך: hebcal (מומלץ שדה hebrew אחרי הסרת ניקוד) | לועזי בעברית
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
      ensureSheetMergedForJerusalemToday_();
      rows = readScheduleRowsFromSheet_();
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
    slideshowUrls: getSlideshowUrlsFromSheet_(),
    slideshowFileIds: getDriveSlideshowFileIds_()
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

/** שם חודש עברי בהקשר תאריך — מוסיף ב׳ אם חסר (אייר → באייר, טבת → בטבת) */
function hebrewMonthWithBe_(monthPart) {
  var m = stripHebrewNiqqud_(String(monthPart || '').trim()).replace(/\s+/g, ' ').trim();
  if (!m) return m;
  if (m.charAt(0) === 'ב') return m;
  return 'ב' + m;
}

/** hebcal מחזיר לעיתים hm באנגלית (Iyyar) כשאין שם עברי בשדה אחר */
function englishHmToHebrewMonth_(hm) {
  var map = {
    Nisan: 'ניסן',
    Iyyar: 'אייר',
    Sivan: 'סיון',
    Tamuz: 'תמוז',
    Av: 'אב',
    Elul: 'אלול',
    Tishrei: 'תשרי',
    Cheshvan: 'חשון',
    Kislev: 'כסלו',
    Tevet: 'טבת',
    Shvat: 'שבט',
    Adar: 'אדר',
    'Adar I': 'אדר א׳',
    'Adar II': 'אדר ב׳'
  };
  var key = String(hm || '').trim();
  return map[key] || '';
}

/** גרשיים לפני אות אחרונה (חוץ מטו/טז) */
function addHebrewGershayim_(s) {
  s = String(s || '');
  if (s.length < 2) return s;
  if (s === 'טו' || s === 'טז') return s;
  return s.slice(0, -1) + '\u05F4' + s.slice(-1);
}

/** 1–99 ליום בחודש (כולל טו/טז) */
function hebrewLetters1to99_(n) {
  n = Math.floor(n);
  if (n <= 0) return '';
  if (n === 15) return 'טו';
  if (n === 16) return 'טז';
  var tens = Math.floor(n / 10);
  var ones = n % 10;
  var T = ['', 'י', 'כ', 'ל', 'מ', 'נ', 'ס', 'ע', 'פ', 'צ'];
  var O = ['', 'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח', 'ט'];
  var lo = '';
  if (tens > 0) lo += T[tens];
  if (ones > 0) lo += O[ones];
  return lo;
}

/** 1–999 (לשנה בלי אלפים) */
function hebrewLetters1to999_(n) {
  n = Math.floor(n);
  if (n <= 0) return '';
  var s = '';
  while (n >= 400) {
    s += 'ת';
    n -= 400;
  }
  while (n >= 300) {
    s += 'ש';
    n -= 300;
  }
  while (n >= 200) {
    s += 'ר';
    n -= 200;
  }
  while (n >= 100) {
    s += 'ק';
    n -= 100;
  }
  if (n === 0) return addHebrewGershayim_(s);
  s += hebrewLetters1to99_(n);
  return addHebrewGershayim_(s);
}

/** שנה עברית מלאה, למשל 5786 → ה׳תשפ״ו */
function hebrewYearLettersHy_(hy) {
  hy = Math.floor(hy);
  if (hy < 1000) return String(hy);
  var thousands = Math.floor(hy / 1000);
  var rem = hy % 1000;
  var pref = '';
  if (thousands === 5) pref = 'ה\u05F3';
  else if (thousands === 6) pref = 'ו\u05F3';
  else if (thousands === 7) pref = 'ז\u05F3';
  else if (thousands === 8) pref = 'ח\u05F3';
  else pref = hebrewLetters1to999_(thousands) + '\u05F3';
  return pref + hebrewLetters1to999_(rem);
}

/** יום 1–30 בגימטריה */
function hebrewDayLetters_(d) {
  d = Math.floor(d);
  if (d < 1 || d > 30) return String(d);
  return addHebrewGershayim_(hebrewLetters1to99_(d));
}

/**
 * שורת תאריך מ-hebcal: יום ושנה בגימטריה, חודש כפי שה־API מחזיר | לועזי בעברית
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
    if (j.hd != null && j.hy != null) {
      var hdN = parseInt(j.hd, 10);
      var hyN = parseInt(j.hy, 10);
      var monthPart = '';
      if (j.heDateParts && j.heDateParts.m) {
        monthPart = stripHebrewNiqqud_(String(j.heDateParts.m).trim());
      }
      if (!monthPart) monthPart = stripHebrewNiqqud_(String(j.hm || '').trim());
      if (monthPart && /^[A-Za-z]/.test(monthPart)) {
        var mappedM = englishHmToHebrewMonth_(monthPart);
        if (mappedM) monthPart = mappedM;
      }
      if (!isNaN(hdN) && !isNaN(hyN)) {
        monthPart = hebrewMonthWithBe_(monthPart);
        heb = hebrewDayLetters_(hdN) + ' ' + monthPart + ' ' + hebrewYearLettersHy_(hyN);
      }
    }
    if (!heb && j.heDateParts && j.heDateParts.d != null && j.heDateParts.m && j.heDateParts.y != null) {
      var monthPart2 = stripHebrewNiqqud_(String(j.heDateParts.m).trim());
      var dRaw = j.heDateParts.d;
      var yRaw = j.heDateParts.y;
      var dayPart = '';
      if (typeof dRaw === 'number' || (typeof dRaw === 'string' && /^\d+$/.test(String(dRaw).trim()))) {
        dayPart = hebrewDayLetters_(parseInt(dRaw, 10));
      } else {
        dayPart = stripHebrewNiqqud_(String(dRaw).trim());
      }
      var yearPart = '';
      if (typeof yRaw === 'number' || (typeof yRaw === 'string' && /^\d+$/.test(String(yRaw).trim()))) {
        yearPart = hebrewYearLettersHy_(parseInt(yRaw, 10));
      } else {
        yearPart = stripHebrewNiqqud_(String(yRaw).trim());
      }
      heb = dayPart + ' ' + hebrewMonthWithBe_(monthPart2) + ' ' + yearPart;
    }
    if (!heb && j.hebrew) {
      heb = stripHebrewNiqqud_(String(j.hebrew).trim()).replace(/\s+/g, ' ');
    }
    if (!heb) heb = '';
    var greg = gregorianDateHebrewLabel_(gy, gm, gd);
    return { line1: heb + ' | ' + greg, line2: '' };
  } catch (e) {
    return empty;
  }
}

function isLikelyImageFile_(file) {
  var mt = String(file.getMimeType() || '').toLowerCase();
  if (mt.indexOf('image/') === 0) return true;
  var n = String(file.getName() || '').toLowerCase();
  return /\.(jpe?g|png|gif|webp|bmp|svg|avif)/i.test(n);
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
 * קישורי תמונה מטאב "תמונות" (עמודה A, עד 16 שורות).
 * בקובץ Code.gs כדי שלא תופיע שגיאה אם בפרויקט Apps Script חסר קובץ SheetsSync.
 * @return {string[]}
 */
function getSlideshowUrlsFromSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id || !String(id).trim()) return [];
  try {
    var ss = SpreadsheetApp.openById(String(id).trim());
    var sh = ss.getSheetByName('תמונות');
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

/**
 * מזהי קבצי תמונה מתיקיית Drive (כולל תת־תיקיות עד עומק 2).
 * @return {string[]}
 */
function getDriveSlideshowFileIds_() {
  var fid = PropertiesService.getScriptProperties().getProperty('DRIVE_FOLDER_ID');
  if (!fid || !String(fid).trim()) return [];
  var MAX_FILES = 10;
  try {
    var folder = DriveApp.getFolderById(String(fid).trim());
    var files = [];
    collectImagesFromFolderRecursive_(folder, 0, 2, files);
    files.sort(function (a, b) {
      return String(a.getName()).localeCompare(String(b.getName()), 'he');
    });
    var out = [];
    for (var i = 0; i < files.length && out.length < MAX_FILES; i++) {
      out.push(files[i].getId());
    }
    return out;
  } catch (e) {
    return [];
  }
}

/**
 * נקרא מהדפדפן (google.script.run) — תמונה אחת בכל קריאה (מעקף מגבלות על תשובה גדולה).
 * עד ~1.5MB כ־data URL; מעל — thumbnail (דורש שיתוף ציבורי).
 * @param {string} fileId
 * @return {string}
 */
function getSlideshowImageDataUrlSingle(fileId) {
  var MAX_RAW_BYTES = 1500000;
  try {
    var file = DriveApp.getFileById(String(fileId));
    var blob = file.getBlob();
    var bytes = blob.getBytes();
    var len = bytes.length;
    var mt = String(blob.getContentType() || 'image/jpeg').toLowerCase();
    if (mt.indexOf('image/') !== 0) mt = 'image/jpeg';
    if (len <= MAX_RAW_BYTES) {
      return 'data:' + mt + ';base64,' + Utilities.base64Encode(bytes);
    }
    return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(file.getId()) + '&sz=w1920';
  } catch (e) {
    return '';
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
