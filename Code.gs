/**
 * לוח פסגה — יישומון Web ל-Apps Script
 *
 * הגדרה:
 * 1. מזהה יומן (Calendar ID) לרוב הוא כתובת האימייל של היומן, למשל mazkirutpisga@jerschools.org.il
 *    (זה אותו ערך כמו ב־embed אחרי src= וב־ical אחרי .../ical/HERE/public/...). אפשר לעקוף ב-Script Properties: CALENDAR_ID
 * 2. פרסום כ-Web app: הפעלה כמשתמש שבבעלותו היומן, גישה "כל מי שיש לו הקישור"
 *
 * פורמט מומלץ לכתיבה מכאן ואילך (אחד מהבאים):
 * א) כותרת | שם מנחה | חדר   (למשל: מצטיינים | זילפה כהן | חדר ענבר)
 * ב) שדה "מיקום" = שם החדר, שורה ראשונה בתיאור = שם המנחה, כותרת = שם הפעילות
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
 * JSON בטוח להטמעה בתוך תגית script (מונע שבירה בגלל </script> בתוכן)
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
 * נקרא מהדפדפן לרענון תוכן (ללא רענון מלא של הדף)
 * @return {Object}
 */
function getTodaySchedulePayload() {
  var calId = getCalendarId_();
  var cal = CalendarApp.getCalendarById(calId);
  if (!cal) {
    return {
      ok: false,
      error: 'יומן לא נמצא. בדקו את CALENDAR_ID ב-Project Properties.',
      rows: [],
      serverNow: Date.now()
    };
  }
  var start = startOfTodayJerusalem_();
  var end = new Date(start.getTime() + 24 * 60 * 60 * 1000);
  var events = cal.getEvents(start, end);
  /** @type {ScheduleRow[]} */
  var rows = [];
  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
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
  return { ok: true, rows: rows, serverNow: Date.now() };
}

function getCalendarId_() {
  var p = PropertiesService.getScriptProperties().getProperty(PROP_CALENDAR_ID);
  if (p && String(p).trim()) return String(p).trim();
  return DEFAULT_CALENDAR_ID;
}

function startOfTodayJerusalem_() {
  var now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0, 0);
}

function formatTimeLabel_(d) {
  var h = d.getHours();
  var m = d.getMinutes();
  var ampm = h >= 12 ? 'PM' : 'AM';
  var h12 = h % 12;
  if (h12 === 0) h12 = 12;
  var mm = m < 10 ? '0' + m : String(m);
  return h12 + ':' + mm + ' ' + ampm;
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
 * ניסיון סביר לכותרות ישנות: חילוץ "חדר …", הסרת טלפון ושעות בסוף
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
