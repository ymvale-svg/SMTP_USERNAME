/**
 * ממשק ניהול מוקדים – גרסת Google Apps Script
 * קורא ומעדכן את הלשונית "עברית - ישראל" בגיליון "פרטי המוקדים".
 */
const SPREADSHEET_ID = '1ow4s7NqTe-eLxoFgXzft2oMfFyedZqNtaZojc5FrXaM';
const SHEET_NAME = 'עברית - ישראל';
const NUM_COLS = 21; // עמודות A עד U (ID ... Lng)

/**
 * קוד גישה (מומלץ): כשמוגדר, רק מי שמקליד אותו יכול לראות ולשנות נתונים.
 * מגדירים בעורך: הגדרות הפרויקט (גלגל השיניים) ← מאפייני סקריפט ←
 * מאפיין בשם ACCESS_CODE עם הקוד שתבחרו. בלי המאפיין – הדף פתוח לכל מי שיש לו את הקישור.
 */
function checkCode_(code) {
  const need = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
  if (need && String(code || '') !== need) throw new Error('ACCESS_DENIED');
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ניהול מוקדים')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('הלשונית "' + SHEET_NAME + '" לא נמצאה בגיליון');
  return sh;
}

/** כל הנתונים כטקסט, כפי שהם מוצגים בגיליון (כולל שורת הכותרות). */
function getData(code) {
  checkCode_(code);
  const sh = sheet_();
  const last = Math.max(sh.getLastRow(), 1);
  return sh.getRange(1, 1, last, NUM_COLS).getDisplayValues();
}

/** מונע מ-Sheets להפוך טלפון כמו 0541234567 למספר ולמחוק את האפס. */
function clean_(vals) {
  if (!Array.isArray(vals) || vals.length !== NUM_COLS) throw new Error('מבנה שורה לא תקין');
  return vals.map(function (v) {
    v = String(v == null ? '' : v).trim();
    if (/^0\d+$/.test(v) || /^[=+]/.test(v)) v = "'" + v;
    return v;
  });
}

/** הוספת מוקד חדש בסוף הטבלה. מחזיר את מספר השורה שנכתבה. */
function appendCenter(code, vals) {
  checkCode_(code);
  const row = clean_(vals);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, NUM_COLS).setValues([row]);
    SpreadsheetApp.flush();
    return { ok: true, row: r };
  } finally {
    lock.releaseLock();
  }
}

/**
 * עדכון מוקד קיים. לפני הכתיבה בודק שבשורה עדיין יש אותו ID, עיר ושם מוקד,
 * כדי לא לדרוס שורה אחרת אם השורות זזו בגיליון בינתיים.
 */
function updateCenter(code, rowNum, orig, vals) {
  checkCode_(code);
  const row = clean_(vals);
  rowNum = Number(rowNum);
  if (!(rowNum >= 2)) throw new Error('מספר שורה לא תקין');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    if (rowNum > sh.getLastRow()) return { ok: false };
    const cur = sh.getRange(rowNum, 1, 1, 5).getDisplayValues()[0].map(function (x) { return String(x).trim(); });
    if (cur[0] !== String(orig.id || '').trim() ||
        cur[3] !== String(orig.city || '').trim() ||
        cur[4] !== String(orig.name || '').trim()) {
      return { ok: false };
    }
    sh.getRange(rowNum, 1, 1, NUM_COLS).setValues([row]);
    SpreadsheetApp.flush();
    return { ok: true, row: rowNum };
  } finally {
    lock.releaseLock();
  }
}
