/**
 * מערכת הרשמה – סיום מסכת ערכין (Google Apps Script)
 *
 * מקור האמת: ארבע לשוניות בגיליון "פרטי המוקדים" (נוצרות בהרצה של setup):
 *   סיום ערכין - מוקדים      – מוקד, רכז, טלפון, קוד לקישור האישי, פעיל
 *   סיום ערכין - נרשמים      – הרשמה אחת בכל שורה (אפשר כמה משתתפים בהרשמה)
 *   סיום ערכין - אסמכתאות    – אסמכתאות שהרכזים העלו, וההחלטה של המנהל
 *   סיום ערכין - הגדרות      – פרטי האירוע, מחיר, מגבלת מקומות, מנהלים
 *
 * ארבעה דפים בקישור אחד:
 *   <כתובת>              – דף ההרשמה (מפיצים לכולם)
 *   <כתובת>?c=<קוד>      – דף רכז מוקד (קישור אישי לכל רכז)
 *   <כתובת>?admin=1      – פאנל ניהול (קוד ADMIN_CODE)
 *   <כתובת>?door=1       – רישום בכניסה לאירוע (קוד DOOR_CODE)
 */
const SPREADSHEET_ID = '1ow4s7NqTe-eLxoFgXzft2oMfFyedZqNtaZojc5FrXaM';
const TZ = 'Asia/Jerusalem';
const MAX_GROUP = 20;          // מספר משתתפים מרבי בהרשמה אחת
const MAX_FILE_BYTES = 5 * 1024 * 1024;

const TABS = {
  centers: 'סיום ערכין - מוקדים',
  regs: 'סיום ערכין - נרשמים',
  proofs: 'סיום ערכין - אסמכתאות',
  settings: 'סיום ערכין - הגדרות'
};
const HEAD = {
  centers: ['מוקד', 'רכז', 'טלפון רכז', 'קוד לקישור', 'פעיל'],
  regs: ['מזהה', 'נרשם בתאריך', 'שם', 'טלפון', 'מוקד', 'משתתפים', 'שמות המשתתפים', 'סטטוס', 'אסמכתה', 'עודכן בתאריך', 'הערות', 'הגיעו', 'שעת הגעה'],
  proofs: ['מזהה', 'הועלה בתאריך', 'מוקד', 'הועבר אל', 'סכום', 'משתתפים', 'הרשמות', 'קובץ', 'סטטוס', 'טופל ע"י', 'טופל בתאריך', 'הערה'],
  settings: ['הגדרה', 'ערך']
};
const ST = { WAIT: 'ממתין לתשלום', PAID: 'שולם לרכז', PEND: 'ממתין לאישור', FINAL: 'סופי', CANCEL: 'בוטל' };
const ALL_ST = [ST.WAIT, ST.PAID, ST.PEND, ST.FINAL, ST.CANCEL];
const PST = { PEND: 'ממתין לאישור', OK: 'אושר', NO: 'נדחה' };

const DEFAULT_SETTINGS = [
  ['שם האירוע', 'סיום מסכת ערכין'],
  ['תאריך עברי', 'יום ראשון, י\' בטבת תשפ"ז'],
  ['תאריך', '20/12/2026'],
  ['שעה', '20:45'],
  ['אולם', 'אולם אירועים בית חלקיה'],
  ['כתובת', 'רחוב התאנה 4, בית חלקיה'],
  ['מגבלת מקומות', '300'],
  ['מחיר למשתתף', '40'],
  ['ההרשמה פתוחה', 'כן'],
  ['ההרשמה נסגרת', ''],
  ['מנהלים', 'וייל ישראל 054-8468706; גרשון חוקת 055-2763688; דודי לוז 054-8427907']
];

// [מוקד, רכז, טלפון, פעיל]
const SEED_CENTERS = [
  ['בית חלקיה', 'דודי לוז', '054-8427907', true],
  ['אשדוד', 'יענקי וידר', '054-5823954', true],
  ['נתיבות', 'מוישי אזריאל', '052-7500620', true],
  ['באר שבע', 'עמיחי זאנה', '054-6175370', true],
  ['פ"ת עיר גנים', 'צבי מאיר מרקסון', '054-3999671', true],
  ['פ"ת הדר גנים', 'אבי יוספוב', '054-9481989', true],
  ['מודיעין עילית גרין פארק', 'יעקב דויטש', '052-7011232', true],
  ['מודיעין עילית קרית ספר', 'בנימין בירון', '054-8487850', true],
  ['בני ברק הכשרת היישוב', 'משה כהן', '052-2492701', true],
  ['בני ברק ברדיטשוב', 'אביחי שניידר', '052-7609454', true],
  ['בני ברק קרית הרצוג', 'משה כהן (ברוך גולדשמיט)', '052-2492701', true],
  ['גבעתיים', 'איתמר יוסף', '053-3105733', true],
  ['חולון', 'אביב יונה', '050-7766468', true],
  ['רמה ד\'', 'קובי שק', '052-6987186', false],
  ['נתניה', 'יוסף עמר', '053-3110859', false]
];

/* ================= דפים ================= */

function doGet(e) {
  const p = (e && e.parameter) || {};
  let page = 'Register', title = 'הרשמה לסיום מסכת ערכין';
  if (p.c) { page = 'Coordinator'; title = 'רכז מוקד – סיום מסכת ערכין'; }
  else if (p.admin !== undefined) { page = 'Admin'; title = 'ניהול – סיום מסכת ערכין'; }
  else if (p.door !== undefined) { page = 'Door'; title = 'כניסה – סיום מסכת ערכין'; }
  return HtmlService.createTemplateFromFile(page).evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ================= הקמה ================= */

/** להריץ פעם אחת מהעורך. בטוח להריץ שוב: לא מוחק ולא דורס נתונים. */
function setup() {
  const ss = ss_();
  Object.keys(TABS).forEach(function (k) {
    let sh = ss.getSheetByName(TABS[k]);
    if (!sh) sh = ss.insertSheet(TABS[k]);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[k].length).setNumberFormat('@');
    const cur = sh.getRange(1, 1, 1, HEAD[k].length).getDisplayValues()[0];
    HEAD[k].forEach(function (h, i) { if (!String(cur[i]).trim()) sh.getRange(1, i + 1).setValue(h); });
    sh.getRange(1, 1, 1, HEAD[k].length).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const set = tab_('settings');
  if (set.getLastRow() < 2) set.getRange(2, 1, DEFAULT_SETTINGS.length, 2).setValues(DEFAULT_SETTINGS);

  const cen = tab_('centers');
  if (cen.getLastRow() < 2) {
    cen.getRange(2, 1, SEED_CENTERS.length, 5).setValues(SEED_CENTERS.map(function (s) {
      return [s[0], s[1], s[2], token_(), s[3] ? 'כן' : 'לא'];
    }));
  } else {
    centers_().forEach(function (c) { if (!c.token) cen.getRange(c.row, 4).setValue(token_()); });
  }
  const f = folder_();
  Logger.log('ההקמה הסתיימה. תיקיית האסמכתאות: ' + f.getUrl());
}

/* ================= דף ההרשמה ================= */

function getPublicInfo() {
  const c = cfg_();
  const regs = regs_();
  return {
    event: event_(c),
    price: c.price,
    limit: c.limit,
    left: Math.max(0, c.limit - used_(regs)),
    closed: closed_(c),
    maxGroup: MAX_GROUP,
    centers: centers_().filter(function (x) { return x.active; })
      .map(function (x) { return { name: x.name, coord: x.coord, phone: x.phone }; })
  };
}

function register(d) {
  d = d || {};
  const name = clean_(d.name, 80);
  const phone = normPhone_(d.phone);
  const centerName = clean_(d.center, 80);
  const count = parseInt(d.count, 10);
  const names = clean_(String(d.names || '').split(/\r?\n+/).map(function (s) { return s.trim(); })
    .filter(Boolean).join(', '), 600);
  if (name.length < 2) throw new Error('נא למלא שם מלא.');
  if (!phone) throw new Error('מספר הטלפון לא תקין.');
  if (!(count >= 1 && count <= MAX_GROUP)) throw new Error('מספר המשתתפים צריך להיות בין 1 ל-' + MAX_GROUP + '.');

  return lock_(function () {
    const c = cfg_();
    if (closed_(c)) throw new Error('ההרשמה סגורה.');
    const center = centers_().filter(function (x) { return x.active && x.name === centerName; })[0];
    if (!center) throw new Error('יש לבחור מוקד מהרשימה.');
    const regs = regs_();
    const dup = regs.filter(function (g) { return g.status !== ST.CANCEL && normPhone_(g.phone) === phone; })[0];
    if (dup) throw new Error('כבר קיימת הרשמה עם מספר הטלפון הזה (הרשמה מס\' ' + dup.id + ', מוקד ' + dup.center +
      '). לשינוי יש לפנות לרכז המוקד.');
    const left = c.limit - used_(regs);
    if (count > left) throw new Error(left > 0 ? 'נותרו רק ' + left + ' מקומות פנויים.' : 'כל המקומות נתפסו.');
    const g = {
      id: nextId_(regs.map(function (x) { return x.id; }), 1001), date: now_(), name: name,
      phone: fmtPhone_(phone), center: center.name, count: count, names: names, status: ST.WAIT,
      proof: '', upd: '', notes: '', arrived: 0, arrivedAt: ''
    };
    append_('regs', regVals_(g));
    return {
      id: g.id, count: count, amount: count * c.price, center: center.name,
      coord: center.coord, coordPhone: center.phone, left: left - count
    };
  });
}

/** בדיקת סטטוס לפי טלפון, מדף ההרשמה. */
function checkStatus(phone) {
  const p = normPhone_(phone);
  if (!p) throw new Error('מספר הטלפון לא תקין.');
  const price = cfg_().price;
  return regs_().filter(function (g) { return normPhone_(g.phone) === p; }).map(function (g) {
    return { id: g.id, center: g.center, count: g.count, status: g.status, amount: g.count * price };
  });
}

/* ================= דף רכז ================= */

function coordData(token) {
  const c = center_(token);
  const cfg = cfg_();
  const all = regs_();
  return {
    center: { name: c.name, coord: c.coord, phone: c.phone, active: c.active },
    event: event_(cfg),
    price: cfg.price,
    left: Math.max(0, cfg.limit - used_(all)),
    admins: cfg.admins,
    regs: all.filter(function (g) { return g.center === c.name; }).map(pubReg_),
    proofs: proofs_().filter(function (p) { return p.center === c.name; }).map(pubProof_)
  };
}

function coordSetStatus(token, id, status) {
  const c = center_(token);
  const allowed = {};
  allowed[ST.WAIT] = [ST.PAID, ST.CANCEL];
  allowed[ST.PAID] = [ST.WAIT, ST.CANCEL];
  allowed[ST.CANCEL] = [ST.WAIT];
  return lock_(function () {
    const regs = regs_();
    const g = findReg_(regs, id);
    if (g.center !== c.name) throw new Error('ההרשמה לא שייכת למוקד הזה.');
    if ((allowed[g.status] || []).indexOf(status) < 0)
      throw new Error('אי אפשר לשנות הרשמה בסטטוס "' + g.status + '". לשינוי יש לפנות למנהל.');
    if (g.status === ST.CANCEL) checkRestore_(regs, g);
    g.status = status; g.upd = now_();
    write_('regs', g.row, regVals_(g));
    return pubReg_(g);
  });
}

/**
 * העלאת אסמכתה על העברת כסף למנהל.
 * d = { ids:[...], payee, amount, note, file:{ name, type, data(base64) } }
 */
function coordUpload(token, d) {
  const c = center_(token);
  d = d || {};
  const cfg = cfg_();
  const payee = clean_(d.payee, 80);
  if (!cfg.admins.some(function (a) { return a.name === payee; })) throw new Error('יש לבחור למי הועבר הכסף.');
  const amount = Number(String(d.amount || '').replace(/[^\d.]/g, ''));
  if (!(amount > 0)) throw new Error('יש לרשום את הסכום שהועבר.');
  const ids = (Array.isArray(d.ids) ? d.ids : []).map(String).filter(function (v, i, a) { return a.indexOf(v) === i; });
  if (!ids.length) throw new Error('יש לבחור את ההרשמות שהתשלום מכסה.');
  const f = d.file || {};
  const type = String(f.type || '').toLowerCase();
  if (!/^(image\/(jpeg|png|webp|gif|heic|heif)|application\/pdf)$/.test(type)) throw new Error('אפשר להעלות תמונה או PDF בלבד.');
  const bytes = Utilities.base64Decode(String(f.data || ''));
  if (!bytes.length) throw new Error('לא נבחר קובץ.');
  if (bytes.length > MAX_FILE_BYTES) throw new Error('הקובץ גדול מדי (עד 5MB).');

  return lock_(function () {
    const regs = regs_();
    const sel = ids.map(function (id) { return findReg_(regs, id); });
    sel.forEach(function (g) {
      if (g.center !== c.name) throw new Error('הרשמה ' + g.id + ' לא שייכת למוקד הזה.');
      if (g.status !== ST.WAIT && g.status !== ST.PAID)
        throw new Error('הרשמה ' + g.id + ' (' + g.name + ') כבר בסטטוס "' + g.status + '".');
    });
    const proofs = proofs_();
    const pid = nextId_(proofs.map(function (p) { return p.id; }), 1);
    const ext = type === 'application/pdf' ? 'pdf' : (type.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
    const blob = Utilities.newBlob(bytes, type, 'אסמכתה ' + pid + ' - ' + c.name + '.' + ext);
    const file = folder_().createFile(blob);
    const count = sel.reduce(function (t, g) { return t + g.count; }, 0);
    const p = {
      id: pid, date: now_(), center: c.name, payee: payee, amount: String(amount), count: count,
      regs: ids.join(', '), file: file.getUrl(), status: PST.PEND, by: '', at: '', note: clean_(d.note, 300)
    };
    append_('proofs', proofVals_(p));
    sel.forEach(function (g) {
      g.status = ST.PEND; g.proof = pid; g.upd = now_();
      write_('regs', g.row, regVals_(g));
    });
    return pubProof_(p);
  });
}

/* ================= פאנל ניהול ================= */

function adminData(code) {
  admin_(code);
  const cfg = cfg_();
  const regs = regs_();
  const url = ScriptApp.getService().getUrl();
  return {
    url: url,
    event: event_(cfg),
    price: cfg.price,
    limit: cfg.limit,
    used: used_(regs),
    closed: closed_(cfg),
    admins: cfg.admins,
    centers: centers_().map(function (c) {
      return { name: c.name, coord: c.coord, phone: c.phone, active: c.active, link: url + '?c=' + c.token };
    }),
    regs: regs.map(pubReg_),
    proofs: proofs_().map(pubProof_)
  };
}

function adminProofFile(code, id) {
  admin_(code);
  const p = proofs_().filter(function (x) { return x.id === String(id); })[0];
  if (!p) throw new Error('האסמכתה לא נמצאה.');
  const m = String(p.file).match(/[-\w]{25,}/);
  if (!m) throw new Error('לא נמצא קובץ לאסמכתה.');
  const blob = DriveApp.getFileById(m[0]).getBlob();
  return { type: blob.getContentType(), name: blob.getName(), data: Utilities.base64Encode(blob.getBytes()) };
}

/** אישור או דחייה של אסמכתה. באישור – כל ההרשמות שהיא מכסה הופכות לסופיות. */
function adminDecide(code, id, approve, by, note) {
  admin_(code);
  by = clean_(by, 80);
  if (!by) throw new Error('יש לבחור מי מאשר.');
  note = clean_(note, 300);
  if (!approve && !note) throw new Error('יש לכתוב סיבה לדחייה, כדי שהרכז ידע מה לתקן.');
  return lock_(function () {
    const p = proofs_().filter(function (x) { return x.id === String(id); })[0];
    if (!p) throw new Error('האסמכתה לא נמצאה.');
    if (p.status !== PST.PEND) throw new Error('האסמכתה כבר טופלה (' + p.status + ' ע"י ' + p.by + ').');
    regs_().forEach(function (g) {
      if (g.proof !== p.id || g.status !== ST.PEND) return;
      g.status = approve ? ST.FINAL : ST.PAID;
      if (!approve) g.proof = '';
      g.upd = now_();
      write_('regs', g.row, regVals_(g));
    });
    p.status = approve ? PST.OK : PST.NO; p.by = by; p.at = now_();
    if (note) p.note = (p.note ? p.note + ' | ' : '') + 'מנהל: ' + note;
    write_('proofs', p.row, proofVals_(p));
    return pubProof_(p);
  });
}

function adminSetStatus(code, id, status) {
  admin_(code);
  if (ALL_ST.indexOf(status) < 0) throw new Error('סטטוס לא מוכר.');
  return lock_(function () {
    const regs = regs_();
    const g = findReg_(regs, id);
    if (g.status === ST.CANCEL && status !== ST.CANCEL) checkRestore_(regs, g);
    g.status = status; g.upd = now_();
    write_('regs', g.row, regVals_(g));
    return pubReg_(g);
  });
}

/* ================= רישום בכניסה ================= */

function doorData(code) {
  door_(code);
  const c = cfg_();
  return {
    event: event_(c),
    price: c.price,
    regs: regs_().filter(function (g) { return g.status !== ST.CANCEL; }).map(pubReg_)
  };
}

/** קובע כמה מתוך ההרשמה נכנסו (0 = ביטול כניסה). */
function checkIn(code, id, arrived) {
  door_(code);
  return lock_(function () {
    const g = findReg_(regs_(), id);
    const n = Math.max(0, Math.min(g.count, parseInt(arrived, 10) || 0));
    g.arrived = n;
    g.arrivedAt = n ? (g.arrivedAt || now_()) : '';
    write_('regs', g.row, regVals_(g));
    return pubReg_(g);
  });
}

/* ================= עזרים ================= */

function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function tab_(key) {
  const sh = ss_().getSheetByName(TABS[key]);
  if (!sh) throw new Error('הלשונית "' + TABS[key] + '" לא נמצאה. יש להריץ פעם אחת את setup מהעורך.');
  return sh;
}

function rows_(key) {
  const sh = tab_(key);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD[key].length).getDisplayValues().map(function (r, i) {
    return { r: r.map(function (v) { return String(v).trim(); }), row: i + 2 };
  });
}

function write_(key, row, vals) {
  const sh = tab_(key);
  if (row > sh.getMaxRows()) {
    sh.insertRowsAfter(sh.getMaxRows(), 200);
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[key].length).setNumberFormat('@');
  }
  sh.getRange(row, 1, 1, vals.length).setValues([vals.map(txt_)]);
  SpreadsheetApp.flush();
}

function append_(key, vals) {
  const row = tab_(key).getLastRow() + 1;
  write_(key, row, vals);
  return row;
}

/** טקסט בלבד: בלי תווי בקרה ובלי תו פותח שיגרום לגיליון לפרש את התא כנוסחה. */
function txt_(v) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().replace(/^[=+@-]+/, '');
}
function clean_(v, max) { return txt_(v).replace(/\s+/g, ' ').slice(0, max || 200); }

function lock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'); }
function token_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }

function nextId_(ids, start) {
  const nums = ids.map(function (x) { return parseInt(x, 10); }).filter(function (n) { return !isNaN(n); });
  return String(nums.length ? Math.max(start - 1, Math.max.apply(null, nums)) + 1 : start);
}

function normPhone_(p) {
  let d = String(p || '').replace(/\D/g, '');
  if (d.indexOf('972') === 0) d = '0' + d.slice(3);
  if (/^5\d{8}$/.test(d)) d = '0' + d;
  return /^0\d{8,9}$/.test(d) ? d : '';
}
function fmtPhone_(p) {
  const d = normPhone_(p);
  if (!d) return '';
  return d.length === 10 ? d.slice(0, 3) + '-' + d.slice(3) : d.slice(0, 2) + '-' + d.slice(2);
}

function no_(v) { return /^(לא|no|false|0)$/i.test(String(v || '').trim()); }
function num_(v, d) {
  const s = String(v || '').replace(/[^\d.]/g, '');
  return s ? Number(s) : d;
}

function settings_() {
  const o = {};
  rows_('settings').forEach(function (x) { if (x.r[0]) o[x.r[0]] = x.r[1]; });
  return o;
}

function cfg_() {
  const s = settings_();
  const admins = String(s['מנהלים'] || '').split(/[;\n]/).map(function (t) { return t.trim(); }).filter(Boolean)
    .map(function (t) {
      const m = t.match(/^(.*?)[\s,–-]*((?:\+?972|0)[\d\s-]{7,})$/);
      return m ? { name: m[1].trim(), phone: fmtPhone_(m[2]) || m[2].trim() } : { name: t, phone: '' };
    });
  return {
    title: s['שם האירוע'] || 'סיום מסכת ערכין', hdate: s['תאריך עברי'] || '', date: s['תאריך'] || '',
    time: s['שעה'] || '', hall: s['אולם'] || '', address: s['כתובת'] || '',
    limit: num_(s['מגבלת מקומות'], 300), price: num_(s['מחיר למשתתף'], 40),
    open: !no_(s['ההרשמה פתוחה']), closes: s['ההרשמה נסגרת'] || '', admins: admins
  };
}

function event_(c) {
  return { title: c.title, hdate: c.hdate, date: c.date, time: c.time, hall: c.hall, address: c.address, closes: c.closes };
}

function closed_(c) {
  if (!c.open) return true;
  if (!c.closes) return false;
  let s = String(c.closes).trim();
  if (!/\d{1,2}:\d{2}$/.test(s)) s += ' 23:59';
  try { return new Date() > Utilities.parseDate(s, TZ, 'd/M/yyyy H:mm'); } catch (e) { return false; }
}

function centers_() {
  return rows_('centers').filter(function (x) { return x.r[0]; }).map(function (x) {
    return { row: x.row, name: x.r[0], coord: x.r[1], phone: x.r[2], token: x.r[3], active: !no_(x.r[4]) };
  });
}

function center_(token) {
  token = String(token || '').trim();
  const c = token && centers_().filter(function (x) { return x.token === token; })[0];
  if (!c) throw new Error('BAD_LINK');
  return c;
}

function regs_() {
  return rows_('regs').filter(function (x) { return x.r[0]; }).map(function (x) {
    const r = x.r;
    return {
      row: x.row, id: r[0], date: r[1], name: r[2], phone: r[3], center: r[4],
      count: Math.max(1, parseInt(r[5], 10) || 1), names: r[6], status: r[7] || ST.WAIT, proof: r[8],
      upd: r[9], notes: r[10], arrived: Math.max(0, parseInt(r[11], 10) || 0), arrivedAt: r[12]
    };
  });
}
function regVals_(g) {
  return [g.id, g.date, g.name, g.phone, g.center, String(g.count), g.names, g.status, g.proof, g.upd, g.notes,
    g.arrived ? String(g.arrived) : '', g.arrivedAt];
}
function pubReg_(g) {
  return {
    id: g.id, date: g.date, name: g.name, phone: g.phone, center: g.center, count: g.count, names: g.names,
    status: g.status, proof: g.proof, notes: g.notes, arrived: g.arrived, arrivedAt: g.arrivedAt
  };
}
function findReg_(regs, id) {
  const g = regs.filter(function (x) { return x.id === String(id); })[0];
  if (!g) throw new Error('ההרשמה לא נמצאה. ייתכן שהגיליון השתנה – רעננו את הדף.');
  return g;
}
function used_(regs) {
  return regs.reduce(function (t, g) { return t + (g.status === ST.CANCEL ? 0 : g.count); }, 0);
}
function checkRestore_(regs, g) {
  const left = cfg_().limit - used_(regs);
  if (g.count > left) throw new Error('אין מספיק מקומות פנויים כדי לשחזר את ההרשמה (נותרו ' + Math.max(0, left) + ').');
  const p = normPhone_(g.phone);
  if (regs.some(function (x) { return x !== g && x.status !== ST.CANCEL && normPhone_(x.phone) === p; }))
    throw new Error('יש כבר הרשמה פעילה עם אותו טלפון.');
}

function proofs_() {
  return rows_('proofs').filter(function (x) { return x.r[0]; }).map(function (x) {
    const r = x.r;
    return {
      row: x.row, id: r[0], date: r[1], center: r[2], payee: r[3], amount: r[4], count: parseInt(r[5], 10) || 0,
      regs: r[6], file: r[7], status: r[8] || PST.PEND, by: r[9], at: r[10], note: r[11]
    };
  });
}
function proofVals_(p) {
  return [p.id, p.date, p.center, p.payee, p.amount, String(p.count), p.regs, p.file, p.status, p.by, p.at, p.note];
}
function pubProof_(p) {
  return {
    id: p.id, date: p.date, center: p.center, payee: p.payee, amount: Number(p.amount) || 0, count: p.count,
    regs: String(p.regs || '').split(/\s*,\s*/).filter(Boolean), status: p.status, by: p.by, at: p.at, note: p.note
  };
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PROOF_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* נוצרת תיקייה חדשה */ } }
  const f = DriveApp.createFolder('סיום ערכין - אסמכתאות');
  props.setProperty('PROOF_FOLDER_ID', f.getId());
  return f;
}

function code_(prop, code) {
  const need = PropertiesService.getScriptProperties().getProperty(prop);
  if (!need) throw new Error('NO_CODE_SET');
  if (String(code || '') !== need) throw new Error('ACCESS_DENIED');
}
function admin_(code) { code_('ADMIN_CODE', code); }
function door_(code) {
  // קוד המנהלים פותח גם את דף הכניסה
  const admin = PropertiesService.getScriptProperties().getProperty('ADMIN_CODE');
  if (admin && String(code || '') === admin) return;
  code_('DOOR_CODE', code);
}
