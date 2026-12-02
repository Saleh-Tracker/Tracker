/**
 * ساعات العمل — Arbeitszeiten
 * الخلفية (Google Apps Script) لملف Google Sheet
 * 1) غيّر API_KEY إلى كلمة سر خاصة بك
 * 2) شغّل الدالة setup مرة واحدة
 * 3) (اختياري) لنقل البيانات من الشيت القديم: ضع رابطه أو ID في OLD_SHEET ثم شغّل importOld مرة واحدة
 * 4) Deploy > New deployment > Web app (Execute as: Me, Access: Anyone)
 */
const API_KEY = '260515';

// رابط الشيت القديم أو الـ ID الخاص به (فقط لنقل البيانات مرة واحدة؛ اتركه فارغاً إن لم تحتجه)
const OLD_SHEET = '';

const TABS = {
  Entries: ['id','date','type','place','func','start','end','pause','paidHours','route','km','passenger','notes',
            'rate','base','nightH','sunH','holH','nightAmt','sunAmt','holAmt','kmAmt','meal','taxable','taxfree','net','updated'],
  Settings: ['key','value'],
  Holidays: ['date','name'],
  Adjustments: ['id','month','hours','rate','amount','note'],
  Payslips: ['month','hours','vacHours','nightH','sunH','holH','fahrgeld','meals','gross','net','updated'],
  // إعلانات تظهر في التطبيق (جرس): أضف صفاً، active=1 للإظهار و0 للإخفاء، أو احذف الصف
  Announcements: ['id','date','title_ar','title_de','body_ar','body_de','active'],
  // بصمة الأجهزة: تُملأ تلقائياً (إصدار التطبيق، نوع الجهاز، آخر ظهور)
  Devices: ['device','version','model','lang','mode','first','last','opens']
};

const TEXT_COLS = {
  Entries: ['id','date','type','place','func','start','end','route','notes','updated'],
  Settings: ['key','value'],
  Holidays: ['date','name'],
  Adjustments: ['id','month','note'],
  Payslips: ['month','updated'],
  Announcements: ['id','date','title_ar','title_de','body_ar','body_de','active'],
  Devices: ['device','version','model','lang','mode','first','last']
};

const DEFAULTS = {
  name: 'Almousaa', company: 'Your Company',
  rate_A: 17, rate_C: 19, rate_G: 0, rate_H: 17, rate_K: 0, rate_L: 0, rate_O: 0, rate_W: 0, rate_M: 18, rate_U: 19, rate_X: 19, rate_Z: 19, rate_CU: 21,
  raise: 0.5, surBase: 17,
  nightPct: 12.5, nightFrom: 22, nightTo: 6, sunPct: 25, holPct: 50,
  kmRate: 0.25, kmRatePass: 0.30,
  vacRate: 17, vacHours: 7.5, ausfallHours: 8,
  mealThreshold: 8, mealLow: 6, mealHigh: 14,
  deductPct: 27.7, vacDaysYear: 24, sickRate: 17, sickHours: 7.5,
  minVersion: '', // أدنى إصدار مسموح للتطبيق، مثلاً 1.1 (فارغ = بلا إجبار). يُتجاهل إن كان أعلى من آخر إصدار منشور
  // مفاتيح إيقاف عن بُعد: اكتب 1 لإيقاف الميزة فوراً بدون إصدار جديد، و0 لإعادتها
  off_jspdf: '0',      // إيقاف PDF المباشر (تُستخدم الطباعة العادية)
  off_sync: '0',       // إيقاف المزامنة التلقائية
  off_qr: '0',         // إخفاء زر رابط الإعداد / QR
  off_old: '0',        // إخفاء الرجوع للإصدارات السابقة
  off_telemetry: '0'   // إيقاف تسجيل بصمة الجهاز
};

// عطل ألمانيا العامة + عيد الجسد (Fronleichnam، عطلة في هيسن). عدّلها من التطبيق حسب الولاية.
const HOLIDAYS = [
  ['2026-01-01','Neujahr'],['2026-04-03','Karfreitag'],['2026-04-06','Ostermontag'],['2026-05-01','Tag der Arbeit'],
  ['2026-05-14','Christi Himmelfahrt'],['2026-05-25','Pfingstmontag'],['2026-06-04','Fronleichnam (HE)'],
  ['2026-10-03','Tag der Deutschen Einheit'],['2026-12-25','1. Weihnachtstag'],['2026-12-26','2. Weihnachtstag'],
  ['2027-01-01','Neujahr'],['2027-03-26','Karfreitag'],['2027-03-29','Ostermontag'],['2027-05-01','Tag der Arbeit'],
  ['2027-05-06','Christi Himmelfahrt'],['2027-05-17','Pfingstmontag'],['2027-05-27','Fronleichnam (HE)'],
  ['2027-10-03','Tag der Deutschen Einheit'],['2027-12-25','1. Weihnachtstag'],['2027-12-26','2. Weihnachtstag']
];

/** ينشئ الورقة وعناوينها إن لم تكن موجودة (تُستدعى تلقائياً، فلا حاجة لتشغيل setup بعد كل تحديث) */
function ensureTab(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(TABS[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, TABS[name].length).setFontWeight('bold').setBackground('#e8eef7');
    TEXT_COLS[name].forEach(c => {
      sh.getRange(2, TABS[name].indexOf(c) + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    });
    if (name === 'Announcements') sh.appendRow(['1', '2026-12-02', 'مثال: تذكير', 'Beispiel: Erinnerung', 'هذا إعلان تجريبي — غيّر النص وضع active=1', 'Das ist eine Testmitteilung — Text ändern und active=1 setzen', '0']);
  }
  return sh;
}

/** يضيف مفاتيح الإعدادات الجديدة (مثل off_*) إن كانت ناقصة، بدون تغيير القيم الموجودة */
function ensureDefaults() {
  const st = ensureTab('Settings');
  const have = readObjs('Settings').map(r => r.key);
  Object.keys(DEFAULTS).forEach(k => { if (have.indexOf(k) < 0) writeRow(st, 'Settings', st.getLastRow() + 1, { key: k, value: String(DEFAULTS[k]) }); });
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(name => { ensureTab(name); });
  const have = readObjs('Settings').map(r => r.key);
  const st = ss.getSheetByName('Settings');
  // تُكتب كنص حتى لا تحوّل لغة الشيت الألمانية 7.5 إلى تاريخ (7. Mai)
  Object.keys(DEFAULTS).forEach(k => { if (have.indexOf(k) < 0) writeRow(st, 'Settings', st.getLastRow() + 1, { key: k, value: String(DEFAULTS[k]) }); });
  fixSettings();
  const hs = ss.getSheetByName('Holidays');
  if (hs.getLastRow() === 1) hs.getRange(2, 1, HOLIDAYS.length, 2).setValues(HOLIDAYS);
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
}

/** ينسخ كل البيانات من الشيت القديم إلى هذا الشيت (يمسح بيانات هذا الشيت أولاً).
 *  يجب أن يكون الشيت القديم مُشاركاً مع هذا الإيميل (عارض على الأقل). */
function importOld() {
  if (!OLD_SHEET) throw new Error('ضع رابط الشيت القديم في OLD_SHEET أولاً');
  setup();
  const m = String(OLD_SHEET).match(/[-\w]{25,}/);
  const old = SpreadsheetApp.openById(m ? m[0] : OLD_SHEET);
  const ss = SpreadsheetApp.getActive();
  const report = [];
  Object.keys(TABS).forEach(name => {
    const src = old.getSheetByName(name);
    if (!src || src.getLastRow() < 2) { report.push(name + ': 0'); return; }
    const vals = src.getDataRange().getValues();
    const head = vals.shift();
    const rows = vals.map(r => TABS[name].map(h => { const i = head.indexOf(h); return i < 0 ? '' : (name === 'Settings' ? settingValue(r[i]) : fmtCell(r[i])); }));
    const dst = ss.getSheetByName(name);
    if (dst.getLastRow() > 1) dst.getRange(2, 1, dst.getLastRow() - 1, TABS[name].length).clearContent();
    TEXT_COLS[name].forEach(c => dst.getRange(2, TABS[name].indexOf(c) + 1, rows.length, 1).setNumberFormat('@'));
    const textIdx = TEXT_COLS[name].map(c => TABS[name].indexOf(c));
    dst.getRange(2, 1, rows.length, TABS[name].length).setValues(rows.map(r => r.map((v, i) => textIdx.indexOf(i) >= 0 ? String(v) : v)));
    report.push(name + ': ' + rows.length);
  });
  Logger.log('تم النقل — ' + report.join(' | '));
}

function doGet() { return out({ ok: true, data: 'Arbeitszeiten API' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.key !== API_KEY) return out({ ok: false, error: 'auth' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { return out({ ok: true, data: handle(req.action, req.data || {}) }); }
    finally { lock.releaseLock(); }
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function handle(action, d) {
  switch (action) {
    case 'ping': return 'pong';
    case 'getAll': return getAll();
    case 'saveEntry': return upsert('Entries', 'id', d);
    case 'deleteEntry': return del('Entries', 'id', d.id);
    case 'saveSettings': return saveSettings(d);
    case 'saveHolidays': return replaceAll('Holidays', d);
    case 'saveAdjustment': return upsert('Adjustments', 'id', d);
    case 'deleteAdjustment': return del('Adjustments', 'id', d.id);
    case 'savePayslip': return upsert('Payslips', 'month', d);
    case 'hello': return hello(d);
  }
  throw new Error('unknown action: ' + action);
}

/** قيمة إعداد تحوّلت إلى تاريخ بسبب لغة الشيت (مثلاً 7.5 ← 7. Mai) تُعاد إلى رقمها */
function settingValue(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'd.M');
  return v;
}

/** يصلح ورقة Settings: يحوّل أي تاريخ إلى رقمه الصحيح ويجعل العمود نصاً. تعمل تلقائياً، ويمكن تشغيلها يدوياً. */
function fixSettings() {
  const sh = sheet('Settings');
  if (!sh || sh.getLastRow() < 2) return 0;
  const rng = sh.getRange(2, 2, sh.getLastRow() - 1, 1);
  const vals = rng.getValues();
  let fixed = 0;
  const out = vals.map(r => { if (r[0] instanceof Date) { fixed++; return [settingValue(r[0])]; } return [String(r[0])]; });
  rng.setNumberFormat('@').setValues(out);
  Logger.log('fixSettings: ' + fixed + ' قيمة أُصلحت');
  return fixed;
}

/** بصمة الجهاز: صف لكل جهاز (إصدار التطبيق، النوع، آخر ظهور، عدد الفتحات) */
function hello(d) {
  if (!d || !d.device) return false;
  const sh = ensureTab('Devices');
  const now = new Date().toISOString();
  let r = findRow(sh, 'Devices', 'device', d.device);
  let first = now, opens = 0;
  if (r > 0) { const cur = sh.getRange(r, 1, 1, TABS.Devices.length).getValues()[0]; first = cur[5] || now; opens = Number(cur[7]) || 0; }
  else r = sh.getLastRow() + 1;
  writeRow(sh, 'Devices', r, { device: String(d.device), version: String(d.version || ''), model: String(d.model || ''), lang: String(d.lang || ''), mode: String(d.mode || ''), first: first, last: now, opens: opens + 1 });
  return true;
}

function getAll() {
  ensureDefaults();
  ensureTab('Announcements');
  const settings = {};
  const st = sheet('Settings');
  if (st && st.getLastRow() > 1 && st.getRange(2, 2, st.getLastRow() - 1, 1).getValues().some(r => r[0] instanceof Date)) fixSettings();
  if (st && st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) settings[String(r[0])] = String(settingValue(r[1])); });
  return {
    settings: settings,
    holidays: readObjs('Holidays').filter(r => r.date),
    entries: readObjs('Entries').filter(r => r.id),
    adjustments: readObjs('Adjustments').filter(r => r.id),
    payslips: readObjs('Payslips').filter(r => r.month),
    announcements: readObjs('Announcements').filter(r => r.id && !/^(0|no|false|nein)$/i.test(String(r.active).trim()) && (r.title_ar || r.title_de || r.body_ar || r.body_de))
  };
}

function sheet(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function fmtCell(v) {
  if (v instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return v.getFullYear() < 1901 ? Utilities.formatDate(v, tz, 'HH:mm') : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return v;
}

function readObjs(name) {
  const sh = sheet(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getDataRange().getValues();
  const head = vals.shift();
  return vals.map(row => {
    const o = {};
    head.forEach((h, i) => o[h] = fmtCell(row[i]));
    return o;
  });
}

function writeRow(sh, name, rowIdx, obj) {
  const head = TABS[name];
  const row = head.map(h => (obj[h] === undefined || obj[h] === null) ? '' : obj[h]);
  TEXT_COLS[name].forEach(c => sh.getRange(rowIdx, head.indexOf(c) + 1).setNumberFormat('@'));
  const textIdx = TEXT_COLS[name].map(c => head.indexOf(c));
  sh.getRange(rowIdx, 1, 1, head.length).setValues([row.map((v, i) => textIdx.indexOf(i) >= 0 ? String(v) : v)]);
}

function findRow(sh, name, keyCol, keyVal) {
  const col = TABS[name].indexOf(keyCol) + 1;
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const vals = sh.getRange(2, col, n, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(fmtCell(vals[i][0])) === String(keyVal)) return i + 2;
  return -1;
}

function upsert(name, keyCol, obj) {
  const sh = sheet(name);
  if (name === 'Entries' || name === 'Payslips') obj.updated = new Date().toISOString();
  let r = findRow(sh, name, keyCol, obj[keyCol]);
  if (r < 0) r = sh.getLastRow() + 1;
  writeRow(sh, name, r, obj);
  return obj;
}

function del(name, keyCol, keyVal) {
  const sh = sheet(name);
  const r = findRow(sh, name, keyCol, keyVal);
  if (r > 0) sh.deleteRow(r);
  return keyVal;
}

function saveSettings(obj) {
  const sh = sheet('Settings');
  Object.keys(obj).forEach(k => {
    let r = findRow(sh, 'Settings', 'key', k);
    if (r < 0) r = sh.getLastRow() + 1;
    writeRow(sh, 'Settings', r, { key: k, value: obj[k] });
  });
  return obj;
}

function replaceAll(name, list) {
  const sh = sheet(name);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TABS[name].length).clearContent();
  const rows = (list || []).map(o => TABS[name].map(h => String(o[h] || '')));
  if (rows.length) {
    sh.getRange(2, 1, rows.length, TABS[name].length).setNumberFormat('@').setValues(rows);
  }
  return list;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
