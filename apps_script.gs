/**
 * School Document & Design Maker — គណនីសាលា (Google Apps Script)
 * រក្សាទុកតែ៖ លេខគណនី ឈ្មោះសាលា ទូរស័ព្ទ ស្ថានភាព ថ្ងៃខែ
 * គណនីមេ = ម្ចាស់ Google Sheet នេះ៖ ប្ដូរជួរ status ទៅ approved / blocked ដើម្បីអនុម័ត ឬផ្អាក។
 */
const SHEET = 0;            // សន្លឹកទីមួយ
const ALPH = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

const SHEET_ID = '1OrwLznBgZEPI3c3Z3iHFVfo6KixApnvRVH7T5FUGBTc';
function sheet_() { return SpreadsheetApp.openById(SHEET_ID).getSheets()[SHEET]; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function newCode_() { let s = 'SDM-'; for (let i = 0; i < 8; i++) s += ALPH[Math.floor(Math.random() * ALPH.length)]; return s; }
function findRow_(sh, code) {
  const n = sh.getLastRow(); if (n < 2) return -1;
  const codes = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < codes.length; i++) if (String(codes[i][0]).trim().toUpperCase() === code) return i + 2;
  return -1;
}

/* ពិនិត្យស្ថានភាព៖ ?a=check&code=SDM-XXXXXXXX */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'check') {
    const code = String(p.code || '').trim().toUpperCase();
    if (!/^SDM-[A-Z0-9]{8}$/.test(code)) return out_({ ok: false, error: 'bad_code' });
    const sh = sheet_(), r = findRow_(sh, code);
    if (r < 0) return out_({ ok: true, status: 'notfound' });
    const row = sh.getRange(r, 1, 1, 4).getValues()[0];
    return out_({ ok: true, status: String(row[3] || 'pending').trim().toLowerCase(), school: row[1] });
  }
  return out_({ ok: true, app: 'SchoolDocMaker accounts' });
}

/* ស្នើសុំគណនីថ្មី៖ POST {a:'register', school, phone} */
function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents || '{}'); } catch (x) { return out_({ ok: false, error: 'bad_json' }); }
  if (b.a !== 'register') return out_({ ok: false, error: 'bad_action' });
  const school = String(b.school || '').trim().slice(0, 120), phone = String(b.phone || '').trim().slice(0, 60);
  if (!school || !phone) return out_({ ok: false, error: 'missing' });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(); let code;
    do { code = newCode_(); } while (findRow_(sh, code) > 0);
    sh.appendRow([code, "'" + school, "'" + phone, 'pending', new Date(), '']);
    return out_({ ok: true, code: code, status: 'pending' });
  } finally { lock.releaseLock(); }
}

/* រត់ម្ដង៖ ធ្វើក្បាលតារាង និងបញ្ជីជ្រើស pending / approved / blocked */
function setup() {
  const sh = sheet_();
  sh.getRange(1, 1, 1, 6).setValues([['លេខគណនី', 'ឈ្មោះសាលា', 'ទូរស័ព្ទ/Telegram', 'status', 'ថ្ងៃស្នើ', 'កំណត់ចំណាំ']]).setFontWeight('bold').setBackground('#ede9fe');
  sh.setFrozenRows(1);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['pending', 'approved', 'blocked'], true).build();
  sh.getRange(2, 4, 1000, 1).setDataValidation(rule);
  sh.setColumnWidths(1, 1, 140); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 160);
}
