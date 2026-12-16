// Vismaad Creations — Google Apps Script Backend (CORS-safe version)
// v9 - UPI REFERENCE STARTING WITH 0 (for app v14.92.0). Google Sheets stored a reference like 081936741918 as the
//      number 81936741918, so the payment was never matched and no email was sent. (1) Text made only of digits
//      and starting with 0 is now saved as text (the 0 stays). (2) Old rows that already lost the 0 are read back
//      with the full reference from their id (U + reference) before matching for the email.
//      SETUP: paste this file, Deploy > Manage deployments > edit the EXISTING deployment > New version (same link).
//      Nothing to run.
// v8 - PAYMENT-RECEIVED EMAIL + SPLIT QR (for app v14.52.0). (1) When a bank SMS from the iPhone Shortcut completes a
//      waiting sale (its single QR amount, or the last part of a split QR), one email goes to every address in the
//      AllowedEmails tab: amount, time, references, and a "Send confirmation on WhatsApp" button that opens that
//      customer's chat with the confirmation typed in (or a link to the app when no number was saved). Nothing is
//      sent for a part, an unmatched payment, a duplicate SMS, a cancelled or billed sale, or a sale the app has
//      already linked. Skipped when fewer than 10 emails are left for the day, so sign-in codes keep working. An
//      email failure never loses the payment. (2) Matching follows the same rules as PAY CORE in the app, including
//      split parts (PayClaims column "parts", e.g. 1700|1300). Keep the two in step.
//      SETUP: paste this file, Deploy > Manage deployments > edit the EXISTING deployment > New version (same link).
//      Nothing to run. Email permission was already approved for sign-in codes.
// v7 - BANK SMS IN (for app v14.50.0). (1) New POST action smsIn for the iPhone Shortcut: form fields action=smsIn,
//      key=<secret>, text=<the SMS>. The key lives only in Script Properties (SMS_KEY) and in the Shortcut; it is never
//      readable through this link and is not accepted on a GET link. Only a credit SMS for the business account
//      (BIZ_ACCT_LAST) with a 12-digit UPI reference is kept, once per reference, in the BankAlerts tab. Debits,
//      other accounts and unreadable SMS are answered ok with the reason and stored nowhere. (2) New tabs PayClaims,
//      PayRecs and BankAlerts, also returned by readAll. (3) setupPayments() makes the key (once) and the tabs and
//      shows the key to copy; newSmsKey() replaces it.
//      SETUP: paste this file, Deploy > Manage deployments > edit the EXISTING deployment > New version (same link),
//      then run setupPayments() once and copy the key from the result into the Shortcut.
// v6 - EMAIL SIGN-IN (for app v14.49.0). (1) Every main-sheet request now needs a device token. A device gets
//      one by entering a 6-digit code emailed to an address listed in the AllowedEmails tab. Codes work once,
//      expire in 10 minutes, and guessing is limited. Only a fingerprint of each token is stored, in the Devices
//      tab; deleting a row there cuts that device off within a minute. (2) The catalogue route opens ONLY the
//      catalogue sheet: anyone can read its Catalogue and CatSettings tabs, changing them needs a token. It used
//      to open any sheet ID it was given, main sheet included. (3) Text that Google Sheets would treat as a
//      formula is stored as plain text. (4) AllowedEmails and Devices can never be touched through this link.
//      (5) JSONP callback names are checked. Old app versions send no token and get no callback, so they time
//      out instead of mistaking the refusal for an empty sheet.
//      SETUP: run setupAuth() once in the editor, approve the email permission, add emails to AllowedEmails, then
//      Deploy > Manage deployments > edit the EXISTING deployment > New version. Keeps the same link.
// v5 — FASTER, BATCHED WRITES (for app v14.42.0). (1) New action=writeBatch: many records for one sheet
//      in one request, under one lock, with one header read and one key-column read. (2) Every write now
//      reads only the header row and the key column (id / prodNo) instead of the whole sheet twice.
//      (3) Timestamp columns (updatedAt, invUpdatedAt, deletedAt, confirmedAt ...) are written as plain
//      text so Google Sheets cannot turn them into date cells and drop the milliseconds. Behaviour of
//      action=write is unchanged (same upsert rule: first row whose id, or prodNo, matches).
// v4 — (1) LockService around every write/delete/clear/archive on the main sheet. Writes that
//      overlapped (several devices, or several uploads from one device) could both append the
//      same new row, or race on adding a header column and shift values into the wrong columns.
//      Writes now run one at a time; a write that cannot get the lock within 25s returns an error
//      (the app treats it as unconfirmed and retries on the next sync instead of losing it).
//      (2) deleteRow now matches 'prodNo' when a sheet has no 'id' column. Inventory rows are keyed
//      by prodNo, so product deletes never reached the sheet and deleted products came back on sync.
// v3 — Added: (1) action=readAll — all 12 sheets in one JSONP payload (cuts client sync from
//      ~12 sequential round-trips to 1); (2) action=archivePreGst — moves Invoices/CreditNotes
//      rows dated before a cutoff to InvoicesArchive/CreditNotesArchive tabs and tombstones
//      their ids in DeletedIds so clients purge local copies (GST era separation).
// v2 — Added catalogue sheet support (separate public sheet via sheetId param)

const SHEET_ID = '1-D3qG3DR1H2Gj0wnnXgUl8xPvZYu6JqVBfNqGIsderY';
const CATALOGUE_SHEET_ID = '1-rtn3pZsJJ09gbk5llf2rKkkDsmmy9SXz1bl00vGS1I'; // v6: the only sheet the catalogue route may open
const CATALOGUE_TABS = ['Catalogue', 'CatSettings'];
const SHEETS = {
  invoices:  'Invoices',
  inventory: 'Inventory',
  purchases: 'Purchases',
  settings:  'Settings'
};

// All main-sheet tabs returned by readAll — names must match the client's sheet names exactly
const ALL_SHEETS = ['Invoices','Inventory','Purchases','Settings','Suppliers','Bills','SupplierTxns','CreditNotes','Tracking','MessageLog','PopupState','DeletedIds','PayClaims','PayRecs','BankAlerts'];

// v5: column names holding ISO timestamps — stored as text so they keep full precision
const TS_COL = /(updatedat|deletedat|confirmedat|createdat|recat|txnat)$/i;

// v6: sign-in settings
const ALLOWED_TAB = 'AllowedEmails';
const DEVICES_TAB = 'Devices';
const CODE_LIFE_SECONDS = 600;      // a code expires after 10 minutes
const CODE_MAX_TRIES = 5;           // wrong tries before a code is destroyed
const MAILS_PER_HOUR = 5;           // codes sent per email per hour
const GUESSES_PER_HOUR = 15;        // wrong tries per email per hour, across all its codes
const AUTH_CACHE_SECONDS = 60;      // a deleted device is cut off within this time
const AUTH_REQUIRED = { error: 'Sign-in required', authRequired: true };

// v7: bank SMS settings
const BIZ_ACCT_LAST = '1045';       // business current account, last 4 digits as shown in the Axis SMS
const BANK_TAB = 'BankAlerts';
const BANK_HEADERS = ['id', 'utr', 'amount', 'acct', 'payer', 'date', 'txnAt', 'recAt', 'src'];
const SMS_MAX = 1000;

// v8: payment-received email
const APP_URL = 'https://vismaadcreations.github.io/vismaad/';
const MAIL_KEEP_FOR_SIGNIN = 10;    // never use the last few emails of the day, sign-in codes need them

// v4: run fn while holding the script lock, so only one write touches the spreadsheet at a time
function withLock(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { error: 'Busy — another write in progress, retry' };
  try { return fn(); }
  finally { try { SpreadsheetApp.flush(); } catch (e) {} lock.releaseLock(); }
}

// ── v6: run this once from the Apps Script editor ────────────
// Creates the two sign-in tabs (safe to run again, never erases them) and makes Google ask for the
// permission to send email. Then type the approved addresses into the AllowedEmails tab, one per row.
function setupAuth() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  authTab(ss, ALLOWED_TAB, ['email', 'note']);
  authTab(ss, DEVICES_TAB, ['tokenFingerprint', 'email', 'device', 'signedInAt', 'lastSeen']);
  return 'Sign-in tabs are ready. Emails you can still send today: ' + MailApp.getRemainingDailyQuota();
}

// ── v7: run this once from the Apps Script editor ────────────
// Creates the payment tabs and the secret key for the iPhone Shortcut. Running it again keeps the same key.
function setupPayments() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  authTab(ss, BANK_TAB, BANK_HEADERS);
  authTab(ss, 'PayClaims', ['id', 'price', 'amount', 'createdAt', 'by', 'status', 'updatedAt']);
  authTab(ss, 'PayRecs', ['id', 'utr', 'claimId', 'updatedAt']);
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('SMS_KEY');
  if (!key) { key = newKeyText(); props.setProperty('SMS_KEY', key); }
  const msg = 'Payment tabs are ready. Copy this key into the Shortcut (field "key"): ' + key;
  Logger.log(msg);
  return msg;
}

// Replaces the key, for example if a phone with the Shortcut is lost. Paste the new key into the Shortcut.
function newSmsKey() {
  const key = newKeyText();
  PropertiesService.getScriptProperties().setProperty('SMS_KEY', key);
  const msg = 'New key (the old one no longer works): ' + key;
  Logger.log(msg);
  return msg;
}

function newKeyText() {
  return sha256Hex(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()).slice(0, 48);
}

function authTab(ss, name, headers) {
  const sh = getOrCreateSheet(ss, name);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

function sha256Hex(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function cleanEmail(v) {
  const s = String(v === undefined || v === null ? '' : v).trim().toLowerCase();
  if (s.length > 254) return '';
  return /^[^\s@,;:<>"'()\[\]\\]+@[^\s@,;:<>"'()\[\]\\]+\.[^\s@,;:<>"'()\[\]\\]+$/.test(s) ? s : '';
}

function isApproved(ss, email) {
  const sh = authTab(ss, ALLOWED_TAB, ['email', 'note']);
  const last = sh.getLastRow();
  if (last < 2) return false;
  return sh.getRange(2, 1, last - 1, 1).getValues().some(r => String(r[0]).trim().toLowerCase() === email);
}

function isPrivateTab(name) {
  const n = String(name === undefined || name === null ? '' : name).trim().toLowerCase();
  return n === ALLOWED_TAB.toLowerCase() || n === DEVICES_TAB.toLowerCase();
}

// Counts an event for an hour. Returns the new count.
function bumpCount(cache, key) {
  const n = parseInt(cache.get(key), 10) || 0;
  cache.put(key, String(n + 1), 3600);
  return n + 1;
}

// Same reply whether or not the email is approved, so nobody can test which addresses are.
function requestCode(rawEmail) {
  const email = cleanEmail(rawEmail);
  if (!email) return { error: 'Please enter a valid email address' };
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const cache = CacheService.getScriptCache();
  const id = sha256Hex(email);
  if (!isApproved(ss, email)) return { ok: true };
  if ((parseInt(cache.get('mails:' + id), 10) || 0) >= MAILS_PER_HOUR) return { ok: true };
  const seed = sha256Hex(Utilities.getUuid() + Utilities.getUuid());
  const code = ('000000' + (parseInt(seed.slice(0, 12), 16) % 1000000)).slice(-6);
  const salt = Utilities.getUuid();
  try {
    MailApp.sendEmail(email, 'Your Vismaad Creations sign-in code',
      'Your sign-in code is ' + code + '\n\nIt works once and expires in 10 minutes.\n\n' +
      'If you did not ask for this, someone typed your email on the sign-in screen. They cannot get in without this code, so do not share it.');
  } catch (err) {
    return { error: 'The email could not be sent. Please try again later.' };
  }
  bumpCount(cache, 'mails:' + id);
  cache.put('code:' + id, JSON.stringify({ h: sha256Hex(salt + ':' + code), s: salt, tries: 0 }), CODE_LIFE_SECONDS);
  return { ok: true };
}

function verifyCode(rawEmail, rawCode, rawDevice) {
  const WRONG = { error: 'That code is wrong or has expired. Please check it or ask for a new one.' };
  const email = cleanEmail(rawEmail);
  if (!email) return WRONG;
  const cache = CacheService.getScriptCache();
  const id = sha256Hex(email);
  if ((parseInt(cache.get('guess:' + id), 10) || 0) >= GUESSES_PER_HOUR) {
    return { error: 'Too many wrong tries. Please wait an hour and ask for a new code.', locked: true };
  }
  const code = String(rawCode === undefined || rawCode === null ? '' : rawCode).trim();
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let stored = null;
  try { stored = JSON.parse(cache.get('code:' + id) || 'null'); } catch (err) { stored = null; }
  const good = stored && /^\d{6}$/.test(code) && sha256Hex(stored.s + ':' + code) === stored.h && isApproved(ss, email);
  if (!good) {
    bumpCount(cache, 'guess:' + id);
    if (stored) {
      stored.tries = (stored.tries || 0) + 1;
      if (stored.tries >= CODE_MAX_TRIES) cache.remove('code:' + id);
      else cache.put('code:' + id, JSON.stringify(stored), CODE_LIFE_SECONDS);
    }
    return WRONG;
  }
  cache.remove('code:' + id);
  const token = sha256Hex(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid());
  const device = String(rawDevice === undefined || rawDevice === null ? '' : rawDevice).replace(/[\x00-\x1f\x7f]/g, ' ').trim().slice(0, 80) || 'Unnamed device';
  const now = new Date().toISOString();
  authTab(ss, DEVICES_TAB, ['tokenFingerprint', 'email', 'device', 'signedInAt', 'lastSeen'])
    .appendRow([sha256Hex(token), email, safeCell(device), now, now]);
  return { ok: true, token: token, email: email };
}

// Returns true when the token belongs to a device still in Devices whose email is still approved.
function deviceAllowed(token) {
  if (!/^[a-f0-9]{64}$/.test(String(token || ''))) return false;
  const fp = sha256Hex(token);
  const cache = CacheService.getScriptCache();
  if (cache.get('ok:' + fp)) return true;
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = authTab(ss, DEVICES_TAB, ['tokenFingerprint', 'email', 'device', 'signedInAt', 'lastSeen']);
  const last = sh.getLastRow();
  if (last < 2) return false;
  const rows = sh.getRange(2, 1, last - 1, 5).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) !== fp) continue;
    if (!isApproved(ss, String(rows[i][1]).trim().toLowerCase())) return false;
    cache.put('ok:' + fp, '1', AUTH_CACHE_SECONDS);
    const now = new Date().toISOString();
    if (String(rows[i][4]).slice(0, 10) !== now.slice(0, 10)) { // lastSeen is refreshed at most once a day
      const lock = LockService.getScriptLock();
      if (lock.tryLock(500)) {
        try { sh.getRange(i + 2, 5).setValues([[now]]); } catch (err) {} finally { lock.releaseLock(); }
      }
    }
    return true;
  }
  return false;
}

function signOut(token) {
  const fp = sha256Hex(token);
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = authTab(ss, DEVICES_TAB, ['tokenFingerprint', 'email', 'device', 'signedInAt', 'lastSeen']);
  const data = sh.getDataRange().getValues();
  for (let r = data.length - 1; r >= 1; r--) {
    if (String(data[r][0]) === fp) sh.deleteRow(r + 1);
  }
  CacheService.getScriptCache().remove('ok:' + fp);
  return { ok: true };
}

// v6: Google Sheets runs text starting with = + - @ as a formula. A leading apostrophe makes it plain
// text; Sheets hides the apostrophe and reads back the original. Real numbers and phone numbers stay as they are.
function safeCell(v) {
  if (typeof v !== 'string' || !v) return v;
  const c = v.charAt(0);
  if (c === '=' || c === "'") return "'" + v;
  if ((c === '+' || c === '-' || c === '@') && !/^[+-]?[\d\s.,]+$/.test(v)) return "'" + v;
  if (/^0\d+$/.test(v)) return "'" + v; // v9: digits starting with 0 (a UPI reference like 081936741918) stay text, so the 0 is kept
  return v;
}

// ── v7: bank SMS from the iPhone Shortcut ────────────────────
// Same reading rules as payParseSms in the app (PAY CORE). Keep the two in step.
function parseBankSms(text, acctLast) {
  const t = typeof text === 'string' ? text : '';
  if (!t.trim()) return { ok: false, reason: 'empty' };
  if (t.length > SMS_MAX) return { ok: false, reason: 'too-long' };
  if (!/\bcredited\b/i.test(t) || /\bdebited\b/i.test(t)) return { ok: false, reason: 'not-credit' };
  const want = String(acctLast || '').replace(/\D/g, '').slice(-4);
  const am = t.match(/A\/c\s*(?:no\.?)?\s*[X*]+(\d{3,6})/i);
  const acct = am ? am[1] : '';
  if (!want || !acct || acct.slice(-4) !== want) return { ok: false, reason: 'other-account' };
  const mm = t.match(/(?:INR|Rs\.?|₹)\s*([0-9][0-9,]{0,12}(?:\.\d{1,2})?)/i);
  const amount = mm ? Math.round(parseFloat(mm[1].replace(/,/g, '')) * 100) / 100 : 0;
  if (!(amount > 0) || amount > 10000000) return { ok: false, reason: 'no-amount' };
  let utr = '', payer = '';
  const um = t.match(/UPI\/P2[A-Z]\/(\d{12})\/([^\/\n]*)/i);
  if (um) { utr = um[1]; payer = um[2]; }
  else { const u2 = t.match(/(?:UPI|UTR|Ref(?:erence)?(?:\s*No\.?)?)[^\d\n]{0,12}(\d{12})\b/i); if (u2) utr = u2[1]; }
  if (!utr) return { ok: false, reason: 'no-utr' };
  payer = String(payer).replace(/[^A-Za-z0-9 .&-]/g, '').replace(/\s+/g, ' ').trim().slice(0, 30);
  let date = '', txnAt = '';
  const dm = t.match(/\b(\d{2})-(\d{2})-(\d{2}|\d{4}),?\s*(\d{2}):(\d{2})(?::(\d{2}))?/);
  if (dm) {
    const d = +dm[1], mo = +dm[2], y = dm[3].length === 2 ? 2000 + (+dm[3]) : +dm[3], h = +dm[4], mi = +dm[5], s = +(dm[6] || 0);
    const chk = new Date(Date.UTC(y, mo - 1, d));
    const p2 = n => ('0' + n).slice(-2);
    if (mo >= 1 && mo <= 12 && d >= 1 && chk.getUTCDate() === d && h < 24 && mi < 60 && s < 60) {
      date = y + '-' + p2(mo) + '-' + p2(d);
      txnAt = date + 'T' + p2(h) + ':' + p2(mi) + ':' + p2(s) + '+05:30';
    }
  }
  return { ok: true, amount: amount, acct: acct, utr: utr, payer: payer, date: date, txnAt: txnAt };
}

// Compares two texts without stopping at the first different character.
function sameSecret(a, b) {
  const x = sha256Hex('k:' + String(a)), y = sha256Hex('k:' + String(b));
  let d = 0;
  for (let i = 0; i < x.length; i++) d |= x.charCodeAt(i) ^ y.charCodeAt(i);
  return d === 0;
}

function smsIn(params) {
  const key = PropertiesService.getScriptProperties().getProperty('SMS_KEY');
  const given = String(params.key === undefined || params.key === null ? '' : params.key);
  if (!key || !given || !sameSecret(given, key)) return { error: 'Not allowed' };
  const text = String(params.text === undefined || params.text === null ? '' : params.text);
  if (text.length > SMS_MAX) return { error: 'SMS too long' };
  const r = parseBankSms(text, BIZ_ACCT_LAST);
  if (!r.ok) return { ok: true, ignored: r.reason };
  return withLock(function () {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = authTab(ss, BANK_TAB, BANK_HEADERS);
    const id = 'U' + r.utr;
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      if (ids.some(x => String(x[0]) === id)) return { ok: true, utr: r.utr, duplicate: true };
    }
    upsertRecords(BANK_TAB, [{ id: id, utr: r.utr, amount: r.amount, acct: r.acct, payer: r.payer, date: r.date,
      txnAt: r.txnAt || new Date().toISOString(), recAt: new Date().toISOString(), src: 'sms' }]);
    let notified = false;
    try { notified = payNotifyByEmail(ss, r.utr); } catch (err) { Logger.log('Payment email skipped: ' + err.message); } // v8: never loses the payment
    return { ok: true, utr: r.utr, amount: r.amount, notified: notified };
  });
}

// ── v8: PAY MATCH — same rules as PAY CORE in the app (payMatch and its helpers). Keep the two in step. ──
var PAY_PART_MAX = 199900;
function _payCents(x) { const n = parseFloat(x); return isFinite(n) ? Math.round(n * 100) : NaN; }
function _payTime(v) { const n = Date.parse(v || ''); return isFinite(n) ? n : NaN; }
function payCleanUtr(v) { const s = String(v == null ? '' : v).replace(/[\s-]/g, ''); return /^\d{12}$/.test(s) ? s : ''; }
// v9: rows saved before v9 lost the first 0 of a reference (081936741918 became 81936741918). The id (U + reference)
// kept it, so the full reference is read back from there. Same as payUtrFix in the app.
function payUtrFix(r) {
  if (!r || typeof r !== 'object') return r;
  const m = /^U(\d{12})$/.exec(String(r.id == null ? '' : r.id));
  if (!m || payCleanUtr(r.utr) === m[1]) return r;
  const d = String(r.utr == null ? '' : r.utr).trim().replace(/\.0+$/, '');
  if (!/^\d{1,11}$/.test(d) || ('000000000000' + d).slice(-12) !== m[1]) return r;
  return Object.assign({}, r, { utr: m[1] });
}
function _payRecMap(recs) { const m = {}; (recs || []).forEach(r => { const u = r && payCleanUtr(r.utr); if (u) m[u] = Object.assign(m[u] || {}, r); }); return m; }
function payParts(c) {
  if (!c || c.parts === undefined || c.parts === null) return [];
  const s = String(c.parts); if (!s || s.length > 200) return [];
  const xs = s.split('|').map(v => /^\d{1,7}(\.\d{1,2})?$/.test(v.trim()) ? _payCents(v) : NaN);
  if (xs.length < 2 || xs.some(x => !isFinite(x) || x <= 0 || x > PAY_PART_MAX)) return [];
  if (xs.reduce((a, b) => a + b, 0) !== _payCents(c.price)) return [];
  return xs.map(x => x / 100);
}
function _payCovered(c, got) {
  const parts = payParts(c).map(_payCents);
  if (!parts.length) return got.length > 0;
  if (got.some(a => a === _payCents(c.amount) || a === _payCents(c.price))) return true;
  const left = parts.slice(); got.forEach(a => { const i = left.indexOf(a); if (i >= 0) left.splice(i, 1); });
  return left.length === 0;
}
function _payWants(c, got, ac) {
  if (_payCovered(c, got)) return false;
  const parts = payParts(c).map(_payCents);
  if (!parts.length) return ac === _payCents(c.amount);
  if (!got.length && (ac === _payCents(c.amount) || ac === _payCents(c.price))) return true;
  const left = parts.slice(); got.forEach(a => { const i = left.indexOf(a); if (i >= 0) left.splice(i, 1); });
  return left.indexOf(ac) >= 0;
}
function payMatch(alerts, recs, claims) {
  const rm = _payRecMap(recs), out = [];
  const amt = {}; (alerts || []).forEach(a => { const u = a && payCleanUtr(a.utr); if (u) amt[u] = _payCents(a.amount); });
  const got = {};
  Object.keys(rm).forEach(u => { const r = rm[u]; if (!r.claimId) return; const v = (u in amt) ? amt[u] : _payCents(r.amount); (got[String(r.claimId)] = got[String(r.claimId)] || []).push(isFinite(v) ? v : -1); });
  (alerts || []).forEach(a => {
    const u = a && payCleanUtr(a.utr); if (!u) return;
    const r = rm[u]; if (r && (r.claimId || r.notSale || r.invId)) return;
    const ac = _payCents(a.amount), at = _payTime(a.txnAt || a.recAt);
    const cand = (claims || []).filter(c => c && c.id && c.status !== 'cancelled' && !c.invId && _payWants(c, got[String(c.id)] || [], ac)
      && (!isFinite(at) || !isFinite(_payTime(c.createdAt)) || (_payTime(c.createdAt) <= at + 600000 && at - _payTime(c.createdAt) < 30 * 86400000)));
    if (cand.length === 1) { const id = String(cand[0].id); out.push({ utr: u, claimId: id }); (got[id] = got[id] || []).push(ac); }
  });
  return out;
}

// ── v8: payment-received email ──
// Same wording as the app's payWaMsg / payWaPhone, with Indian digit grouping written out (no locale needed).
function _inr(n) {
  const c = Math.round(Math.abs(Number(n) || 0) * 100), r = String(Math.floor(c / 100)), p = ('0' + (c % 100)).slice(-2);
  const head = r.length > 3 ? r.slice(0, -3).replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' + r.slice(-3) : r;
  return '₹' + head + '.' + p;
}
function _dmy(d) { const m = String(d || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[3] + '-' + m[2] + '-' + m[1] : ''; }
function payWaPhone(v) {
  let t = String(v == null ? '' : v).slice(0, 200);
  const i = t.indexOf('+'); if (i >= 0) t = t.slice(i);
  const d = t.replace(/\D/g, '');
  return d.length >= 8 && d.length <= 15 && !/^0+$/.test(d) ? d : '';
}
function payWaMsg(amount, date, utrs) {
  const ref = (utrs || []).map(payCleanUtr).filter(Boolean).join(', ');
  return 'Payment of ' + _inr(amount) + ' received' + (date ? ' on ' + _dmy(date) : '') + (ref ? ', Ref ' + ref : '') + '. Thank you! Your bill will follow. - Vismaad Creations';
}
function _html(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function _approvedEmails(ss) {
  const sh = authTab(ss, ALLOWED_TAB, ['email', 'note']);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const out = [];
  sh.getRange(2, 1, last - 1, 1).getValues().forEach(r => { const e = cleanEmail(r[0]); if (e && out.indexOf(e) < 0) out.push(e); });
  return out;
}
// Sends one email when the payment with reference newUtr completes a waiting sale. Returns true when sent.
function payNotifyByEmail(ss, newUtr) {
  const claims = readSheet('PayClaims').rows, recs = readSheet('PayRecs').rows.map(payUtrFix), alerts = readSheet(BANK_TAB).rows.map(payUtrFix); // v9
  const rm = _payRecMap(recs), links = payMatch(alerts, recs, claims);
  const linkOf = {}; links.forEach(l => { linkOf[l.utr] = l.claimId; });
  if (rm[newUtr] && rm[newUtr].claimId) return false; // the app has already dealt with this payment
  const claimId = linkOf[newUtr]; if (!claimId) return false;
  const c = claims.find(x => String(x.id) === String(claimId));
  if (!c || c.status === 'cancelled' || c.invId || c.confirmedAt) return false;
  const byUtr = {}; alerts.forEach(a => { const u = payCleanUtr(a.utr); if (u) byUtr[u] = a; });
  const utrs = [];
  Object.keys(rm).forEach(u => { const r = rm[u]; if (String(r.claimId) === String(claimId) && !(r.notSale === true || r.notSale === 'true')) utrs.push(u); });
  links.forEach(l => { if (l.claimId === String(claimId) && utrs.indexOf(l.utr) < 0) utrs.push(l.utr); });
  const centsOf = u => byUtr[u] ? _payCents(byUtr[u].amount) : _payCents(rm[u] && rm[u].amount);
  const after = utrs.map(centsOf), before = utrs.filter(u => u !== newUtr).map(centsOf);
  if (!_payCovered(c, after) || _payCovered(c, before)) return false; // a part, or already complete before this one
  const to = _approvedEmails(ss);
  if (!to.length) return false;
  if (MailApp.getRemainingDailyQuota() < MAIL_KEEP_FOR_SIGNIN + to.length) return false;
  const total = after.reduce((s, x) => s + (isFinite(x) ? x : 0), 0) / 100;
  utrs.sort((a, b) => String((byUtr[a] || {}).txnAt).localeCompare(String((byUtr[b] || {}).txnAt)));
  const lastA = byUtr[newUtr] || {};
  const date = /^\d{4}-\d{2}-\d{2}/.test(String(lastA.txnAt || '')) ? String(lastA.txnAt).slice(0, 10) : '';
  const time = /T(\d{2}:\d{2})/.test(String(lastA.txnAt || '')) ? String(lastA.txnAt).match(/T(\d{2}:\d{2})/)[1] : '';
  const phone = payWaPhone(c.phone);
  const msg = payWaMsg(total, date, utrs);
  const wa = phone ? 'https://wa.me/' + phone + '?text=' + encodeURIComponent(msg) : '';
  const parts = payParts(c);
  const when = (date ? _dmy(date) : '') + (time ? ' ' + time : '');
  const facts = [
    'Received: ' + _inr(total) + (when ? ' on ' + when : ''),
    parts.length && utrs.length > 1 ? 'Paid in ' + utrs.length + ' payments: ' + utrs.map(u => _inr(centsOf(u) / 100)).join(' + ') : '',
    'Reference: ' + utrs.join(', '),
    'Customer WhatsApp: ' + (phone ? '+' + phone : 'not saved')
  ].filter(Boolean);
  const body = facts.join('\n') + '\n\n' + (wa ? 'Send the confirmation: ' + wa : 'No WhatsApp number was saved for this sale. Open the app to send the confirmation: ' + APP_URL)
    + '\n\nAfter sending, tap Already sent in the app so the other phone does not ask again.';
  const btn = 'display:inline-block;padding:12px 20px;border-radius:999px;background:#0071E3;color:#ffffff;text-decoration:none;font-weight:600;';
  const htmlBody = '<div style="font-family:-apple-system,Segoe UI,Arial,sans-serif;font-size:15px;color:#1c1c1e;line-height:1.5;">'
    + '<div style="font-size:13px;color:#636366;">Vismaad Creations</div>'
    + '<div style="font-size:28px;font-weight:700;margin:4px 0 8px;">' + _html(_inr(total)) + ' received</div>'
    + facts.slice(1).map(f => '<div>' + _html(f) + '</div>').join('') + (when ? '<div>' + _html('Time: ' + when) + '</div>' : '')
    + '<div style="margin:18px 0;">' + (wa ? '<a href="' + _html(wa) + '" style="' + btn + '">Send confirmation on WhatsApp</a>'
      : '<div style="margin-bottom:10px;">No WhatsApp number was saved for this sale.</div><a href="' + _html(APP_URL) + '" style="' + btn + '">Open the app</a>') + '</div>'
    + '<div style="font-size:13px;color:#636366;">After sending, tap Already sent in the app so the other phone does not ask again.</div></div>';
  MailApp.sendEmail({ to: to.join(','), subject: _inr(total) + ' received · Vismaad Creations', body: body, htmlBody: htmlBody, name: 'Vismaad Creations' });
  return true;
}

// ── v6: the catalogue route ──────────────────────────────────
function handleCatalogue(params, action) {
  if (params.sheetId !== CATALOGUE_SHEET_ID) return { error: 'This sheet cannot be opened here' };
  const sheetName = params.sheet || 'Catalogue';
  if (CATALOGUE_TABS.indexOf(sheetName) < 0) return { error: 'This tab cannot be opened here' };

  if (action === 'read') {
    const catSS = SpreadsheetApp.openById(CATALOGUE_SHEET_ID);
    let sh;
    try { sh = catSS.getSheetByName(sheetName); } catch (err) { sh = null; }
    if (!sh) return { rows: [] };
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return { rows: [] };
    const headers = data[0];
    const rows = data.slice(1).map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] !== undefined ? String(row[i]) : ''; });
      return obj;
    }).filter(row => Object.values(row).some(v => v !== ''));
    return { rows };
  }

  if (action === 'write') {
    if (!deviceAllowed(params.t)) return AUTH_REQUIRED;
    const payload = JSON.parse(params.data || '{}');
    return withLock(function () {
      const catSS = SpreadsheetApp.openById(CATALOGUE_SHEET_ID);
      let sh = catSS.getSheetByName(sheetName);
      if (!sh) sh = catSS.insertSheet(sheetName);

      const existing = sh.getDataRange().getValues();
      let headers = existing.length > 0 ? existing[0].map(String) : [];
      if (headers.length === 1 && headers[0] === '') headers = []; // an empty tab reads as one blank cell

      // Add any new keys from payload
      Object.keys(payload).forEach(k => { if (!headers.includes(k)) headers.push(k); });

      // Write headers row
      sh.getRange(1, 1, 1, headers.length).setValues([headers.map(safeCell)]);

      // Find existing row by id
      const allData = sh.getDataRange().getValues();
      const idIdx = headers.indexOf('id');
      let targetRow = -1;
      if (idIdx >= 0 && allData.length > 1) {
        for (let i = 1; i < allData.length; i++) {
          if (String(allData[i][idIdx]) === String(payload['id'])) {
            targetRow = i + 1; break;
          }
        }
      }

      const rowData = headers.map(h => safeCell(payload[h] !== undefined ? payload[h] : ''));
      if (targetRow > 0) {
        sh.getRange(targetRow, 1, 1, headers.length).setValues([rowData]);
      } else {
        sh.appendRow(rowData);
      }
      return { ok: true };
    });
  }

  return { error: 'Unknown action for catalogue sheet: ' + action };
}

// ── Entry point ──────────────────────────────────────────────
function doGet(e) {
  const params   = e.parameter || {};
  const action   = params.action;
  const callback = params.callback; // JSONP support
  let result;
  try {
    // Public: only these need no sign-in
    if (action === 'ping')              result = { ok: true, ts: Date.now() };
    else if (action === 'requestCode')  result = withLock(() => requestCode(params.email));
    else if (action === 'verifyCode')   result = withLock(() => verifyCode(params.email, params.code, params.device));
    else if (params.sheetId)            result = handleCatalogue(params, action); // v6: checked and limited inside
    else if (!Object.prototype.hasOwnProperty.call(params, 't')) {
      // An app version from before sign-in. No callback, so it times out and treats this as a failed sync.
      return ContentService.createTextOutput('// Please update the app. Sign-in is now required.')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    else if (!deviceAllowed(params.t))  result = AUTH_REQUIRED;
    else result = mainAction(action, params.sheet, params);
  } catch (err) {
    result = { error: err.message };
  }
  return jsonpResponse(result, callback);
}

// Everything below needs a signed-in device
function mainAction(action, sheet, params) {
  if (action === 'signOut')       return signOut(params.t);
  if (action === 'readAll')       return readAllSheets();                                        // v3
  if (action === 'archivePreGst') return withLock(() => archivePreGst(params.cutoff));           // v3 · v4 locked
  if (['read', 'write', 'writeBatch', 'delete', 'clearSheet'].indexOf(action) < 0) return { error: 'Unknown action: ' + action };
  if (!sheet || typeof sheet !== 'string' || sheet.length > 100) return { error: 'No sheet given' };
  if (isPrivateTab(sheet)) return { error: 'This tab cannot be used here' };
  if (action === 'read')       return readSheet(sheet);
  if (action === 'write')      return withLock(() => writeSheet(sheet, JSON.parse(params.data || '{}')));
  if (action === 'writeBatch') return withLock(() => writeBatch(sheet, JSON.parse(params.data || '[]'))); // v5
  if (action === 'delete')     return withLock(() => deleteRow(sheet, params.id));
  return withLock(() => clearSheet(sheet));
}

// ── JSONP / JSON response helper ─────────────────────────────
function jsonpResponse(data, callback) {
  const json = JSON.stringify(data);
  if (callback && /^[A-Za-z_$][\w$.]{0,80}$/.test(String(callback))) { // v6: a callback name only, never code
    return ContentService
      .createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    // v7: the iPhone Shortcut sends a form (action=smsIn&key=...&text=...), not JSON
    const form = (e && e.parameter) || {};
    if (form.action === 'smsIn') {
      return ContentService.createTextOutput(JSON.stringify(smsIn(form))).setMimeType(ContentService.MimeType.JSON);
    }
    const body   = JSON.parse(e.postData ? e.postData.contents : '{}');
    const action = body.action;
    const sheet  = body.sheet;

    let result;
    if (!deviceAllowed(body.t))                result = AUTH_REQUIRED;
    else if (isPrivateTab(sheet))              result = { error: 'This tab cannot be used here' };
    else if (!sheet || typeof sheet !== 'string') result = { error: 'No sheet given' };
    else if (action === 'write')               result = withLock(() => writeSheet(sheet, body.data));
    else if (action === 'writeBatch')          result = withLock(() => writeBatch(sheet, body.data)); // v5
    else if (action === 'delete')              result = withLock(() => deleteRow(sheet, body.id));
    else                                       result = { error: 'Unknown action' };

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── v3: Read ALL sheets in one payload ───────────────────────
// Response shape: { ok:true, sheets: { Invoices:[...], Inventory:[...], ... } }
// Each sheet's rows use the exact same serialization as action=read, so the
// client parses them identically. A sheet that errors returns [] rather than
// failing the whole payload.
function readAllSheets() {
  const sheets = {};
  ALL_SHEETS.forEach(name => {
    try { sheets[name] = readSheet(name).rows; }
    catch (err) { sheets[name] = []; }
  });
  return { ok: true, sheets: sheets };
}

// ── v3: Archive pre-GST rows ─────────────────────────────────
// Moves Invoices rows with invDate < cutoff to InvoicesArchive, and CreditNotes rows
// with cnDate < cutoff to CreditNotesArchive (cutoff = GST era start, YYYY-MM-DD).
// Moved row ids are appended to DeletedIds so every client purges its local copies
// on next sync. Returns { ok, invoices:n, creditNotes:n, ids:[...] }.
function archivePreGst(cutoff) {
  cutoff = String(cutoff || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(cutoff)) return { error: 'Invalid or missing cutoff date (expected YYYY-MM-DD)' };

  const ss = SpreadsheetApp.openById(SHEET_ID);
  const movedIds = [];
  const nInv = moveOldRows(ss, 'Invoices',    'InvoicesArchive',    'invDate', cutoff, movedIds);
  const nCN  = moveOldRows(ss, 'CreditNotes', 'CreditNotesArchive', 'cnDate',  cutoff, movedIds);

  // Tombstone moved ids in DeletedIds (batch append — one setValues call)
  if (movedIds.length) {
    const del = getOrCreateSheet(ss, 'DeletedIds');
    if (del.getLastRow() === 0) del.appendRow(['id', 'deletedAt']);
    const now = new Date().toISOString();
    const rows = movedIds.map(id => [id, now]);
    del.getRange(del.getLastRow() + 1, 1, rows.length, 2).setValues(rows);
  }

  return { ok: true, invoices: nInv, creditNotes: nCN, ids: movedIds };
}

// Move rows whose dateField < cutoff from srcName to dstName (bottom-up so row
// indices stay valid). Rows with an empty/unparseable date are NOT moved.
function moveOldRows(ss, srcName, dstName, dateField, cutoff, movedIds) {
  const src = ss.getSheetByName(srcName);
  if (!src) return 0;
  const data = src.getDataRange().getValues();
  if (data.length < 2) return 0;

  const headers = data[0].map(String);
  const dIdx  = headers.indexOf(dateField);
  const idIdx = headers.indexOf('id');
  if (dIdx < 0) return 0;

  const dst = getOrCreateSheet(ss, dstName);
  if (dst.getLastRow() === 0) dst.appendRow(headers);

  let moved = 0;
  for (let r = data.length - 1; r >= 1; r--) {
    const ymd = toYMD(data[r][dIdx]);
    if (ymd && ymd < cutoff) {
      dst.appendRow(data[r].map(safeCell));
      if (idIdx >= 0 && data[r][idIdx] !== '' && data[r][idIdx] !== null && data[r][idIdx] !== undefined) {
        movedIds.push(String(data[r][idIdx]));
      }
      src.deleteRow(r + 1);
      moved++;
    }
  }
  return moved;
}

// Normalize a cell value (Date object or string) to 'YYYY-MM-DD' for comparison.
// Sheets auto-converts date-looking text to Date objects, so both forms occur.
function toYMD(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const s = String(v || '').trim();
  if (!s) return '';
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  const d = new Date(s);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// ── Read all rows from a sheet ───────────────────────────────
function readSheet(sheetName) {
  const ss   = SpreadsheetApp.openById(SHEET_ID);
  const sh   = getOrCreateSheet(ss, sheetName);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return { rows: [] };

  const headers = data[0];
  const STRIP_FROM_INVOICES = ['html','logoB64','bizAddress','bizPhone','bizEmail'];

  const rows = data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      if (sheetName === 'Invoices' && STRIP_FROM_INVOICES.includes(String(h))) return;
      obj[h] = row[i] === null || row[i] === undefined ? '' : String(row[i]);
    });
    return obj;
  }).filter(row => Object.values(row).some(v => v !== ''));
  return { rows };
}

// ── Write / upsert a row (matched on 'id' or 'prodNo') ───────
// v4: always called inside withLock(). v5: thin wrapper over upsertRecords (same result shape).
function writeSheet(sheetName, dataObj) {
  if (!dataObj) return { error: 'No data provided' };
  const res = upsertRecords(sheetName, [dataObj]);
  return res.results[0];
}

// ── v5: write many records to one sheet in one call ──────────
// Returns { ok:true, results:[{ok:true, action:'updated'|'inserted'}, ...] } in the order sent.
function writeBatch(sheetName, records) {
  if (!Array.isArray(records) || !records.length) return { error: 'No data provided' };
  return upsertRecords(sheetName, records);
}

// v5: reads only row 1 (headers) and the key column, never the whole sheet. Upsert rule is the same
// as v4: the key is 'id' when the sheet has that column, otherwise 'prodNo'; the FIRST row whose key
// matches is overwritten, otherwise a new row is added at the bottom.
function upsertRecords(sheetName, records) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = getOrCreateSheet(ss, sheetName);

  const lastCol = sh.getLastColumn();
  let lastRow   = sh.getLastRow();
  const oldHeaders = (lastRow > 0 && lastCol > 0) ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  const headers = oldHeaders.slice();
  records.forEach(rec => { Object.keys(rec || {}).forEach(k => { if (!headers.includes(k)) headers.push(k); }); });

  if (lastRow === 0 || headers.length !== oldHeaders.length || headers.join() !== oldHeaders.join()) {
    if (headers.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
    sh.getRange(1, 1, 1, headers.length).setValues([headers.map(safeCell)]);
    if (lastRow === 0) lastRow = 1;
  }

  // Timestamp columns as plain text from here on (done once per sheet layout, remembered in script properties)
  const tsCols = headers.map((h, i) => TS_COL.test(h) ? i : -1).filter(i => i >= 0);
  if (tsCols.length) {
    const props = PropertiesService.getScriptProperties();
    const sig = tsCols.join(',') + '|' + sh.getMaxRows();
    if (props.getProperty('tsfmt:' + sheetName) !== sig) {
      const maxRows = sh.getMaxRows();
      if (maxRows > 1) tsCols.forEach(i => sh.getRange(2, i + 1, maxRows - 1, 1).setNumberFormat('@'));
      props.setProperty('tsfmt:' + sheetName, sig);
    }
  }

  const idCol     = headers.indexOf('id');
  const prodNoCol = headers.indexOf('prodNo');
  const keyCol    = idCol >= 0 ? idCol : prodNoCol;

  // key -> first matching row number
  const keyRow = {};
  if (keyCol >= 0 && lastRow > 1 && keyCol < oldHeaders.length) {
    const keys = sh.getRange(2, keyCol + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      const k = String(keys[i][0]);
      if (k !== '' && !(k in keyRow)) keyRow[k] = i + 2;
    }
  }

  const results = [];
  records.forEach(rec => {
    if (!rec) { results.push({ error: 'Empty record' }); return; }
    const rowValues = headers.map(h => {
      const v = rec[h];
      if (v === undefined || v === null) return '';
      if (typeof v === 'object') return safeCell(JSON.stringify(v));
      return safeCell(v); // v6
    });
    const keyVal = idCol >= 0 ? rec.id : rec.prodNo;
    const k = (keyCol >= 0 && keyVal !== undefined && keyVal !== null) ? String(keyVal) : null;
    if (k !== null && keyRow[k]) {
      sh.getRange(keyRow[k], 1, 1, rowValues.length).setValues([rowValues]);
      results.push({ ok: true, action: 'updated' });
    } else {
      lastRow++;
      if (lastRow > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50); // appendRow grew the grid by itself; getRange does not
      sh.getRange(lastRow, 1, 1, rowValues.length).setValues([rowValues]);
      if (k !== null && k !== '') keyRow[k] = lastRow;
      results.push({ ok: true, action: 'inserted' });
    }
  });
  return { ok: true, results: results };
}

// ── Delete a row ──────────────────────────────────────────────
// v4: matches 'id', or 'prodNo' when the sheet has no 'id' column (Inventory). Deletes EVERY
// matching row, so any duplicate left by pre-v4 overlapping writes is removed too.
function deleteRow(sheetName, id) {
  if (!id) return { error: 'No id' };
  const ss      = SpreadsheetApp.openById(SHEET_ID);
  const sh      = getOrCreateSheet(ss, sheetName);
  const allData = sh.getDataRange().getValues();
  if (allData.length < 2) return { error: 'Empty' };

  const headers = allData[0].map(String);
  let keyCol    = headers.indexOf('id');
  if (keyCol < 0) keyCol = headers.indexOf('prodNo');
  if (keyCol < 0) return { error: 'No id or prodNo column' };

  let removed = 0;
  for (let r = allData.length - 1; r >= 1; r--) {
    if (String(allData[r][keyCol]) === String(id)) {
      sh.deleteRow(r + 1);
      removed++;
    }
  }
  return removed ? { ok: true, removed: removed } : { error: 'Not found' };
}

// ── Clear all data rows from a sheet (keep header) ───────────
function clearSheet(sheetName) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = getOrCreateSheet(ss, sheetName);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) sh.deleteRows(2, lastRow - 1);
  return { ok: true, cleared: sheetName };
}

// ── Helper ────────────────────────────────────────────────────
function getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
