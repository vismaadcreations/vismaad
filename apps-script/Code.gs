// Vismaad Creations — Google Apps Script Backend (CORS-safe version)
// v22 - SUPPLIER'S ACCOUNT PAGE (for app v15.81.0). Public GET action sup&k= : k is <supplier id>.<16 characters>, signed like the
//      other links (kind s), refused before any sheet is opened when wrong. It answers only that supplier's dropship suits: day,
//      customer's first name, suit, pieces, the supplier's own cost, shipping, days paid, tracking number. Never the selling price,
//      profit, bill number, phone, address or another supplier. Same figures as the Dropship Report (_dsRows in the app).
//      SETUP: none. Merging to main deploys it.
// v21 - A SAVE NEVER WIPES A NEWER BILL (for app v15.73.0). write and writeBatch take an optional base (writeBatch: bases, a
//      list in the same order): the change time of the bill this device started from. When the Invoices row was changed after
//      that, nothing is written for that bill; the answer is { error: 'conflict', conflict: true, row: <the row now> } and the
//      app puts the two together and saves again. Checked inside the write lock. No base = as before (older app versions).
//      SETUP: none. Merging to main deploys it.
// v20.1 - track: a parcel India Post has not scanned yet comes as booked 01-Jan-2001 at "INDIA"; both are now left out, so
//      the page shows the expected dates. A bill sent before trkPlan existed starts in Patiala when all its suits are own
//      stock. SETUP: none. Merging to main deploys it.
// v20 - JOURNEY MAP AND EXPECTED DAYS (for app v15.65.0, tracking page v1.3.0). track also answers, for each parcel, start
//      (town it leaves from) and days (first and last expected day), both from column trkPlan of Invoices, and pin: the
//      first four digits of the customer's PIN, enough for a town on the map. The whole PIN is never sent.
//      SETUP: none. Merging to main deploys it.
// v19 - TRACKING LINK BY NAME (for app v15.50.0). track&k= also takes a customer's name, harpreet or harpreet2, kept in
//      column trkName of Invoices as n-harpreet2. A name can be guessed: the owner was told, and chose that it shows the
//      same as a signed link and never closes. A name found on two bills is refused. Signed links already sent work as
//      before; coupons never open by name.
//      SETUP: none. Merging to main deploys it.
// v18 - SIGN-IN AND ONE TIDY-UP (for app v15.19.0). (1) A sign-in code belongs to the device that asked for it (rid), so
//      wrong tries from elsewhere cannot use it up, and nobody can block an email for an hour with wrong codes. (2) tidyOnce:
//      with the first sync, one time only, the night-printing email is switched off, the empty StitchCache tab goes,
//      sign-ins last used before 9-Dec-2026 go (they can sign in again with a code) and 11 in-stock suits join the
//      customer catalogue. SETUP: none. Merging to main deploys it.
// v17.1 - UNREADABLE TAB = ERROR (for app v15.17.0). readAll and changes answer with an error naming the tab when a tab
//      cannot be read. It used to come back empty and the quick sync then skipped that tab's changes until the next day.
//      SETUP: none. Merging to main deploys it.
// v17 - INTEREST IN EACH SUIT (for app v15.14.0, catalogue v2.1.0). catHit also takes p=<suit number> with view (3D) and
//      buy (Buy Now) and adds 1 to that suit's count for the day (Script Property CATS_<yyyy-mm-dd>, at most 250 suits a
//      day, each count stops at 3000; days older than 62 are removed). Still nothing about the visitor. New signed-in
//      action catSuits: each suit's views and Buy Now taps over the last 62 days. SETUP: none. Merging to main deploys it.
// v16 - CHANGES-ONLY READS (for app v15.13.0). (1) Every row saved through upsertRecords (all app saves, POST saves and
//      bank SMS) gets the sheet's own time in column srvUpdatedAt (kept as text; whatever a device sends is replaced).
//      (2) readAll takes an optional since (ISO time): then only rows saved after it are returned, except Settings,
//      PopupState and DeletedIds, which always come whole. It also answers now (the sheet's time) and delta. A bad or
//      future since is ignored, so the whole sheet comes back. (3) New signed-in action changes&tabs=A,B,C[&since=]:
//      the same for up to 20 named tabs in one call (the app used 12 separate reads). Sign-in tabs are refused, names
//      must be plain words. Rows typed into the sheet by hand have no sheet time: the app's daily full read picks them up.
//      SETUP: none. Merging to main deploys it.
// v15 - WEEKLY BACKUP OF THE WHOLE SHEET (for app v15.12.0). Every Sunday about 3 am (India) every tab of the main sheet is
//      copied into a backup spreadsheet in the owner's Google Drive, named "Vismaad backup dd-Mon-yyyy hh:mm". 8 copies
//      are kept: after the 8th, the oldest copy is written over, so Drive never fills up. Each copy is checked (same tabs,
//      same rows and columns) before it counts. Failure = email to the owner (unless the day's email allowance is nearly
//      used). Signed-in devices: backupStatus (turns the Sunday timer on once; last backup, copies, last problem; never file
//      ids) and backupNow (a second tap within 10 minutes makes no new copy). Uses only permissions the project already
//      has (spreadsheets, timers, mail), so no new Allow is needed. State in Script Properties BACKUP_STATE.
//      SETUP: none (the app turns the timer on). Merging to main deploys it. Fallback: run setupBackup in the editor.
// v14.1 - CLEAN-UP (for app v15.11.0). The clearSheet action (empty a whole tab) is gone; nothing used it.
//      SETUP: none. Merging to main deploys it.
// v14 - WIDGET "INDIA POST UPDATED" (for app v15.8.0). ipUpdated is now a day (its start in India). While any undelivered
//      parcel was left out of the newest update it is the oldest such parcel's day, or blank if none was ever tracked,
//      so the widget no longer says "updated today" then. SETUP: none. Merging to main deploys it.
// v13.1 - gift also answers how many days the coupon lasts (special coupons: 30, 60 or 90), for app v15.3.0.
// v13 - CUSTOMER LINKS (for app v15.2.0). Public GET actions track&k= (tracking page) and gift&k= (scratch card). k is
//      <bill or coupon id>.<16 characters>, signed with a secret kept in Script Properties (LINK_SECRET), so a link cannot
//      be guessed and a wrong one is refused before any sheet is opened. They answer first name, parcel and coupon facts
//      only: never phone, address, bill number, prices or postage. linkKey (signed-in devices only) gives the app the
//      secret so it can write the links; it is made once. SETUP: none. Merging to main deploys it.
// v12 - CATALOGUE COUNTS (for app v14.98.0). Public GET action catHit&k=open|view|buy adds 1 to today's number for the customer
//      catalogue; catCounts (signed-in devices only) reads the last 62 days. Nothing about the visitor is received or
//      kept, each number stops at 3000 a day, and no sheet is touched. SETUP: none. Merging to main deploys it.
// v11 - WIDGET REDESIGN (for app v14.95.0). The widget link also answers: sales yesterday, sales for each of the last
//      7 days, this month so far and the same days of last month, sales waiting for the bank (count, oldest in days)
//      and when India Post results were last brought in. Still numbers only. SETUP: none. Merging to main deploys it.
// v10.1 - WIDGET "TO SEND" = LAST 7 DAYS. It counted every bill since 01-Jun-2026 with no tracking number (46),
//      mostly old bills that will never get one. Now only bills dated today and the 6 days before count. The app's
//      Home Pending Orders list is unchanged. SETUP: none. Merging to main deploys it.
// v10 - IPHONE WIDGET (for app v14.94.0). (1) New GET action widget&k=<widget key>: answers ONLY four sets of numbers
//      for the iPhone home-screen widget (Scriptable): today's sales (bills, total), money received but not billed
//      (count, total), parcels to send (no tracking number) and India Post parcels not delivered. Never names, phone
//      numbers, addresses, bill numbers or references. (2) The widget key is made, checked and switched off from the
//      app by a signed-in device (actions widgetKey, widgetStatus, widgetOff). Only its fingerprint is kept, in Script
//      Properties (WIDGET_KEY_FP); a new key switches the old one off. The key cannot read or change any sheet.
//      SETUP: none. Merging to main deploys it.
// v9 - UPI REFERENCE STARTING WITH 0 (for app v14.92.0). Google Sheets stored a reference like 012345678901 as the
//      number 12345678901, so the payment was never matched and no email was sent. (1) Text made only of digits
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
// v18: rid = 32 random characters made by the device that asks. The code is kept under it, so only that device can use the
// code or use up its tries. An app from before v15.19.0 sends none and shares one slot, as before.
function codeKey(email, rid) {
  const r = String(rid === undefined || rid === null ? '' : rid);
  return 'code:' + sha256Hex(email) + (/^[a-f0-9]{32}$/.test(r) ? ':' + r : '');
}

function requestCode(rawEmail, rid) {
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
  cache.put(codeKey(email, rid), JSON.stringify({ h: sha256Hex(salt + ':' + code), s: salt, tries: 0 }), CODE_LIFE_SECONDS);
  return { ok: true };
}

function verifyCode(rawEmail, rawCode, rawDevice, rid) {
  const WRONG = { error: 'That code is wrong or has expired. Please check it or ask for a new one.' };
  const email = cleanEmail(rawEmail);
  if (!email) return WRONG;
  const cache = CacheService.getScriptCache();
  const key = codeKey(email, rid); // v18: no hour-long block any more. 5 codes an hour with 5 tries each = 25 guesses in a million.
  const code = String(rawCode === undefined || rawCode === null ? '' : rawCode).trim();
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let stored = null;
  try { stored = JSON.parse(cache.get(key) || 'null'); } catch (err) { stored = null; }
  const good = stored && /^\d{6}$/.test(code) && sha256Hex(stored.s + ':' + code) === stored.h && isApproved(ss, email);
  if (!good) {
    if (stored) {
      stored.tries = (stored.tries || 0) + 1;
      if (stored.tries >= CODE_MAX_TRIES) cache.remove(key);
      else cache.put(key, JSON.stringify(stored), CODE_LIFE_SECONDS);
    }
    return WRONG;
  }
  cache.remove(key);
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
  if (/^0\d+$/.test(v)) return "'" + v; // v9: digits starting with 0 (a UPI reference like 012345678901) stay text, so the 0 is kept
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
// v9: rows saved before v9 lost the first 0 of a reference (012345678901 became 12345678901). The id (U + reference)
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

// ── v10: IPHONE WIDGET ───────────────────────────────────────
// The widget key is its own secret: it only opens widgetSummary. Only its fingerprint is stored.
const WIDGET_PROP = 'WIDGET_KEY_FP';
const WIDGET_PENDING_FROM = '2026-06-01';   // same cut-off as Pending Orders on the app's Home
const WIDGET_SEND_DAYS = 7;                 // v10.1: To send counts bills from today and the 6 days before
function _wDaysBefore(ymd, n) { const d = new Date(ymd + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() - n); return d.toISOString().slice(0, 10); }
const WIDGET_IP_RE = /^[A-Z]{2}\d{9}IN$/;
function _widgetFp(k) { return sha256Hex('widget:' + k); }
function widgetNewKey() {
  const key = newKeyText();
  PropertiesService.getScriptProperties().setProperty(WIDGET_PROP, _widgetFp(key));
  return { ok: true, key: key };
}
function widgetSwitchOff() {
  PropertiesService.getScriptProperties().deleteProperty(WIDGET_PROP);
  return { ok: true, on: false };
}
function widgetAllowed(k) {
  if (typeof k !== 'string' || !/^[a-f0-9]{48}$/.test(k)) return false;
  const fp = PropertiesService.getScriptProperties().getProperty(WIDGET_PROP);
  return !!fp && sameSecret(_widgetFp(k), fp);
}
function widgetSummary(k) {
  if (!widgetAllowed(k)) return { error: 'Not allowed' };
  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  const n = widgetNumbers(widgetData(), today);
  return { ok: true, date: today, at: new Date().toISOString(), sales: n.sales, toBill: n.toBill, toSend: n.toSend, ipPending: n.ipPending,
    yday: n.yday, days: n.days, month: n.month, prevMonth: n.prevMonth, waiting: n.waiting, ipUpdated: n.ipUpdated }; // v11
}
// Rows of one tab as objects. Dates in invDate become yyyy-MM-dd. A missing tab is empty.
function _widgetRows(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const h = data[0].map(String);
  return data.slice(1).map(r => {
    const o = {};
    h.forEach((k, i) => { const v = r[i]; o[k] = v === null || v === undefined ? '' : (v instanceof Date ? (k === 'invDate' ? toYMD(v) : v.toISOString()) : String(v)); });
    return o;
  });
}
function widgetData() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const d = {};
  ['Invoices', 'DeletedIds', 'Tracking', 'PayClaims', 'PayRecs', 'BankAlerts'].forEach(n => { d[n] = _widgetRows(ss, n); });
  d.Invoices.forEach(inv => { inv.invDate = toYMD(inv.invDate); });
  d.PayRecs = d.PayRecs.map(payUtrFix); d.BankAlerts = d.BankAlerts.map(payUtrFix);
  return d;
}
function _wCents(v) { const n = parseFloat(v); return isFinite(n) && n > 0 && n <= 10000000 ? Math.round((n + 1e-9) * 100) : 0; }
function _wTrue(v) { return v === true || v === 'true' || v === 'TRUE'; }
// Same rules as the app: sales = bills dated today that are not cancelled or returned; to bill = "Received, not billed"
// on the Payments page (PAY CORE payView), plus bank credits the app would link to a waiting sale; to send = the
// "No Tracking" group of Pending Orders; India Post = vcIpPending.
function widgetNumbers(d, today) {
  const gone = {}; (d.DeletedIds || []).forEach(r => { if (r && r.id !== '') gone[String(r.id)] = 1; });
  const invs = (d.Invoices || []).filter(i => i && String(i.id || '') !== '' && !gone[String(i.id)] && !i.deletedAt);
  const active = invs.filter(i => (String(i.invoiceStatus || '').trim() || 'Active') === 'Active');
  // 1. today's sales
  const sold = active.filter(i => String(i.invDate || '').slice(0, 10) === today);
  const sales = { n: sold.length, amt: sold.reduce((s, i) => s + _wCents(i.grandTotal), 0) / 100 };
  // 2. received, not billed
  const claims = (d.PayClaims || []).filter(c => c && String(c.id || '') !== '');
  const recs = d.PayRecs || [], alerts = d.BankAlerts || [];
  const rm = {}, link = {}; // like _payRecMap, but hand-added payments (M + digits) count too, as in the app (payRecKey)
  recs.forEach(r => { const s = String(r && r.utr == null ? '' : r && r.utr); const u = payCleanUtr(s) || (/^M\d{8,20}$/.test(s) ? s : ''); if (u) rm[u] = Object.assign(rm[u] || {}, r); });
  payMatch(alerts, recs, claims).forEach(l => { link[l.utr] = l.claimId; });
  const pays = {};
  alerts.forEach(a => { const u = a && payCleanUtr(a.utr); if (u) pays[u] = { utr: u, amount: _wCents(a.amount) }; });
  Object.keys(rm).forEach(u => { if (!pays[u] && _wCents(rm[u].amount) > 0) pays[u] = { utr: u, amount: _wCents(rm[u].amount) }; });
  const known = {}; claims.forEach(c => { known[String(c.id)] = c; });
  const byClaim = {};
  let billN = 0, billC = 0;
  Object.keys(pays).forEach(u => {
    const r = rm[u] || {}, p = pays[u];
    if (_wTrue(r.notSale)) return;
    const cid = String(r.claimId || link[u] || '');
    if (cid && known[cid]) { (byClaim[cid] = byClaim[cid] || []).push(p); return; }
    if (r.invId) return;
    billN++; billC += p.amount;
  });
  claims.forEach(c => {
    const ps = byClaim[String(c.id)] || [];
    if (c.invId) return;
    if (c.status === 'cancelled' && !ps.length) return;
    const got = ps.map(p => p.amount);
    if (payParts(c).length && !c.paidMark && !_payCovered(c, got)) return;      // split sale, not all parts in
    if (!ps.length && !c.paidMark) return;                                       // still waiting for the bank
    if (!payParts(c).length && ps.length && !c.paidMark && !_wTrue(c.partsDone)) { // paid in parts, not all in yet
      const want = _wCents(c.amount) + _wCents(c.cash), sum = got.reduce((s, x) => s + x, 0);
      if (want && sum < want - 1000) return;
    }
    if (ps.some(p => (rm[p.utr] || {}).invId)) return;
    billN++; billC += ps.length ? got.reduce((s, x) => s + x, 0) : (c.paidMark && _wCents(c.cash) && !ps.length ? _wCents(c.amount) + _wCents(c.cash) : _wCents(c.amount));
  });
  // 3. parcels to send
  const toSend = active.filter(i => {
    if (_wTrue(i.deliveredManual) || _wTrue(i.isShipped) || i.status === 'Shipped') return false;
    if (i.dispatchMethod === 'hand' || i.dispatchMethod === 'walkin') return false;
    if (String(i.invDate || '') < WIDGET_PENDING_FROM) return false;
    if (String(i.invDate || '') < _wDaysBefore(today, WIDGET_SEND_DAYS - 1)) return false; // v10.1: older ones stay on Home's Pending Orders
    return !String(i.tracking || '').split(',').some(t => t.trim());
  }).length;
  // 4. India Post parcels not delivered
  const st = {}; (d.Tracking || []).forEach(t => { if (t && t.id) st[String(t.id).trim().toUpperCase()] = String(t.status || ''); });
  const seen = {};
  active.forEach(i => {
    if (_wTrue(i.deliveredManual)) return;
    String(i.tracking || '').split(',').forEach(t => {
      t = t.trim().toUpperCase();
      if (!WIDGET_IP_RE.test(t) || seen[t]) return;
      seen[t] = /^\s*delivered\s*$/i.test(st[t] || '') ? 2 : 1;
    });
  });
  const ipPending = Object.keys(seen).filter(t => seen[t] === 1).length;
  // v11: 5. sales by day (today and the 6 days before), yesterday, this month so far, the same days of last month
  const sumOf = (from, to) => { const xs = active.filter(i => { const d = String(i.invDate || '').slice(0, 10); return d >= from && d <= to; }); return { n: xs.length, amt: xs.reduce((s, i) => s + _wCents(i.grandTotal), 0) / 100 }; };
  const days = [];
  for (let k = 6; k >= 0; k--) { const dd = _wDaysBefore(today, k); days.push({ d: dd, amt: sumOf(dd, dd).amt }); }
  const yday = sumOf(_wDaysBefore(today, 1), _wDaysBefore(today, 1));
  const y = +today.slice(0, 4), m = +today.slice(5, 7), dnum = +today.slice(8, 10);
  const py = m === 1 ? y - 1 : y, pm = m === 1 ? 12 : m - 1;
  const pmLast = new Date(Date.UTC(py, pm, 0)).getUTCDate();
  const p2 = v => ('0' + v).slice(-2);
  const month = sumOf(today.slice(0, 8) + '01', today);
  const prevMonth = sumOf(py + '-' + p2(pm) + '-01', py + '-' + p2(pm) + '-' + p2(Math.min(dnum, pmLast)));
  // 6. waiting for the bank: a sale with a QR, not cancelled, not billed, not marked paid, and its money (all parts) not in yet
  let wN = 0, wOld = 0;
  const todayMs = Date.parse(today + 'T12:00:00Z');
  claims.forEach(c => {
    if (c.status === 'cancelled' || c.invId || c.paidMark) return;
    const got = (byClaim[String(c.id)] || []).map(p => p.amount);
    if (got.length && payParts(c).length && _payCovered(c, got)) return;
    if (got.length && !payParts(c).length) { // paid in parts with no split QR: waiting only while short (as in toBill above)
      const want = _wCents(c.amount) + _wCents(c.cash), sum = got.reduce((s, x) => s + x, 0);
      if (_wTrue(c.partsDone) || !want || sum >= want - 1000) return;
    }
    wN++;
    const t = Date.parse(c.createdAt || '');
    if (isFinite(t)) wOld = Math.max(wOld, Math.max(0, Math.floor((todayMs - t) / 86400000)));
  });
  // 7. when India Post results were last brought in; v14: held back by undelivered parcels left out (vcIpBehind in the app)
  let ipUpdated = '';
  (d.Tracking || []).forEach(t => {
    if (!t || !WIDGET_IP_RE.test(String(t.id || '').trim().toUpperCase()) || t.source === 'track123') return;
    const u = String(t.updatedAt || ''); if (u > ipUpdated && isFinite(Date.parse(u))) ipUpdated = u;
  });
  const istDay = v => { const t = Date.parse(v || ''); return isFinite(t) ? new Date(t + 330 * 60000).toISOString().slice(0, 10) : ''; };
  const last = istDay(ipUpdated);
  if (last) {
    const upd = {}, sent = {};
    (d.Tracking || []).forEach(t => { if (t && t.id) upd[String(t.id).trim().toUpperCase()] = istDay(t.updatedAt); });
    active.forEach(i => {
      if (_wTrue(i.deliveredManual)) return;
      const on = [String(i.invDate || '').slice(0, 10), toYMD(i.dispatchDate)].sort().pop();
      String(i.tracking || '').split(',').forEach(t => { t = t.trim().toUpperCase(); if (!(sent[t] >= on)) sent[t] = on; });
    });
    const behind = Object.keys(seen).filter(t => seen[t] === 1 && (upd[t] || sent[t]) < last);
    const day = behind.length ? behind.map(t => upd[t]).filter(Boolean).sort()[0] : last;
    ipUpdated = day ? new Date(day + 'T00:00:00+05:30').toISOString() : '';
  }
  return { sales: sales, toBill: { n: billN, amt: billC / 100 }, toSend: toSend, ipPending: ipPending,
    yday: yday, days: days, month: month, prevMonth: prevMonth, waiting: { n: wN, oldestDays: wOld }, ipUpdated: ipUpdated };
}

// ── v6: the catalogue route ──────────────────────────────────
// Adds or updates one row of the customer catalogue, matched on id. Call inside withLock.
function catWriteRow(sheetName, payload) {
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
}

// ── v18: ONE TIDY-UP (owner's review list, 23-Dec-2026) ──────
// Runs with the first sync after the deploy, then never again: finished steps are kept in Script Property TIDY_V18.
// A step that fails is tried again on later syncs, 5 times at most. It never stops or changes the sync itself.
const TIDY_PROP = 'TIDY_V18';
const TIDY_DEVICE_CUTOFF = '2026-12-09T00:00:00+05:30'; // sign-ins last used before this are removed
const TIDY_CATALOGUE_ADD = ['253', '268', '269', '274', '277', '282', '292', '296', '298', '300', '307'];
const TIDY_STEPS = {
  nightEmail: () => {
    ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'nightPrintEmail') ScriptApp.deleteTrigger(t); });
  },
  stitchTab: () => {
    const ss = SpreadsheetApp.openById(SHEET_ID), sh = ss.getSheetByName('StitchCache');
    if (sh && sh.getLastRow() <= 1) ss.deleteSheet(sh); // only while it holds no rows
  },
  oldDevices: token => {
    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(DEVICES_TAB); if (!sh) return;
    const rows = sh.getDataRange().getValues(), me = sha256Hex(String(token || '')), cut = new Date(TIDY_DEVICE_CUTOFF).getTime();
    for (let r = rows.length - 1; r >= 1; r--) {
      const seen = new Date(rows[r][4]).getTime();
      if (String(rows[r][0]) === me || !(seen > 0) || seen >= cut) continue;
      sh.deleteRow(r + 1);
      CacheService.getScriptCache().remove('ok:' + String(rows[r][0]));
    }
  },
  catalogue: () => {
    const num = v => String(parseInt(v, 10) || '');
    const cat = SpreadsheetApp.openById(CATALOGUE_SHEET_ID).getSheetByName('Catalogue');
    const vals = cat ? cat.getDataRange().getValues() : [[]], idAt = vals[0].map(String).indexOf('id');
    if (idAt < 0) throw new Error('The catalogue has no id column');
    const have = {}; vals.slice(1).forEach(r => { have[num(r[idAt])] = true; });
    const best = {};
    readSheet('Inventory').rows.forEach(p => {
      const n = num(p.prodNo); if (TIDY_CATALOGUE_ADD.indexOf(n) < 0) return;
      if (!best[n] || (Date.parse(p.updatedAt) || 0) > (Date.parse(best[n].updatedAt) || 0)) best[n] = p;
    });
    TIDY_CATALOGUE_ADD.forEach(n => {
      const p = best[n], colours = p && String(p.variants || '').trim();
      if (!p || have[n] || !(parseInt(p.qty, 10) > 0) || !p.name || (colours && colours !== '[]')) return; // colours: only the app can build that row
      catWriteRow('Catalogue', { id: n, prodNo: parseInt(n, 10), name: p.name, fabric: p.fabric || '', sellPrice: parseFloat(p.sellPrice) || 0,
        inStock: '1', reelUrl: p.reelUrl || '', variants: '[]', updatedAt: new Date().toISOString() });
    });
  }
};
function tidyOnce(token) {
  try {
    const props = PropertiesService.getScriptProperties();
    const read = () => { try { return JSON.parse(props.getProperty(TIDY_PROP) || '{}') || {}; } catch (e) { return {}; } };
    const left = st => Object.keys(TIDY_STEPS).filter(k => st[k] !== 'done');
    const now = read(); if (!left(now).length || (now.tries || 0) >= 5) return;
    withLock(() => {
      const st = read(); if (!left(st).length || (st.tries || 0) >= 5) return { ok: true };
      st.tries = (st.tries || 0) + 1;
      left(st).forEach(k => { try { TIDY_STEPS[k](token); st[k] = 'done'; } catch (e) { st[k] = String(e.message).slice(0, 120); Logger.log('Tidy ' + k + ': ' + e.message); } });
      props.setProperty(TIDY_PROP, JSON.stringify(st));
      return { ok: true };
    });
  } catch (e) { Logger.log('Tidy: ' + e.message); }
}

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
      return catWriteRow(sheetName, payload);
    });
  }

  return { error: 'Unknown action for catalogue sheet: ' + action };
}

// ── v12: catalogue counts ────────────────────────────────────
// The public catalogue page adds 1 to today's opens, 3D views or Buy Now taps. Nothing about the visitor is
// received or kept. Kept 62 days in Script Properties, never in the sheets. Each number stops at CAT_DAY_MAX a day,
// and it uses its own lock, so nobody can fill the storage or hold up the app's saves from outside.
const CAT_KINDS = ['open', 'view', 'buy'];
const CAT_PROP = 'CAT_COUNTS';
const CAT_KEEP_DAYS = 62;
const CAT_DAY_MAX = 3000;
function catCountsRead() {
  let d = {};
  try { d = JSON.parse(PropertiesService.getScriptProperties().getProperty(CAT_PROP) || '{}'); } catch (e) { d = {}; }
  return d && typeof d === 'object' && !Array.isArray(d) ? d : {};
}
function catHit(kind, pno) {
  const i = CAT_KINDS.indexOf(String(kind));
  if (i < 0) return { error: 'Unknown count' };
  const lock = LockService.getUserLock();
  if (!lock.tryLock(4000)) return { ok: false };
  try {
    const all = catCountsRead(), today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
    const n = Array.isArray(all[today]) ? all[today] : [0, 0, 0];
    if (n[i] >= CAT_DAY_MAX) return { ok: true };
    n[i] = (Number(n[i]) || 0) + 1; all[today] = n;
    Object.keys(all).sort().slice(0, -CAT_KEEP_DAYS).forEach(k => { delete all[k]; });
    PropertiesService.getScriptProperties().setProperty(CAT_PROP, JSON.stringify(all));
    if (i > 0 && /^\d{1,5}$/.test(String(pno === undefined || pno === null ? '' : pno))) {
      try { catSuitHit(today, i - 1, String(Number(pno))); } catch (e) {}
    }
    return { ok: true };
  } finally { lock.releaseLock(); }
}
// v17: per-suit counts, one Script Property per day (a property holds at most 9 KB)
const CATS_PREFIX = 'CATS_';
const CATS_MAX_SUITS = 250;
function _catsRead(key) {
  let d = {};
  try { d = JSON.parse(PropertiesService.getScriptProperties().getProperty(key) || '{}'); } catch (e) { d = {}; }
  return d && typeof d === 'object' && !Array.isArray(d) ? d : {};
}
function catSuitHit(today, j, pno) {
  const props = PropertiesService.getScriptProperties(), key = CATS_PREFIX + today;
  const fresh = props.getProperty(key) === null;
  const d = _catsRead(key);
  if (!Object.prototype.hasOwnProperty.call(d, pno) && Object.keys(d).length >= CATS_MAX_SUITS) return;
  const a = Array.isArray(d[pno]) ? d[pno] : [0, 0];
  if ((Number(a[j]) || 0) >= CAT_DAY_MAX) return;
  a[j] = (Number(a[j]) || 0) + 1; d[pno] = [Number(a[0]) || 0, Number(a[1]) || 0];
  props.setProperty(key, JSON.stringify(d));
  if (fresh) { // first count of a new day: remove days older than 62
    const cut = CATS_PREFIX + Utilities.formatDate(new Date(Date.now() - CAT_KEEP_DAYS * 864e5), 'Asia/Kolkata', 'yyyy-MM-dd');
    props.getKeys().forEach(k => { if (k.indexOf(CATS_PREFIX) === 0 && k < cut) props.deleteProperty(k); });
  }
}
// Signed-in devices: each suit's [3D views, Buy Now taps] over the last 62 days
function catSuits() {
  const props = PropertiesService.getScriptProperties();
  const cut = CATS_PREFIX + Utilities.formatDate(new Date(Date.now() - CAT_KEEP_DAYS * 864e5), 'Asia/Kolkata', 'yyyy-MM-dd');
  const out = {};
  props.getKeys().filter(k => k.indexOf(CATS_PREFIX) === 0 && k >= cut).forEach(k => {
    const d = _catsRead(k);
    Object.keys(d).forEach(pno => {
      if (!/^\d{1,5}$/.test(pno) || !Array.isArray(d[pno])) return;
      const o = out[pno] || [0, 0];
      o[0] += Math.max(0, Number(d[pno][0]) || 0); o[1] += Math.max(0, Number(d[pno][1]) || 0); out[pno] = o;
    });
  });
  return { ok: true, suits: out, days: CAT_KEEP_DAYS };
}

// ── v13: customer links ──────────────────────────────────────
const LINK_PROP = 'LINK_SECRET';
const LINK_CACHE_SECONDS = 60;
const LINK_MIN_ORDER = 1500;                // same as CPN_MIN_ORDER in the app
const LINK_NAME_RE = /^[a-z]{1,20}(?:[1-9]\d{0,3})?$/; // v19: same as vcTrackName in the app
const LINK_NOT_FOUND = { ok: false, state: 'notfound' };
function linkKey() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty(LINK_PROP);
  if (!/^[a-f0-9]{48}$/.test(String(k || ''))) { k = newKeyText(); p.setProperty(LINK_PROP, k); }
  return { ok: true, key: k };
}
// Same rule as _vcLink in the app
function linkSig(secret, kind, id) { return sha256Hex('link:' + secret + ':' + kind + ':' + id).slice(0, 16); }
function linkId(kind, k) {
  const m = /^([A-Za-z0-9_-]{1,40})\.([a-f0-9]{16})$/.exec(typeof k === 'string' ? k : '');
  const secret = m && PropertiesService.getScriptProperties().getProperty(LINK_PROP);
  return secret && sameSecret(linkSig(secret, kind, m[1]), m[2]) ? m[1] : '';
}
function linkAnswer(kind, k) {
  const name = kind === 't' && typeof k === 'string' && LINK_NAME_RE.test(k) ? k : '';
  const id = name || linkId(kind, k);
  if (!id) return LINK_NOT_FOUND;
  const cache = CacheService.getScriptCache(), ck = 'link:' + kind + ':' + id;
  const hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const res = name ? linkByName(ss, name) : kind === 't' ? linkTrack(ss, id) : kind === 's' ? linkSup(ss, id) : linkGift(ss, id);
  try { cache.put(ck, JSON.stringify(res), LINK_CACHE_SECONDS); } catch (e) {}
  return res;
}
// Rows of a tab by id, reading only the id column and the rows that match
function linkRows(ss, tab, ids) {
  const sh = ss.getSheetByName(tab), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), col = h.indexOf('id');
  if (col < 0) return out;
  const keys = sh.getRange(2, col + 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0]);
  ids.forEach(id => {
    const up = String(id).toUpperCase();
    let at = keys.findIndex(v => String(v).trim().toUpperCase() === up);
    if (at < 0 && /^\d{16,}$/.test(up)) { // Google Sheets keeps 15 digits of a long number: take the one row that rounds to it
      const near = [];
      keys.forEach((v, i) => { if (/^\d{16,}$/.test(String(v)) && Math.abs(Number(v) - Number(up)) < Math.pow(10, up.length - 15)) near.push(i); });
      if (near.length === 1) at = near[0];
    }
    if (at < 0) return;
    const row = sh.getRange(at + 2, 1, 1, h.length).getValues()[0], o = {};
    h.forEach((k, i) => { o[k] = row[i] === null || row[i] === undefined ? '' : row[i]; });
    out[id] = o;
  });
  return out;
}
function linkFirstName(v) {
  const w = String(v || '').replace(/[^\p{L}\p{M}\s.'-]/gu, ' ').trim().split(/\s+/).filter(x => !/^(mr|mrs|ms|miss|dr|smt|shri|sri|s|sardar|sardarni|m\/s)\.?$/i.test(x));
  return (w[0] || '').slice(0, 30);
}
function linkIso(v) { const d = v instanceof Date ? v : new Date(String(v || '')); return isNaN(d.getTime()) ? '' : d.toISOString(); }
function linkText(v) { return v instanceof Date ? '' : String(v === undefined || v === null ? '' : v).trim().slice(0, 80); }
// v19: the one bill with this link name
function linkByName(ss, name) {
  const sh = ss.getSheetByName('Invoices');
  if (!sh || sh.getLastRow() < 2) return LINK_NOT_FOUND;
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), col = h.indexOf('trkName');
  if (col < 0) return LINK_NOT_FOUND;
  const at = [];
  sh.getRange(2, col + 1, sh.getLastRow() - 1, 1).getValues().forEach((r, i) => { if (String(r[0]) === 'n-' + name) at.push(i); });
  if (at.length !== 1) return LINK_NOT_FOUND;
  const row = sh.getRange(at[0] + 2, 1, 1, h.length).getValues()[0], inv = {};
  h.forEach((k, i) => { inv[k] = row[i] === null || row[i] === undefined ? '' : row[i]; });
  return linkTrackInv(ss, inv);
}
function linkTrack(ss, id) { return linkTrackInv(ss, linkRows(ss, 'Invoices', [id])[id]); }
function linkTrackInv(ss, inv) {
  if (!inv) return LINK_NOT_FOUND;
  if (String(inv.invoiceStatus || 'Active') !== 'Active') return { ok: false, state: 'closed' };
  const nos = String(inv.tracking || '').split(',').map(x => x.trim().toUpperCase()).filter(x => /^[A-Z0-9-]{5,30}$/.test(x)).slice(0, 12);
  const rows = nos.length ? linkRows(ss, 'Tracking', nos) : {};
  let ov = {}; try { ov = JSON.parse(String(inv.courierOverride || '{}')) || {}; } catch (e) {}
  const manual = _wTrue(inv.deliveredManual);
  let plan = {}; try { plan = JSON.parse(String(inv.trkPlan || '{}')) || {}; } catch (e) {} // v20
  let own = false; try { const it = JSON.parse(String(inv.itemsArr || '[]')); own = Array.isArray(it) && it.length > 0 && it.every(x => x && typeof x === 'object' && !x.dsSupId); } catch (e) {} // v20.1
  const pin = String(inv.custPin || '').replace(/\s/g, ''), area = /^[1-9]\d{5}$/.test(pin) ? pin.slice(0, 4) : '';
  return { ok: true, name: linkFirstName(inv.custName), sent: toYMD(inv.dispatchDate), via: linkText(inv.dispatchMethod),
    manual: manual, manualOn: manual ? toYMD(inv.deliveredManualOn) : '',
    parcels: nos.map(no => {
      const t = rows[no] || {};
      let scans = []; try { scans = JSON.parse(String(t.scans || '[]')); } catch (e) {}
      scans = (Array.isArray(scans) ? scans : []).filter(x => Array.isArray(x) && linkIso(x[0]) && x[1]).slice(-20).map(x => [linkIso(x[0]), linkText(x[1]), linkText(x[2])]);
      const ev = linkText(t.lastEventDetail) || linkText(t.lastEvent), at = linkIso(t.lastEventTime);
      if (!scans.length && ev && at) scans = [[at, ev, linkText(t.lastEventLocation)]];
      const pl = Object.prototype.hasOwnProperty.call(plan, no) && plan[no] || null, d = pl && pl.d;
      const bk = toYMD(t.bookedOn), office = linkText(t.bookedAt);
      const days = Array.isArray(d) && d.length === 2 && d.every(n => Number.isInteger(n) && n > 0 && n <= 61) && d[0] <= d[1] ? d : null;
      return { no: no, start: pl ? (typeof pl.s === 'string' ? linkText(pl.s) : '') : own ? 'Patiala' : '', days: days, pin: area, via: linkText(ov[no]), status: linkText(t.status), booked: bk > '2020' ? bk : '', from: /^(india|n\/?a|[-—\s]*)$/i.test(office) ? '' : office, to: linkText(t.destination),
        scans: scans, delivered: toYMD(t.deliveredOn), updated: linkIso(t.updatedAt) };
    }) };
}
function linkGift(ss, id) {
  const c = linkRows(ss, 'Coupons', [id])[id];
  if (!c) return LINK_NOT_FOUND;
  const st = String(c.status || ''), code = String(c.code || ''), amt = Number(c.amount);
  if (st === 'used' || st === 'reserved') return { ok: false, state: 'used' };
  if (st !== 'active' || !/^VC-S?\d{2,3}-[A-Z2-9]{4}$/.test(code) || !(amt > 0 && amt <= 500)) return { ok: false, state: 'closed' };
  const exp = c.sentAt ? toYMD(c.expDate) : '', today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  if (exp && today > exp) return { ok: false, state: 'expired' };
  return { ok: true, name: linkFirstName(c.name), code: code, amount: amt, min: LINK_MIN_ORDER, exp: exp,
    days: _wTrue(c.special) && [30, 60, 90].indexOf(Number(c.days)) >= 0 ? Number(c.days) : 30 }; // v13.1
}

// v22: one supplier's dropship suits. Same rules as _dsRows + _supSee in the app (test_supplier_link compares the two).
// Bills: newest row of each id, never a deleted one. Only one block of columns is read, in one call, so rows cannot shift between reads.
const SUP_COLS = ['id', 'invDate', 'itemsArr', 'shippingCost', 'tracking', 'dispatchMethod', 'channel', 'invoiceStatus', 'custName', 'isShipped', 'status', 'deliveredManual', 'invUpdatedAt'];
function supBills(ss) {
  const sh = ss.getSheetByName('Invoices');
  if (!sh || sh.getLastRow() < 2) return [];
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), at = SUP_COLS.map(k => h.indexOf(k)), has = at.filter(i => i >= 0);
  if (at[0] < 0 || at[2] < 0) return [];
  const lo = Math.min.apply(null, has), wide = Math.max.apply(null, has) - lo + 1, gone = {}, by = {}, order = [];
  const del = ss.getSheetByName('DeletedIds');
  if (del && del.getLastRow() > 1) {
    const c = del.getRange(1, 1, 1, del.getLastColumn()).getValues()[0].map(String).indexOf('id');
    if (c >= 0) del.getRange(2, c + 1, del.getLastRow() - 1, 1).getValues().forEach(r => { gone['i' + r[0]] = 1; });
  }
  const ms = v => { const t = v ? new Date(v).getTime() : 0; return isFinite(t) ? t : 0; };
  sh.getRange(2, lo + 1, sh.getLastRow() - 1, wide).getValues().forEach(r => {
    const o = {}; SUP_COLS.forEach((k, i) => { const v = at[i] < 0 ? '' : r[at[i] - lo]; o[k] = v === null || v === undefined ? '' : v; });
    const id = 'i' + o.id;
    if (o.id === '' || gone[id]) return;
    if (!by[id]) { by[id] = o; order.push(id); } else if (ms(o.invUpdatedAt) > ms(by[id].invUpdatedAt)) by[id] = o;
  });
  return order.map(id => by[id]);
}
// An amount over the lines of a bill by pieces, in paise (_dsSplit in the app)
function supSplit(amount, qtys) {
  const n = parseFloat(amount), paise = isFinite(n) && n > 0 ? Math.round(n * 100) : 0, total = qtys.reduce((a, b) => a + b, 0);
  let used = 0, seen = 0;
  return qtys.map(q => { seen += q; const upTo = total ? Math.round(paise * seen / total) : 0, part = upTo - used; used = upTo; return part / 100; });
}
function linkSup(ss, id) {
  const l = [], r2 = v => Math.round(v * 100) / 100, yes = v => v === true || v === 'true';
  let name = '';
  supBills(ss).forEach(inv => {
    let a = []; try { a = JSON.parse(String(inv.itemsArr || '[]')); } catch (e) {}
    a = (Array.isArray(a) ? a : []).filter(x => x && typeof x === 'object');
    if (!a.some(x => String(x.dsSupId) === id)) return;
    const pick = (x, k, k2) => x[k] === undefined || x[k] === null ? x[k2] : x[k];
    const qtys = a.map(x => Math.max(1, parseInt(pick(x, 'qty', 'q')) || 1)), paid = parseFloat(inv.shippingCost) || 0, cost = supSplit(paid, qtys);
    const track = String(inv.tracking || '').trim(), nos = track.split(',').map(x => x.trim()).filter(String), st = String(inv.invoiceStatus || 'Active'), billVoid = st === 'Cancelled' || st === 'Returned';
    const byHand = ['walkin', 'hand'].indexOf(String(inv.dispatchMethod || '')) >= 0 || inv.channel === 'walkin';
    const posted = !!track || paid > 0 || _wTrue(inv.isShipped) || inv.status === 'Shipped' || _wTrue(inv.deliveredManual), unsent = st === 'Cancelled' && !posted;
    const mixed = a.some(x => String(x.dsSupId) !== id), noShip = !(paid > 0) && !byHand && !unsent;
    a.forEach((x, i) => {
      if (String(x.dsSupId) !== id) return;
      name = String(x.dsSupName || '') || name;
      const back = billVoid || !!x.ret, sp = !!(x.dsPaid || x.dsUpfront), free = back && (unsent || !!x.dsBackDate), price = parseFloat(pick(x, 'costPrice', 'c')) || 0;
      if (unsent && !sp) return;
      const set = yes(x.dsShipPaid) || x.dsShipPaid === false || x.dsShipPaid === 'false', hp = set ? yes(x.dsShipPaid) : sp, hd = hp ? toYMD(set ? x.dsShipPaidDate : x.dsPaidDate) : '';
      const e = { d: toYMD(x.dsDate || inv.invDate), n: linkFirstName(inv.custName), s: linkText(pick(x, 'desc', 'd')) || 'Unstitched Suit', q: qtys[i],
        c: free ? 0 : price ? r2(price * qtys[i]) : null, h: noShip ? null : cost[i], cp: !sp || free ? '' : x.dsUpfront ? 'adv' : toYMD(x.dsPaidDate) || 'x', hp: hp ? hd || (x.dsUpfront ? 'adv' : 'x') : '', t: mixed && nos.length > 1 ? '' : nos.join(', ').slice(0, 200) };
      if (free) { e.r = !sp ? 'none' : x.dsRefundDate ? 'got' : 'due'; e.o = r2(price * qtys[i]); }
      l.push(e);
    });
  });
  const sup = linkRows(ss, 'Suppliers', [id])[id];
  if (!l.length && !sup) return LINK_NOT_FOUND;
  return { ok: true, name: linkText(sup && sup.name) || linkText(name), at: new Date().toISOString(), l: l };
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
    else if (action === 'widget')       result = widgetSummary(params.k); // v10: own key, numbers only
    else if (action === 'requestCode')  result = withLock(() => requestCode(params.email, params.rid));
    else if (action === 'verifyCode')   result = withLock(() => verifyCode(params.email, params.code, params.device, params.rid));
    else if (action === 'catHit')       result = catHit(params.k, params.p); // v12: public counter, numbers only · v17 suit number
    else if (action === 'track')        result = linkAnswer('t', params.k); // v13: signed link, one bill's parcels
    else if (action === 'gift')         result = linkAnswer('g', params.k); // v13: signed link, one coupon
    else if (action === 'sup')          result = linkAnswer('s', params.k); // v22: signed link, one supplier's dropship suits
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
  if (action === 'readAll')       { tidyOnce(params.t); return readAllSheets(validSince(params.since)); } // v3 · v16 since · v18 tidy
  if (action === 'changes')       return readChanges(params.tabs, validSince(params.since));      // v16
  if (action === 'archivePreGst') return withLock(() => archivePreGst(params.cutoff));           // v3 · v4 locked
  if (action === 'widgetKey')     return withLock(() => widgetNewKey());                       // v10
  if (action === 'widgetStatus')  return { ok: true, on: !!PropertiesService.getScriptProperties().getProperty(WIDGET_PROP) };
  if (action === 'catCounts')     return { ok: true, days: catCountsRead() };                   // v12
  if (action === 'catSuits')      return catSuits();                                           // v17
  if (action === 'linkKey')       return withLock(() => linkKey());                            // v13
  if (action === 'widgetOff')     return withLock(() => widgetSwitchOff());                    // v10
  if (action === 'backupStatus')  return withLock(() => backupStatus());                       // v15
  if (action === 'backupNow')     return backupNow();                                          // v15: own running mark, not the write lock
  if (['read', 'write', 'writeBatch', 'delete'].indexOf(action) < 0) return { error: 'Unknown action: ' + action };
  if (!sheet || typeof sheet !== 'string' || sheet.length > 100) return { error: 'No sheet given' };
  if (isPrivateTab(sheet)) return { error: 'This tab cannot be used here' };
  if (action === 'read')       return readSheet(sheet);
  if (action === 'write')      return withLock(() => writeSheet(sheet, JSON.parse(params.data || '{}'), params.base));
  if (action === 'writeBatch') return withLock(() => writeBatch(sheet, JSON.parse(params.data || '[]'), JSON.parse(params.bases || '[]'))); // v5
  return withLock(() => deleteRow(sheet, params.id));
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
    else if (action === 'write')               result = withLock(() => writeSheet(sheet, body.data, body.base));
    else if (action === 'writeBatch')          result = withLock(() => writeBatch(sheet, body.data, body.bases)); // v5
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
function readAllSheets(since) {
  const now = new Date().toISOString(); // v16: taken before reading, so nothing saved during the read is skipped next time
  const sheets = {};
  // v17.1: a tab that cannot be read is an error. It used to come back empty, so its changes were skipped.
  for (let i = 0; i < ALL_SHEETS.length; i++) {
    const name = ALL_SHEETS[i];
    try { sheets[name] = rowsSince(name, since); }
    catch (err) { return { error: 'Could not read the ' + name + ' tab: ' + err.message }; }
  }
  return { ok: true, sheets: sheets, now: now, delta: !!since };
}

// ── v16: changes-only reads ──────────────────────────────────
const SRV_COL = 'srvUpdatedAt';
const ALWAYS_WHOLE = ['Settings', 'PopupState', 'DeletedIds'];
const CHANGES_MAX_TABS = 20;
// A since the app may use: an exact ISO time, not in the future. Anything else = '' (whole sheet).
function validSince(v) {
  const s = String(v === undefined || v === null ? '' : v);
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,3})?Z$/.test(s)) return '';
  const t = new Date(s).getTime();
  if (!isFinite(t) || t > Date.now() + 60000) return '';
  return new Date(t).toISOString();
}
function _srvMs(v) {
  if (v instanceof Date) return v.getTime();
  const t = Date.parse(String(v || ''));
  return isFinite(t) ? t : 0;
}
function rowsSince(name, since) {
  const rows = readSheet(name).rows;
  if (!since || ALWAYS_WHOLE.indexOf(name) >= 0) return rows;
  const after = new Date(since).getTime();
  return rows.filter(r => _srvMs(r[SRV_COL]) > after);
}
function readChanges(tabs, since) {
  const list = String(tabs === undefined || tabs === null ? '' : tabs).split(',').map(x => x.trim());
  if (!list.length || list.length > CHANGES_MAX_TABS) return { error: 'Give 1 to ' + CHANGES_MAX_TABS + ' tabs' };
  for (let i = 0; i < list.length; i++) {
    if (!/^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(list[i])) return { error: 'Not a tab name' };
    if (isPrivateTab(list[i])) return { error: 'This tab cannot be used here' };
  }
  const now = new Date().toISOString();
  const sheets = {};
  for (let i = 0; i < list.length; i++) {
    const name = list[i];
    if (Object.prototype.hasOwnProperty.call(sheets, name)) continue;
    try { sheets[name] = rowsSince(name, since); }
    catch (err) { return { error: 'Could not read the ' + name + ' tab: ' + err.message }; } // v17.1
  }
  return { ok: true, sheets: sheets, now: now, full: !since };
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
function writeSheet(sheetName, dataObj, base) {
  if (!dataObj) return { error: 'No data provided' };
  const res = upsertRecords(sheetName, [dataObj], [base]);
  return res.results[0];
}

// ── v5: write many records to one sheet in one call ──────────
// Returns { ok:true, results:[{ok:true, action:'updated'|'inserted'}, ...] } in the order sent.
function writeBatch(sheetName, records, bases) {
  if (!Array.isArray(records) || !records.length) return { error: 'No data provided' };
  return upsertRecords(sheetName, records, bases);
}

// v5: reads only row 1 (headers) and the key column, never the whole sheet. Upsert rule is the same
// as v4: the key is 'id' when the sheet has that column, otherwise 'prodNo'; the FIRST row whose key
// matches is overwritten, otherwise a new row is added at the bottom.
// v21: bases[i] = change time (ISO text) of the bill the device started from; '' or missing = no check. Invoices only.
const BASE_COL = 'invUpdatedAt';
function baseMs(v) { const t = v === undefined || v === null || v === '' ? NaN : new Date(typeof v === 'object' ? v : String(v)).getTime(); return isFinite(t) ? t : 0; }
function upsertRecords(sheetName, records, bases) {
  // v16: the sheet's own save time on every row (a device cannot set it), for changes-only reads
  const _stamp = new Date().toISOString();
  records = (records || []).map(r => (r && typeof r === 'object' && !Array.isArray(r)) ? Object.assign({}, r, { srvUpdatedAt: _stamp }) : r);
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

  const timeCol = sheetName === 'Invoices' && Array.isArray(bases) ? headers.indexOf(BASE_COL) : -1;

  const results = [];
  records.forEach((rec, i) => {
    if (!rec) { results.push({ error: 'Empty record' }); return; }
    const rowValues = headers.map(h => {
      const v = rec[h];
      if (v === undefined || v === null) return '';
      if (typeof v === 'object') return safeCell(JSON.stringify(v));
      return safeCell(v); // v6
    });
    const keyVal = idCol >= 0 ? rec.id : rec.prodNo;
    const k = (keyCol >= 0 && keyVal !== undefined && keyVal !== null) ? String(keyVal) : null;
    const base = timeCol >= 0 ? baseMs(bases[i]) : 0;
    if (base && k !== null && keyRow[k]) { // v21
      const now = sh.getRange(keyRow[k], 1, 1, headers.length).getValues()[0];
      if (baseMs(now[timeCol]) > base) {
        const row = {};
        headers.forEach((h, j) => { if (['html', 'logoB64', 'bizAddress', 'bizPhone', 'bizEmail'].indexOf(h) < 0) row[h] = now[j] === null || now[j] === undefined ? '' : String(now[j]); });
        results.push({ error: 'conflict', conflict: true, row: row });
        return;
      }
    }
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

// ── v15: weekly backup of the whole sheet ────────────────────
// 8 backup spreadsheets in the owner's Drive, reused in turn (oldest first), so no Drive permission is needed to
// delete old ones. The copy is made with sheet.copyTo (spreadsheets permission only). It does not hold the write lock
// (a copy can take a minute and the app's saves must not wait); a "running" mark stops two copies at once.
const BK_PROP = 'BACKUP_STATE';
const BK_KEEP = 8;
const BK_GAP_MS = 10 * 60 * 1000;     // backupNow: a second tap within 10 minutes makes no new copy
const BK_STUCK_MS = 15 * 60 * 1000;   // a running mark older than this is from a run that died
const BK_HANDLER = 'weeklyBackup';
const BK_HOUR = 3;
const BK_TZ = 'Asia/Kolkata';
const BK_MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

function bkState() {
  let st = {};
  try { st = JSON.parse(PropertiesService.getScriptProperties().getProperty(BK_PROP) || '{}'); } catch (e) { st = {}; }
  if (!st || typeof st !== 'object' || Array.isArray(st)) st = {};
  st.slots = Array.isArray(st.slots) ? st.slots.filter(x => x && typeof x.id === 'string' && x.id) : [];
  st.last = typeof st.last === 'string' ? st.last : '';
  st.err = typeof st.err === 'string' ? st.err : '';
  st.errAt = typeof st.errAt === 'string' ? st.errAt : '';
  st.running = typeof st.running === 'string' ? st.running : '';
  return st;
}
function bkSave(st) { PropertiesService.getScriptProperties().setProperty(BK_PROP, JSON.stringify(st)); }
// The state is changed under a short lock so two calls cannot both take the running mark.
function bkWithState(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('Busy, please try again in a minute');
  try { const st = bkState(); const r = fn(st); bkSave(st); return r; }
  finally { lock.releaseLock(); }
}
function bkName(d) {
  const ymd = Utilities.formatDate(d, BK_TZ, 'yyyy-MM-dd').split('-');
  return 'Vismaad backup ' + ymd[2] + '-' + BK_MON[Number(ymd[1]) - 1] + '-' + ymd[0] + ' ' + Utilities.formatDate(d, BK_TZ, 'HH:mm');
}
function bkTriggerOn() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === BK_HANDLER);
}
function bkEnsureTrigger() {
  if (bkTriggerOn()) return true;
  ScriptApp.newTrigger(BK_HANDLER).timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(BK_HOUR).nearMinute(0).inTimezone(BK_TZ).create();
  return true;
}
// Copy every tab of src into dest (dest's old tabs removed first), then check the copy.
function bkCopyInto(src, dest) {
  const keep = dest.insertSheet('_backup_tmp_' + Date.now());
  dest.getSheets().forEach(s => { if (s.getSheetId() !== keep.getSheetId()) dest.deleteSheet(s); });
  src.getSheets().forEach(s => { s.copyTo(dest).setName(s.getName()); });
  dest.deleteSheet(keep);
  const bad = [];
  src.getSheets().forEach(s => {
    const c = dest.getSheetByName(s.getName());
    if (!c || c.getLastRow() !== s.getLastRow() || c.getLastColumn() !== s.getLastColumn()) bad.push(s.getName());
  });
  if (bad.length) throw new Error('The copy did not match the sheet in: ' + bad.join(', '));
}
// One backup. Throws on failure (after recording it).
function backupRun() {
  const startedAt = new Date().toISOString();
  bkWithState(st => {
    if (st.running && Date.now() - new Date(st.running).getTime() < BK_STUCK_MS) throw new Error('A backup is already running. Please wait a few minutes.');
    st.running = startedAt;
  });
  let slotId = '';
  try {
    const src = SpreadsheetApp.openById(SHEET_ID);
    const st = bkState();
    let dest = null;
    if (st.slots.length >= BK_KEEP) {
      const oldest = st.slots.slice().sort((a, b) => String(a.at) < String(b.at) ? -1 : 1)[0];
      try { dest = SpreadsheetApp.openById(oldest.id); slotId = oldest.id; }
      catch (e) { dest = null; bkWithState(s2 => { s2.slots = s2.slots.filter(x => x.id !== oldest.id); }); } // deleted by hand in Drive
    } else {
      // a copy deleted by hand while fewer than 8 exist is simply replaced by a new one
    }
    if (!dest) { dest = SpreadsheetApp.create(bkName(new Date())); slotId = dest.getId(); }
    bkCopyInto(src, dest);
    const at = new Date().toISOString();
    dest.rename(bkName(new Date(at)));
    return bkWithState(s3 => {
      s3.slots = s3.slots.filter(x => x.id !== slotId);
      s3.slots.push({ id: slotId, at: at });
      // more than 8 can only come from an old state: keep the newest 8 in the list
      s3.slots.sort((a, b) => String(a.at) < String(b.at) ? -1 : 1);
      while (s3.slots.length > BK_KEEP) s3.slots.shift();
      s3.last = at; s3.err = ''; s3.errAt = ''; s3.running = '';
      return { ok: true, last: at, count: s3.slots.length, keep: BK_KEEP };
    });
  } catch (err) {
    const msg = String(err && err.message || err).slice(0, 300);
    try { bkWithState(s4 => { s4.err = msg; s4.errAt = new Date().toISOString(); s4.running = ''; }); } catch (e) {}
    throw new Error(msg);
  }
}
// Signed-in devices: "Back up now"
function backupNow() {
  const st = bkState();
  if (st.last && Date.now() - new Date(st.last).getTime() < BK_GAP_MS) return { ok: true, skipped: true, last: st.last, count: st.slots.length, keep: BK_KEEP };
  try { return backupRun(); }
  catch (err) { return { ok: false, error: String(err && err.message || err) }; }
}
// Signed-in devices: status. Also turns the Sunday timer on the first time (needs nothing from the owner).
function backupStatus() {
  let on = false;
  try { on = bkEnsureTrigger(); } catch (e) { on = false; }
  const st = bkState();
  return { ok: true, on: on, last: st.last, count: st.slots.length, keep: BK_KEEP, err: st.err, errAt: st.errAt,
    running: !!(st.running && Date.now() - new Date(st.running).getTime() < BK_STUCK_MS), day: 'Sunday', hour: BK_HOUR };
}
// The Sunday timer
function weeklyBackup() {
  try { backupRun(); return 'ok'; }
  catch (err) {
    try {
      if (MailApp.getRemainingDailyQuota() < MAIL_KEEP_FOR_SIGNIN + 1) return 'failed, email skipped (quota)';
      const why = String(err && err.message || err);
      MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), name: 'Vismaad Creations',
        subject: 'Weekly backup did not work · Vismaad Creations',
        body: 'This Sunday\'s backup of the Google Sheet did not work.\n\nReason: ' + why +
          '\n\nYour data in the sheet is safe; only the extra copy was not made. Open the app, go to More, and tap "Back up now" to try again.' });
    } catch (e) {}
    return 'failed';
  }
}
// Fallback, from the Apps Script editor only: turn it on and make the first copy now
function setupBackup() {
  bkEnsureTrigger();
  const r = backupRun();
  return 'Done. A backup will be made every Sunday about ' + BK_HOUR + ' am (India). First copy made, ' + r.count + ' of ' + BK_KEEP + ' kept.';
}

// ── Helper ────────────────────────────────────────────────────
function getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
