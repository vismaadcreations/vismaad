// Vismaad Creations: NIGHT PRINTING MORNING EMAIL (for app v14.76.0)
// A separate file next to Code.gs. Code.gs is NOT changed and needs no new deployment.
// SETUP (once):
//   1. Open the Apps Script project (the one with Code.gs). Click + next to "Files", choose Script, name it NightPrint.
//   2. Delete the empty function Google puts in it, paste this whole file, click Save.
//   3. Choose setupNightPrintEmail in the function list at the top, click Run, and approve the permissions Google asks
//      for (it needs to run on a timer and send email).
// Every morning around 8 am one email goes to you (the Google account that owns this script) when something was printed
// last night or something is still waiting. No email means there was nothing to print.
// Reads only the Invoices and PrintLog tabs. Writes nothing to the sheet.
// The rules below must stay the same as NIGHT PRINTING in the app (AP_START, _apInvOk, _apLblOk, _apPrinted).

const NP_START = { fy: '2026-27', n: 56 };            // bills up to INV/2026-27/056 were printed before night printing
const NP_LBL_DISPATCH = ['indiapost', 'dtdc', 'bluedart', 'courier'];
const NP_HOUR = 8;                                    // email time, India time
const NP_TZ = 'Asia/Kolkata';

function setupNightPrintEmail() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'nightPrintEmail') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('nightPrintEmail').timeBased().everyDays(1).atHour(NP_HOUR).nearMinute(0).inTimezone(NP_TZ).create();
  const msg = 'Done. The night printing email will come every morning around ' + NP_HOUR + ' am to ' + Session.getEffectiveUser().getEmail();
  Logger.log(msg);
  return msg;
}

function npList(v) {
  if (Array.isArray(v)) return v;
  try { const a = JSON.parse(String(v === undefined || v === null ? '' : v) || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function npIds(v) { return npList(v).map(function (x) { return String(x); }); }
function npTime(v) { const t = Date.parse(String(v || '')); return isFinite(t) ? t : 0; }
function npRec(r) {
  return { id: String(r.id || ''), mode: String(r.mode || ''), t: npTime(r.createdAt), inv: npIds(r.inv), lbl: npIds(r.lbl),
    redoInv: npIds(r.redoInv), redoLbl: npIds(r.redoLbl), invNos: String(r.invNos || ''), lblNos: String(r.lblNos || ''), sbText: String(r.sbText || '') };
}
function npAfterStart(invNo) {
  const m = /^INV\/(\d{4}-\d{2})\/(\d{1,6})$/.exec(String(invNo || '').trim());
  if (!m) return false;
  if (m[1] !== NP_START.fy) return m[1] > NP_START.fy;
  return parseInt(m[2], 10) > NP_START.n;
}
function npInvOk(r) {
  return /^true$/i.test(String(r.isGST)) && (String(r.invoiceStatus || '') || 'Active') === 'Active' && npAfterStart(r.invNo);
}
function npLblOk(r) {
  if (!npInvOk(r) || NP_LBL_DISPATCH.indexOf(String(r.dispatchMethod || '')) < 0 || !String(r.custAddress || '').trim()) return false;
  const its = npList(r.itemsArr).filter(function (i) { return i && typeof i === 'object' && (parseFloat(i.unitPrice !== undefined ? i.unitPrice : i.p) || 0) > 0; });
  return !(its.length && its.every(function (i) { return !!i.dsSupId; }));
}
function npPrinted(log, kind) {
  const s = {}, redo = kind === 'inv' ? 'redoInv' : 'redoLbl';
  log.forEach(function (r) {
    const back = {}; r[redo].forEach(function (x) { back[x] = 1; });
    r[kind].forEach(function (x) { if (!back[x]) s[x] = 1; });
  });
  return s;
}
function npNoKey(n) { const m = /^INV\/(\d{4}-\d{2})\/(\d+)$/.exec(String(n || '').trim()); return m ? m[1] + '|' + ('000000' + m[2]).slice(-6) : String(n); }
function npWaiting(invRows, log) {
  const pi = npPrinted(log, 'inv'), pl = npPrinted(log, 'lbl');
  const nos = function (rows) { return rows.map(function (r) { return String(r.invNo).trim(); }).sort(function (a, b) { return npNoKey(a) < npNoKey(b) ? -1 : 1; }); };
  return {
    inv: nos(invRows.filter(function (r) { return npInvOk(r) && !pi[String(r.id)]; })),
    lbl: nos(invRows.filter(function (r) { return npLblOk(r) && !pl[String(r.id)]; }))
  };
}
// Builds the email, or returns null when there is nothing to say. now = time in ms.
function npComposeEmail(invRows, logRows, now) {
  const log = logRows.map(npRec);
  const runs = log.filter(function (r) { return r.mode === 'night' && r.t > now - 20 * 3600000 && r.t <= now; })
    .sort(function (a, b) { return a.t - b.t; });
  const printedRuns = runs.filter(function (r) { return r.inv.length || r.lbl.length || r.sbText; });
  const wait = npWaiting(invRows, log);
  if (!printedRuns.length && !wait.inv.length && !wait.lbl.length) return null;
  const lines = [];
  printedRuns.forEach(function (r) {
    lines.push('Printed ' + Utilities.formatDate(new Date(r.t), NP_TZ, 'dd-MM-yyyy h:mm a') + ':');
    if (r.lbl.length) lines.push('  Labels (' + r.lbl.length + '): ' + r.lblNos);
    if (r.inv.length) lines.push('  Invoices, Triplicate (' + r.inv.length + '): ' + r.invNos);
    if (r.sbText) lines.push('  Sales Book: ' + r.sbText);
  });
  if (printedRuns.length) lines.push('', 'Did everything come out properly? Answer Yes or No on the app\'s Home screen.');
  else if (!runs.length) lines.push('The laptop did not print last night (it was off, asleep without wake timers, offline, or the printer was off).');
  if (wait.inv.length || wait.lbl.length) {
    lines.push('', 'Waiting to print:');
    if (wait.lbl.length) lines.push('  Labels (' + wait.lbl.length + '): ' + wait.lbl.join(', '));
    if (wait.inv.length) lines.push('  Invoices (' + wait.inv.length + '): ' + wait.inv.join(', '));
    lines.push('They print in the next night run, or now from More > Night printing > Print waiting items now.');
  }
  const n = function (a, w) { return a + ' ' + w + (a === 1 ? '' : 's'); };
  const pl = printedRuns.reduce(function (s, r) { return s + r.lbl.length; }, 0), pi = printedRuns.reduce(function (s, r) { return s + r.inv.length; }, 0);
  const subject = printedRuns.length
    ? 'Night printing: ' + [pl ? n(pl, 'label') : '', pi ? n(pi, 'invoice') : '', printedRuns.some(function (r) { return r.sbText; }) ? 'Sales Book' : ''].filter(String).join(', ')
    : (runs.length ? 'Night printing: ' + n(wait.inv.length + wait.lbl.length, 'item') + ' waiting' : 'Night printing did not run');
  const body = lines.join('\n');
  const htmlBody = '<div style="font-family:-apple-system,Segoe UI,Arial,sans-serif;font-size:15px;color:#1c1c1e;line-height:1.55;white-space:pre-wrap;">'
    + '<div style="font-size:13px;color:#636366;">Vismaad Creations</div>' + _html(body) + '</div>';
  return { subject: subject + ' · Vismaad Creations', body: body, htmlBody: htmlBody };
}
function nightPrintEmail() {
  const to = Session.getEffectiveUser().getEmail();
  if (!to) return 'No owner email';
  const mail = npComposeEmail(readSheet('Invoices').rows, readSheet('PrintLog').rows, Date.now());
  if (!mail) return 'Nothing to report';
  if (MailApp.getRemainingDailyQuota() < MAIL_KEEP_FOR_SIGNIN + 1) return 'Email quota low, skipped';
  MailApp.sendEmail({ to: to, subject: mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Vismaad Creations' });
  return 'Sent';
}
