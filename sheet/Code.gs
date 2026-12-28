/**
 * Job Clock sheet script for Lucky Catalog 8.
 *
 * What it does:
 *   - receives time logged on the Car Thing (and jobs you add there) into the Log and Jobs tabs
 *   - keeps a receipt form for material receipts, with a yes/no for adding them to the invoice
 *   - material receipts by Siri shortcut, Jobo (Add material) or forwarded email (you+receipts@): photo, PDF or the email itself, or "No receipt"
 *   - Sunday 7pm: weekly report (Monday to Sunday) emailed to you and written to the Weekly tab
 *   - Jobo Office > Invoice a job: makes the branded invoice PDF (BrandedPdf.gs), files and logs it, makes a Gmail draft to the client (never sent) and emails you the PDF with a link to the draft; quotes, receipts, change orders and deposits do the same
 *   - every job gets its own Drive folder in Jobs (hourly, and right away for jobs added on Jobo)
 *   - quotes: Jobo offers open quotes (Documents tab) when adding a job; the Quote column links them,
 *     and the quote's PDF moves into the job's folder. You can also type a quote number into the Quote column.
 *   - signed drawings: a client's reply with the signed drawing attached is filed in the job's folder and on Documents
 *     (hourly), with a short email to you; so is an email that says "Scope and quote approved"; if the job is unclear it asks you by email and files it from your reply
 *   - quotes over $1,000: the client approves on a private web page (web/approve) and signs by typing their name; the signed PDF is filed
 *     with the job and emailed to them and to you (Approvals tab)
 *   - Quoto's quote drafts: Claude's Gmail tool turns their links into Google redirects; every minute new ones get
 *     their direct links back, and a review copy is emailed to you (never sent to a client)
 *   - renames: rename a job on Jobo or in the Job column; Log, Receipts, Documents and the folder follow
 *   - Jobo Office also: Mark paid (branded client receipt), New quote (branded quote), Overdue (Gmail reminder
 *     draft to the client, never sent), Job file (branded private PDF), Close a job; Add material on a job
 *   - also: Change order and Deposit invoices (the final invoice subtracts deposits), Log miles (Mileage tab),
 *     quote follow-up drafts after 7 days, overdue drafts made automatically (each draft emails you a notice),
 *     and a monthly income / materials / mileage summary on the 1st
 *   - job life: Active (on Jobo) > Done (Jobo's Archive, still reopenable) > Closed (off Jobo, folder in Jobs > Closed)
 *
 * Setup (once):
 *   1. In the sheet: Extensions > Apps Script. Paste this file over the sample code and save.
 *   2. Change SYNC_KEY below to a secret word of your own. Save.
 *   3. Pick "setup" in the function menu at the top and click Run. Approve the permissions.
 *   4. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone. Deploy.
 *   5. Copy the web app URL (ends in /exec). In the bridgething phone app, open Job Clock's settings,
 *      paste it as "Sheet script URL", and enter the same SYNC_KEY as "Sync key".
 *   6. Open the receipt form (its link is in the Settings tab), click "Add question", choose
 *      "File upload", and title it exactly: Receipt photo
 *
 * Branded invoices need a second file: in Apps Script click + > Script, name it BrandedPdf, paste sheet/BrandedPdf.gs.
 * Then run testBrandedInvoice once and approve the new permission (it downloads fonts from this repo); it emails a sample.
 * Since Jobo 0.8.0: run testNewDocs once and approve Gmail (Overdue writes reminder drafts); it emails sample receipt, quote and job file.
 *
 * After changing this code later: Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy.
 * That keeps the same URL, so nothing changes on the Car Thing.
 */

var SYNC_KEY = 'change-me';

var TAB = { clients: 'Clients', jobs: 'Jobs', log: 'Log', receipts: 'Receipts', studio: 'Studio', weekly: 'Weekly', weeks: 'Weeks', settings: 'Settings', documents: 'Documents', mileage: 'Mileage', months: 'Months' };
var MILEAGE_HEADERS = ['Date', 'Job', 'Miles', 'Notes', 'ID'];
var MONTHS_HEADERS = ['Month', 'Invoiced', 'Paid (income)', 'Materials', 'Miles', 'Mileage deduction', 'Jobs closed'];
var SHOP = 'Shop';

// Only needed if this script is not attached to the sheet (made outside Extensions > Apps Script):
// paste the sheet's ID here (the long part of its URL between /d/ and /edit).
var SHEET_ID = '';

function ss_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  if (!SHEET_ID) throw new Error('Set SHEET_ID near the top of the script to your sheet\'s ID.');
  return SpreadsheetApp.openById(SHEET_ID);
}

// Jobs tab columns (1-based)
var J = { job: 1, client: 2, email: 3, address: 4, price: 5, status: 6, completed: 7, hours: 8, materials: 9, rate: 10, invoice: 11, notes: 12,
  reopened: 13, hoursBefore: 14, billExtra: 15, extraPrice: 16, extraInvoice: 17, folder: 18, quote: 19, paid: 20, changes: 21, deposit: 22 };
var JOB_HEADERS = ['Job', 'Client', 'Client email', 'Client address', 'Price', 'Status', 'Completed', 'Hours', 'Materials (in price)', 'Effective $/hr', 'Invoice', 'Notes',
  'Reopened', 'Hours before reopen', 'Bill extra work?', 'Extra price', 'Extra invoice', 'Drive folder', 'Quote', 'Paid', 'Change orders', 'Deposit'];
var STATUSES = ['Active', 'Done', 'Closed'];
var CLOSED = 'Closed';
var CLOSED_FOLDER = 'Closed';

// Documents tab (written by the lc8-documents skill): every invoice, quote and payment receipt
var D = { number: 1, type: 2, date: 3, job: 4, client: 5, amount: 6, related: 7, link: 8, notes: 9 };

// Studio tab: clock in / clock out at the physical studio, separate from job time
var STUDIO_HEADERS = ['Date', 'Clock in', 'Clock out', 'Hours', 'Auto clock-out', 'ID'];

// Receipts tab columns (1-based)
// Photo = link to the receipt file (photo, PDF or saved email). Receipt = Photo / PDF / Email / No receipt / Pending
var R = { date: 1, job: 2, vendor: 3, amount: 4, bill: 5, photo: 6, fileId: 7, notes: 8, what: 9, receipt: 10 };
var RECEIPT_HEADERS = ['Date', 'Job', 'Vendor', 'Amount', 'Add to invoice?', 'Photo', 'File ID', 'Notes', 'What was bought', 'Receipt'];
var NO_RECEIPT = 'No receipt', PENDING_RECEIPT = 'Pending';

var WEEKS_HEADERS = ['Week starting', 'Total hours', 'Job hours', 'Shop hours', 'Materials spent', 'Jobs completed', 'Completed job revenue', 'Studio hours'];

var Q = { job: 'Job', vendor: 'Vendor', amount: 'Amount', bill: 'Add to invoice?', notes: 'Notes', photo: 'Receipt photo' };

var SETTINGS_DEFAULTS = [
  ['Business name', 'Lucky Catalog 8'],
  ['Address line 1', ''],
  ['Address line 2', ''],
  ['Email', ''],
  ['Phone', ''],
  ['Zelle', ''],
  ['Venmo', ''],
  ['Venmo fee %', 1.9],
  ['Venmo fee fixed', 0.10],
  ['Payment instructions', ''],
  ['Payment terms', 'Due on receipt'],
  ['Invoice prefix', 'LC8-'],
  ['Next invoice number', 1001],
  ['Quote prefix', 'LC8-Q'],
  ['Next quote number', 1001],
  ['Receipt prefix', 'LC8-R'],
  ['Next receipt number', 1001],
  ['Overdue after (days)', 14],
  ['Day rate', 600],
  ['Quote follow-up after (days)', 7],
  ['Mileage rate', 0.725],
  ['Set-aside: self-employment %', 15.3],
  ['Set-aside: federal income %', 12],
  ['Set-aside: NY State %', 5.5],
  ['Set-aside: NYC %', 3.5],
  ['Client page', 'https://luckycatalog.github.io/jobclock/details/'],
  ['Pay page', 'https://luckycatalog.github.io/jobclock/pay/'],
  ['Approval page', 'https://luckycatalog.github.io/jobclock/approve/'],
  ['Approval page over ($)', 1000],
  ['Report email', ''],
  ['Receipt form', ''],
  ['Receipt form id', ''],
];

// ---------- setup ----------

function setup() {
  var ss = ss_();
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());

  var jobs = tab_(TAB.jobs, JOB_HEADERS);
  ensureStatusRule_(true);
  jobs.getRange(2, J.price, 999, 1).setNumberFormat('$#,##0.00');
  jobs.getRange(2, J.materials, 999, 2).setNumberFormat('$#,##0.00');
  jobs.getRange(2, J.completed, 999, 1).setNumberFormat('yyyy-mm-dd');

  var log = tab_(TAB.log, ['Date', 'Job', 'Task', 'Hours', 'Seconds', 'Type', 'ID', 'Logged at']);
  log.getRange('A2:A').setNumberFormat('yyyy-mm-dd');

  var studio = tab_(TAB.studio, STUDIO_HEADERS);
  studio.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  studio.getRange('B2:C').setNumberFormat('h:mm am/pm');
  ensureHeaders_();

  var receipts = tab_(TAB.receipts, RECEIPT_HEADERS);
  receipts.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  receipts.getRange('D2:D').setNumberFormat('$#,##0.00');

  tab_(TAB.weekly, ['Run the weekly report from the Apps Script, or wait for Sunday evening.']);
  tab_(TAB.weeks, WEEKS_HEADERS);

  var settings = tab_(TAB.settings, ['Setting', 'Value']);
  if (settings.getLastRow() < 2) settings.getRange(2, 1, SETTINGS_DEFAULTS.length, 2).setValues(SETTINGS_DEFAULTS);
  if (!getSetting_('Report email')) setSetting_('Report email', Session.getEffectiveUser().getEmail());

  // drop the empty default tab a new sheet starts with
  ss.getSheets().forEach(function (s) {
    if (/^Sheet\d*$/.test(s.getName()) && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  ensureForm_();
  installTriggers_();
  updateJobStats_();
  SpreadsheetApp.flush();
}

// newer versions add columns; this writes any missing headers without touching data.
function ensureHeaders_() {
  var ss = ss_();
  var fix = function (name, headers) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var have = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    if (have.join('|') !== headers.join('|')) sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  };
  fix(TAB.jobs, JOB_HEADERS);
  fix(TAB.weeks, WEEKS_HEADERS);
  fix(TAB.receipts, RECEIPT_HEADERS);
  if (!ss.getSheetByName(TAB.studio)) tab_(TAB.studio, STUDIO_HEADERS);
  if (!ss.getSheetByName(TAB.mileage)) tab_(TAB.mileage, MILEAGE_HEADERS).getRange('A2:A').setNumberFormat('yyyy-mm-dd');
}

function tab_(name, headers) {
  var ss = ss_();
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  var ss = ss_();
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('sundayReport').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(19).create();
  ScriptApp.newTrigger('monthlySummary').timeBased().onMonthDay(1).atHour(8).create();
  // invoices: Jobo marks a job Requested; Claude makes the branded PDF (see requestInvoice_)
  ScriptApp.newTrigger('onReceipt').forSpreadsheet(ss).onFormSubmit().create();
  // a script that isn't attached to the sheet doesn't get onEdit for free
  if (!SpreadsheetApp.getActiveSpreadsheet()) ScriptApp.newTrigger('onEdit').forSpreadsheet(ss).onEdit().create();
}

// ---------- settings ----------

function settingsMap_() {
  var sheet = ss_().getSheetByName(TAB.settings);
  var out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(function (r) { out[String(r[0]).trim()] = r[1]; });
  return out;
}

function getSetting_(key) {
  var v = settingsMap_()[key];
  return v === undefined || v === null ? '' : v;
}

function setSetting_(key, value) {
  var sheet = ss_().getSheetByName(TAB.settings);
  var last = sheet.getLastRow();
  var keys = last > 1 ? sheet.getRange(2, 1, last - 1, 1).getValues() : [];
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) {
      sheet.getRange(i + 2, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

// ---------- the Car Thing talks to these ----------

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.token !== SYNC_KEY) return reply_({ ok: false, error: 'wrong sync key' });
  var names = activeJobs_().map(function (j) { return j.name; });
  names.push(SHOP);
  return reply_({ ok: true, jobs: activeJobs_(), names: names, quotes: openQuotes_(), archive: archivedJobs_(), overdue: overdueInvoices_(), board: board_(), clients: clientNames_() });
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply_({ ok: false, error: 'bad request' });
  }
  // the public client details page: no sync key, only ever adds to the Clients tab
  if (body.action === 'clientDetails') return reply_(clientIntake_(body));
  // the public quote approval page: no sync key, every request needs that quote's own private link
  if (/^approv/.test(String(body.action || ''))) return reply_(approvalRequest_(body));
  // the public pay page: no sync key, it only reads how to pay the one invoice its private link is for
  if (body.action === 'payGet') return reply_(payGet_(body));
  if (body.token !== SYNC_KEY) return reply_({ ok: false, error: 'wrong sync key' });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = ss_();
    var log = ss.getSheetByName(TAB.log);
    var jobs = ss.getSheetByName(TAB.jobs);
    if (!log || !jobs) return reply_({ ok: false, error: 'run setup in the Apps Script first' });

    ensureHeaders_();
    if (body.action === 'receipt') {
      var r = addReceipt_(body);
      updateJobStats_();
      return reply_({ ok: true, saved: true, message: r.message });
    }

    var renamed = renameJobs_(body.renameJobs || []);
    var materials = addMaterials_(body.materials || []);
    var miles = addMiles_(body.miles || []);
    var added = addJobs_(jobs, body.newJobs || []);
    if (added) ensureJobFolders_();
    linkQuotes_(body.jobQuotes || []);
    var reopened = reopenJobs_(jobs, body.reopenJobs || []);
    var priced = setPrices_(jobs, body.prices || []);
    var received = logEntries_(log, body.entries || []);
    var studio = logStudio_(body.studio || []);
    var finished = markJobsDone_(jobs, body.doneJobs || []);
    var removed = deleteJobs_(jobs, log, body.deleteJobs || []);
    var closed = closeJobs_(body.closeJobs || []);
    if (received.length || added || finished || removed || reopened || priced || renamed || materials.length) updateJobStats_();
    if (added || finished || removed || reopened || renamed || closed.length) refreshJobChoices_();

    var result = { ok: true, received: received, studio: studio, materials: materials, miles: miles, closed: closed, jobs: activeJobs_(), archive: archivedJobs_(), quotes: openQuotes_() };
    lock.releaseLock();
    lock = null;
    // office actions from Jobo run after the data above is in
    if (body.run === 'report') { weeklyPdfNow(); result.ran = 'report'; }
    if (body.run === 'invoices') {
      result.ran = 'invoices';
      var inv;
      try {
        inv = requestInvoice_(body.job ? String(body.job) : '');
      } catch (err) {
        // stays "Requested"; hourly() tries again
        inv = { made: [], problems: [], already: '', requested: 1, error: String(err && err.message || err) };
      }
      result.invoices = inv.made.length;
      result.made = inv.made;
      result.problems = inv.problems;
      result.requested = inv.requested;
      result.already = inv.already;
      if (inv.error) result.invoiceError = inv.error;
    }
    if (body.run === 'job' && body.job) {
      result.ran = 'job';
      try { jobFileNow_(String(body.job)); } catch (err) { result.problems = [String(err && err.message || err)]; }
    }
    if (body.run === 'paid' && body.job) {
      result.ran = 'paid';
      try {
        var paid = markPaid_(String(body.job), String(body.method || ''));
        result.made = paid.made;
        result.problems = paid.problems;
        result.already = paid.already;
      } catch (err) { result.problems = [String(err && err.message || err)]; }
    }
    if (body.run === 'quotePaid' && body.quoteNumber) {
      result.ran = 'quotePaid';
      try {
        var qp = payQuoteDeposit_(String(body.quoteNumber), String(body.method || ''));
        result.made = qp.made;
        result.problems = qp.problems;
        result.already = qp.already;
        result.job = qp.job;
      } catch (err) { result.problems = [String(err && err.message || err)]; }
    }
    if (body.run === 'quote' && body.quote) {
      result.ran = 'quote';
      try {
        var q = makeQuote_(body.quote);
        result.made = q.made;
        result.problems = q.problems;
      } catch (err) { result.problems = [String(err && err.message || err)]; }
    }
    if (body.run === 'nudge' && body.invoice) {
      result.ran = 'nudge';
      try {
        var n = overdueDraft_(String(body.invoice));
        result.made = n.made;
        result.problems = n.problems;
      } catch (err) { result.problems = [String(err && err.message || err)]; }
    }
    if ((body.run === 'change' || body.run === 'deposit') && body.job) {
      result.ran = body.run;
      try {
        var x = body.run === 'change' ? makeChangeOrder_(String(body.job), body.change || {}) : makeDeposit_(String(body.job), Number(body.percent) || 0);
        result.made = x.made;
        result.problems = x.problems;
      } catch (err) { result.problems = [String(err && err.message || err)]; }
    }
    if (result.ran && result.ran !== 'report') {
      result.jobs = activeJobs_();
      result.archive = archivedJobs_();
      result.quotes = openQuotes_();
    }
    result.overdue = overdueInvoices_();
    result.board = board_();
    result.clients = clientNames_();
    return reply_(result);
  } finally {
    if (lock) lock.releaseLock();
  }
}

// prices set on Jobo
function setPrices_(jobs, list) {
  if (!list.length || jobs.getLastRow() < 2) return 0;
  var want = {};
  list.forEach(function (p) { if (p && p.job) want[currentName_(p.job).toLowerCase()] = Number(p.price) || 0; });
  var names = jobs.getRange(2, J.job, jobs.getLastRow() - 1, 1).getValues();
  var count = 0;
  names.forEach(function (r, i) {
    var key = String(r[0]).trim().toLowerCase();
    if (key in want) { jobs.getRange(i + 2, J.price).setValue(want[key]); count++; }
  });
  return count;
}

// a finished job pulled back from the archive. hours so far are kept as the original hours,
// and Jobo says whether the extra work gets its own invoice (and for how much).
function reopenJobs_(jobs, list) {
  if (!list.length || jobs.getLastRow() < 2) return 0;
  var want = {};
  list.forEach(function (x) { if (x && x.job) want[currentName_(x.job).toLowerCase()] = x; });
  var n = jobs.getLastRow() - 1;
  var data = jobs.getRange(2, 1, n, JOB_HEADERS.length).getValues();
  var secs = secondsByJob_();
  var count = 0;
  data.forEach(function (r, i) {
    var name = String(r[J.job - 1]).trim();
    var x = want[name.toLowerCase()];
    if (!x) return;
    var row = i + 2;
    var prevExtra = r[J.extraInvoice - 1];
    if (prevExtra) jobs.getRange(row, J.notes).setValue(String(r[J.notes - 1] || '') + ' | earlier extra invoice: ' + prevExtra);
    jobs.getRange(row, J.status).setValue('Active');
    jobs.getRange(row, J.completed).clearContent();
    jobs.getRange(row, J.reopened).setValue(new Date());
    jobs.getRange(row, J.hoursBefore).setValue(Math.round(((secs[name] || 0) / 3600) * 100) / 100);
    jobs.getRange(row, J.billExtra).setValue(x.bill ? 'Yes' : 'No');
    jobs.getRange(row, J.extraPrice).setValue(x.bill ? Number(x.price) || 0 : '');
    jobs.getRange(row, J.extraInvoice).clearContent();
    count++;
  });
  return count;
}

function archivedJobs_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return [];
  var totals = secondsByJob_();
  var bills = billing_();
  var out = [];
  jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var name = String(r[J.job - 1]).trim();
    if (!name || String(r[J.status - 1]).trim().toLowerCase() !== 'done') return;
    var done = asDate_(r[J.completed - 1]);
    var b = bills[name.toLowerCase()] || { invoiced: 0, unpaid: 0, unpaidNumbers: [] };
    out.push({ name: name, totalSeconds: totals[name] || 0, price: Number(r[J.price - 1]) || 0, completed: done ? done.getTime() : 0,
      invoiced: b.invoiced, unpaid: b.unpaid, unpaidNumbers: b.unpaidNumbers });
  });
  out.sort(function (a, b) { return b.completed - a.completed; });
  return out.slice(0, 40);
}

// studio clock in / out from Jobo, deduped by id
function logStudio_(list) {
  if (!list.length) return [];
  var sheet = ss_().getSheetByName(TAB.studio);
  var seen = {};
  if (sheet.getLastRow() > 1) sheet.getRange(2, 6, sheet.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
  var got = [];
  var rows = [];
  list.forEach(function (x) {
    if (!x || !x.id) return;
    got.push(x.id);
    if (seen[x.id]) return;
    seen[x.id] = true;
    var a = new Date(x['in']), b = new Date(x.out);
    if (isNaN(a) || isNaN(b) || b <= a) return;
    var day = new Date(a.getFullYear(), a.getMonth(), a.getDate());
    rows.push([day, a, b, Math.round(((b - a) / 3600000) * 100) / 100, x.auto ? 'Yes' : '', x.id]);
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  return got;
}

// a receipt from the Siri shortcut, Jobo or a forwarded email.
// b: { job, vendor, amount, bill, what, notes, file|photo (base64), fileType|photoType, receipt: 'none'|'pending' }
// the file goes in the job's own Drive folder (Jobs tab "Drive folder" column) > Receipts,
// or Lucky Catalog 8 > Receipts when the job has no folder yet. A file for a job + amount that Jobo logged
// as "receipt coming" fills in that row instead of adding a second one. No file = logged as "No receipt".
function addReceipt_(b) {
  var amount = Math.round((Number(String(b.amount || '').replace(/[^0-9.]/g, '')) || 0) * 100) / 100;
  var job = b.noJob ? '' : currentName_(b.job || SHOP);
  var bill = /^(y|yes|true|1)$/i.test(String(b.bill || '').trim()) ? 'Yes' : 'No';
  var vendor = String(b.vendor || '').trim();
  var what = String(b.what || '').trim();
  var notes = String(b.notes || '').trim();
  if (/^(no|none|nothing|no notes?|skip)\.?$/i.test(notes)) notes = '';
  var file = null, kind = '';
  if (b.blob) {
    file = child_(receiptParent_(job), 'Receipts').createFile(b.blob);
    kind = b.kind || receiptKind_(b.blob.getContentType());
  } else if (b.file || b.photo) {
    var data = String(b.file || b.photo).replace(/^data:([^;,]+)[^,]*,/, '').replace(/\s/g, '');
    var bytes = Utilities.base64Decode(data);
    var type = String(b.fileType || b.photoType || '') || sniffType_(bytes);
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm');
    var ext = type === 'application/pdf' ? '.pdf' : type === 'image/png' ? '.png' : type === 'image/heic' ? '.heic' : '.jpg';
    var blob = Utilities.newBlob(bytes, type, stamp + ' ' + job + (vendor ? ' ' + vendor : '') + ext);
    file = child_(receiptParent_(job), 'Receipts').createFile(blob);
    kind = receiptKind_(type);
  }
  var receipt = file ? kind : String(b.receipt || '') === 'pending' ? PENDING_RECEIPT : NO_RECEIPT;
  var sheet = ss_().getSheetByName(TAB.receipts);
  var money = '$' + amount.toFixed(2);

  if (file) {
    var row = pendingReceiptRow_(sheet, job, amount);
    if (row) {
      var have = sheet.getRange(row, 1, 1, RECEIPT_HEADERS.length).getValues()[0];
      sheet.getRange(row, R.photo, 1, 2).setValues([[file.getUrl(), file.getId()]]);
      sheet.getRange(row, R.receipt).setValue(kind);
      if (!String(have[R.vendor - 1]).trim() && vendor) sheet.getRange(row, R.vendor).setValue(vendor);
      if (!String(have[R.what - 1]).trim() && what) sheet.getRange(row, R.what).setValue(what);
      if (notes) sheet.getRange(row, R.notes).setValue([String(have[R.notes - 1]).trim(), notes].filter(String).join(' · '));
      return { message: 'Receipt added to the ' + money + ' for ' + job + ' you logged on Jobo.', row: row };
    }
  }
  sheet.appendRow([new Date(), job, vendor, amount, bill, file ? file.getUrl() : '', file ? file.getId() : '', notes, what, receipt]);
  var message = 'Saved ' + money + (vendor ? ' at ' + vendor : '') + ' for ' + (job || 'no job yet') + (bill === 'Yes' ? ', on the invoice' : '') +
    (file ? ', with ' + (kind === 'Photo' ? 'photo' : kind === 'PDF' ? 'PDF' : 'the email') + '.' : receipt === PENDING_RECEIPT ? ', receipt to come.' : ', no receipt.');
  return { message: message, row: sheet.getLastRow() };
}

// ---------- receipts by email ----------
// forward a digital receipt (or any email with a receipt photo/PDF attached) to your address with +receipts,
// e.g. you+receipts@gmail.com. Type the job at the top (and the amount, and "invoice" to bill it), or put
// them in the subject. Runs hourly; checkReceiptEmails() runs it now.
var RECEIPT_LABEL = 'Receipts/Logged';

function receiptAddress_() {
  var me = Session.getEffectiveUser().getEmail();
  return me.replace('@', '+receipts@');
}

function checkReceiptEmails() {
  var label = GmailApp.getUserLabelByName(RECEIPT_LABEL) || GmailApp.createLabel(RECEIPT_LABEL);
  var threads = GmailApp.search('to:' + receiptAddress_() + ' newer_than:14d', 0, 30);
  var props = PropertiesService.getScriptProperties();
  var seen = [];
  try { seen = JSON.parse(props.getProperty('receiptMsgIds') || '[]'); } catch (err) {}
  var names = receiptJobNames_();
  var logged = [];
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var to = (m.getTo() + ',' + m.getCc()).toLowerCase();
      if (to.indexOf(receiptAddress_().toLowerCase()) < 0 || seen.indexOf(m.getId()) >= 0) return;
      seen.push(m.getId());
      props.setProperty('receiptMsgIds', JSON.stringify(seen.slice(-500)));
      try {
        var r = parseReceiptEmail_(m, names);
        var res = addReceipt_(r);
        logged.push(res.message + (r.noJob ? ' Pick its job on the Receipts tab (row ' + res.row + ').' : ''));
      } catch (err) {
        logged.push('Could not log "' + m.getSubject() + '": ' + err);
      }
    });
    t.addLabel(label);
  });
  if (logged.length) {
    updateJobStats_();
    MailApp.sendEmail({ to: reportEmail_(), subject: logged.length + ' emailed receipt' + (logged.length > 1 ? 's' : '') + ' logged',
      htmlBody: '<ul>' + logged.map(function (x) { return '<li>' + escape_(x) + '</li>'; }).join('') + '</ul><p>Fix anything wrong on the Receipts tab.</p>' });
  }
  return logged;
}

// every job name on the Jobs tab, longest first, so "Smith railing" wins over "Smith"
function receiptJobNames_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  var names = jobs ? jobNames_(jobs) : [];
  names.push(SHOP);
  return names.sort(function (a, b) { return b.length - a.length; });
}

// pure text parsing, kept apart from Gmail so it can be tested: { subject, body, from } -> receipt fields
function parseReceiptText_(subject, body, from, names) {
  var marker = /^-{3,}\s*Forwarded message|^Begin forwarded message|^From:\s/im;
  var cut = body.search(marker);
  var subj = String(subject || '').replace(/^\s*((fwd?|fw|re)\s*:\s*)+/i, '').trim();
  // forwarded: what you typed above the forward is yours. not forwarded: the subject and first lines are yours
  var mine = cut >= 0 ? body.slice(0, cut).trim() : (subj + '\n' + body.slice(0, 300)).trim();
  var original = cut >= 0 ? body.slice(cut) : body;
  var note = mine || subj;
  var hay = (mine + '\n' + subj).toLowerCase();

  var job = '';
  for (var i = 0; i < names.length; i++) {
    var n = names[i].toLowerCase();
    if (n && new RegExp('(^|[^a-z0-9])' + n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '([^a-z0-9]|$)').test(hay)) { job = names[i]; break; }
  }

  var amount = 0;
  var typed = /\$\s?(\d[\d,]*(?:\.\d{1,2})?)|(?:^|\s)(\d[\d,]*\.\d{2})(?:\s|$)/.exec(mine);
  if (typed) amount = Number((typed[1] || typed[2]).replace(/,/g, ''));
  if (!amount) {
    var best = 0, any = 0, re = /\$\s?(\d[\d,]*\.\d{2})/g, mm;
    original.split(/\n/).forEach(function (line) {
      var isTotal = /\btotal\b/i.test(line) && !/sub\s?-?total|savings|discount|tax\b(?!.*total)/i.test(line);
      while ((mm = re.exec(line))) {
        var v = Number(mm[1].replace(/,/g, ''));
        if (isTotal && v > best) best = v;
        if (v > any) any = v;
      }
    });
    amount = best || any;
  }

  var vendor = '';
  var fwdFrom = /^From:\s*"?([^"<\n]+?)"?\s*(?:<([^>\n]+)>)?\s*$/im.exec(original);
  var personal = /@(gmail|googlemail|icloud|me|mac|yahoo|hotmail|outlook|aol)\./i.test(String(from || ''));
  var raw = fwdFrom ? fwdFrom[1] : personal ? '' : String(from || '').replace(/<[^>]*>/, '').replace(/"/g, '');
  vendor = raw.trim();
  if (/@/.test(vendor)) vendor = vendor.replace(/^.*@/, '').replace(/\.(com|net|org|co|us)$/i, '');

  var bill = /\b(invoice|bill it|bill)\b/i.test(mine) ? 'Yes' : 'No';
  var what = note.replace(/\$?\s?\d[\d,]*(\.\d{1,2})?/g, ' ').replace(/\b(invoice|bill it|bill|receipt|for)\b/gi, ' ');
  if (job) what = what.replace(new RegExp(job.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'ig'), ' ');
  what = what.replace(/\s+/g, ' ').replace(/^[\s,.:;-]+|[\s,.:;-]+$/g, '');
  if (!what) what = subj;
  return { job: job, noJob: !job, amount: amount, vendor: vendor, bill: bill, what: what.slice(0, 120) };
}

function parseReceiptEmail_(m, names) {
  var r = parseReceiptText_(m.getSubject(), m.getPlainBody() || '', m.getFrom(), names);
  var files = m.getAttachments({ includeInlineImages: false }).filter(function (a) {
    return /^application\/pdf$|^image\//.test(a.getContentType()) && a.getSize() > 5000;
  });
  var stamp = Utilities.formatDate(m.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm');
  var base = stamp + ' ' + (r.job || 'receipt') + (r.vendor ? ' ' + r.vendor : '');
  if (files.length) {
    r.blob = files[0].copyBlob().setName(base + (files[0].getContentType() === 'application/pdf' ? '.pdf' : '.jpg'));
  } else {
    var html = '<p style="font:12px sans-serif;color:#555">From: ' + escape_(m.getFrom()) + '<br>Date: ' + escape_(String(m.getDate())) + '<br>Subject: ' + escape_(m.getSubject()) + '</p>' + m.getBody();
    r.blob = Utilities.newBlob(html, 'text/html', base + '.html').getAs('application/pdf').setName(base + ' (email).pdf');
    r.kind = 'Email';
  }
  r.notes = files.length > 1 ? files.length + ' attachments in the email' : '';
  return r;
}

function receiptKind_(type) {
  type = String(type || '');
  return type === 'application/pdf' ? 'PDF' : /^image\//.test(type) ? 'Photo' : 'Email';
}

function sniffType_(bytes) {
  var b = function (i) { return (bytes[i] + 256) % 256; };
  if (bytes.length > 4 && b(0) === 0x25 && b(1) === 0x50 && b(2) === 0x44 && b(3) === 0x46) return 'application/pdf';
  if (bytes.length > 4 && b(0) === 0x89 && b(1) === 0x50 && b(2) === 0x4e && b(3) === 0x47) return 'image/png';
  return 'image/jpeg';
}

// newest "Pending" row for this job (same amount, or any amount when none was given)
function pendingReceiptRow_(sheet, job, amount) {
  if (sheet.getLastRow() < 2) return 0;
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, RECEIPT_HEADERS.length).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (String(r[R.receipt - 1]).trim() !== PENDING_RECEIPT) continue;
    if (String(r[R.job - 1]).trim().toLowerCase() !== job.toLowerCase()) continue;
    if (amount && Math.abs((Number(r[R.amount - 1]) || 0) - amount) > 0.005) continue;
    return i + 2;
  }
  return 0;
}

// the job's Drive folder from the Jobs tab, if it has one
function receiptParent_(job) {
  var biz = String(getSetting_('Business name') || 'Lucky Catalog 8');
  var fallback = child_(DriveApp.getRootFolder(), biz);
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return fallback;
  var headers = jobs.getRange(1, 1, 1, jobs.getLastColumn()).getValues()[0];
  var col = headers.indexOf('Drive folder');
  if (col < 0) return fallback;
  var rows = jobs.getRange(2, 1, jobs.getLastRow() - 1, col + 1).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() !== job.toLowerCase()) continue;
    var m = /folders\/([-\w]{20,})/.exec(String(rows[i][col])) || /^([-\w]{20,})$/.exec(String(rows[i][col]).trim());
    if (!m) return fallback;
    try { return DriveApp.getFolderById(m[1]); } catch (err) { return fallback; }
  }
  return fallback;
}

function addJobs_(jobs, names) {
  var existing = {};
  jobNames_(jobs).forEach(function (n) { existing[n.toLowerCase()] = true; });
  var added = 0;
  names.forEach(function (raw) {
    var name = String(raw || '').trim();
    if (!name || name === SHOP || existing[name.toLowerCase()]) return;
    existing[name.toLowerCase()] = true;
    forgetRename_(name);
    var row = new Array(JOB_HEADERS.length).fill('');
    row[J.job - 1] = name;
    row[J.status - 1] = 'Active';
    row[J.notes - 1] = 'added on the Car Thing';
    jobs.appendRow(row);
    added++;
  });
  return added;
}

// marked done on the Car Thing: same as picking Done in the Status column.
function markJobsDone_(jobs, names) {
  if (!names.length || jobs.getLastRow() < 2) return 0;
  var want = {};
  names.forEach(function (n) { want[currentName_(n).toLowerCase()] = true; });
  var n = jobs.getLastRow() - 1;
  var data = jobs.getRange(2, 1, n, JOB_HEADERS.length).getValues();
  var count = 0;
  data.forEach(function (r, i) {
    if (!want[String(r[J.job - 1]).trim().toLowerCase()]) return;
    if (!isFinished_(r[J.status - 1])) jobs.getRange(i + 2, J.status).setValue('Done');
    if (!r[J.completed - 1]) jobs.getRange(i + 2, J.completed).setValue(new Date());
    count++;
  });
  return count;
}

// deleted on the Car Thing: the job row and every hour logged against it are removed. receipts stay.
function deleteJobs_(jobs, log, names) {
  if (!names.length) return 0;
  var gone = {};
  names.forEach(function (n) { gone[currentName_(n).toLowerCase()] = true; });
  var hit = function (v) { return gone[String(v).trim().toLowerCase()] === true; };
  var count = 0;
  for (var r = jobs.getLastRow(); r >= 2; r--) {
    if (hit(jobs.getRange(r, J.job).getValue())) {
      jobs.deleteRow(r);
      count++;
    }
  }
  var last = log.getLastRow();
  if (last > 1) {
    var width = log.getLastColumn();
    var rows = log.getRange(2, 1, last - 1, width).getValues();
    var keep = rows.filter(function (row) { return !(hit(row[1]) && String(row[5]) !== 'Shop'); });
    if (keep.length !== rows.length) {
      log.getRange(2, 1, last - 1, width).clearContent();
      if (keep.length) log.getRange(2, 1, keep.length, width).setValues(keep);
      count++;
    }
  }
  return count;
}

function logEntries_(log, entries) {
  // ids already written, so a retried sync never double-logs
  var seen = {};
  var last = log.getLastRow();
  if (last > 1) log.getRange(2, 7, last - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });

  var received = [];
  var rows = [];
  entries.forEach(function (en) {
    if (!en || !en.id) return;
    received.push(en.id);
    if (seen[en.id]) return;
    seen[en.id] = true;
    rows.push([
      parseDay_(en.date),
      currentName_(en.job),
      en.task,
      Math.round((en.seconds / 3600) * 100) / 100,
      en.seconds,
      en.kind === 'shop' ? 'Shop' : 'Job',
      en.id,
      en.loggedAt,
    ]);
  });
  if (rows.length) log.getRange(log.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  return received;
}

function activeJobs_() {
  var ss = ss_();
  var jobs = ss.getSheetByName(TAB.jobs);
  var totals = secondsByJob_();
  var bills = billing_();
  var out = [];
  if (jobs && jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
      var name = String(r[J.job - 1]).trim();
      if (!name || name === SHOP) return;
      if (isFinished_(r[J.status - 1])) return;
      out.push({ name: name, totalSeconds: totals[name] || 0, price: Number(r[J.price - 1]) || 0, extraPrice: String(r[J.billExtra - 1]) === 'Yes' ? Number(r[J.extraPrice - 1]) || 0 : 0, reopened: !!r[J.reopened - 1],
        unpaid: (bills[name.toLowerCase()] || {}).unpaid || 0, unpaidNumbers: (bills[name.toLowerCase()] || {}).unpaidNumbers || [] });
    });
  }
  return out;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- jobs ----------

function jobNames_(jobs) {
  if (jobs.getLastRow() < 2) return [];
  return jobs.getRange(2, J.job, jobs.getLastRow() - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(function (n) { return n; });
}

function secondsByJob_() {
  var log = ss_().getSheetByName(TAB.log);
  var totals = {};
  if (log && log.getLastRow() > 1) {
    log.getRange(2, 2, log.getLastRow() - 1, 4).getValues().forEach(function (r) {
      var name = String(r[0]);
      totals[name] = (totals[name] || 0) + Number(r[3] || 0);
    });
  }
  return totals;
}

function receiptRows_() {
  var sheet = ss_().getSheetByName(TAB.receipts);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, RECEIPT_HEADERS.length).getValues().map(function (r) {
    return {
      date: r[R.date - 1],
      job: String(r[R.job - 1]).trim(),
      vendor: String(r[R.vendor - 1]),
      amount: Number(r[R.amount - 1]) || 0,
      bill: String(r[R.bill - 1]).trim().toLowerCase() === 'yes',
      photo: String(r[R.photo - 1]),
      fileId: String(r[R.fileId - 1]),
      notes: String(r[R.notes - 1]),
      what: String(r[R.what - 1] || ''),
      receipt: String(r[R.receipt - 1] || ''),
    };
  });
}

// hours, materials kept inside the price, and effective $/hr, written as values so they never break.
function updateJobStats_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return;
  var n = jobs.getLastRow() - 1;
  var data = jobs.getRange(2, 1, n, JOB_HEADERS.length).getValues();
  var secs = secondsByJob_();
  var inPrice = {};
  receiptRows_().forEach(function (r) { if (!r.bill) inPrice[r.job] = (inPrice[r.job] || 0) + r.amount; });
  var changes = {};
  try { changes = changeOrderTotals_(); } catch (err) {}

  var out = data.map(function (r) {
    var name = String(r[J.job - 1]).trim();
    if (!name) return ['', '', ''];
    var hours = Math.round(((secs[name] || 0) / 3600) * 100) / 100;
    var mats = inPrice[name] || 0;
    var price = (Number(r[J.price - 1]) || 0) + (String(r[J.billExtra - 1]) === 'Yes' ? Number(r[J.extraPrice - 1]) || 0 : 0) + (changes[name.toLowerCase()] || 0);
    var rate = hours > 0 && price > 0 ? Math.round(((price - mats) / hours) * 100) / 100 : '';
    return [hours, mats || '', rate];
  });
  jobs.getRange(2, J.hours, n, 3).setValues(out);
}

// marking a job Done stamps its completion date; switching back clears it.
function onEdit(e) {
  var sheet = e.range.getSheet();
  if (sheet.getName() !== TAB.jobs || e.range.getRow() < 2 || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;
  // renaming a job in the sheet carries its hours, receipts, documents and Drive folder over
  if (e.range.getColumn() === J.job) {
    var from = String(e.oldValue || '').trim(), to = String(e.value || '').trim();
    if (from && to && from !== to) {
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { carryRename_(from, to); updateJobStats_(); refreshJobChoices_(); } finally { lock.releaseLock(); }
    }
    return;
  }
  // a quote number typed into the Quote column is linked right away
  if (e.range.getColumn() === J.quote) {
    if (String(e.value || '').trim()) { ensureJobFolders_(); fileLinkedQuotes_(); }
    return;
  }
  if (e.range.getColumn() !== J.status) return;
  var completed = sheet.getRange(e.range.getRow(), J.completed);
  if (isFinished_(e.value)) {
    if (!completed.getValue()) completed.setValue(new Date());
  } else {
    completed.clearContent();
  }
  // Closed files the job's folder in Jobs > Closed; any other status brings it back
  if (isClosed_(e.value) || isClosed_(e.oldValue)) {
    var jobName = String(sheet.getRange(e.range.getRow(), J.job).getValue()).trim();
    try { syncClosedFolders_(); refreshJobChoices_(); } catch (err) {}
    if (jobName) jobFileDone_(jobName, false);
    if (isClosed_(e.value)) soon_('makeClosedJobFiles');
  }
}

function hourly() {
  removeTrigger_('mondayInvoices');
  try { ensureSettings_(); } catch (err) { console.error('settings: ' + err); }
  try { ensurePayLinks_(); } catch (err) { console.error('pay links: ' + err); }
  try { syncClients_(); } catch (err) { console.error('clients: ' + err); }
  try { ensureClientForm_(); } catch (err) { console.error('client form: ' + err); }
  // before clientEmailsFromReplies_, so an approval from a new address is still seen as new
  try { checkSignedDrawings(); } catch (err) { console.error('signed drawings: ' + err); }
  try { clientEmailsFromReplies_(); } catch (err) { console.error('client replies: ' + err); }
  try { approvalChecks_(); } catch (err) { console.error('approvals: ' + err); }
  try { taxChecks_(); } catch (err) { console.error('taxes: ' + err); }
  updateJobStats_();
  refreshJobChoices_();
  ensureJobFolders_();
  fileLinkedQuotes_();
  ensureStatusRule_();
  try { syncClosedFolders_(); } catch (err) { console.error('closed folders: ' + err); }
  try { makeClosedJobFiles(); } catch (err) { console.error('closed job files: ' + err); }
  try { ensureMonthlyTrigger_(); } catch (err) { console.error('monthly trigger: ' + err); }
  try { ensureDraftLinksTrigger_(); } catch (err) { console.error('draft links trigger: ' + err); }
  try { dailyDrafts_(); } catch (err) { console.error('daily drafts: ' + err); }
  try { makeRequestedInvoices_(); } catch (err) { console.error('invoices: ' + err); }
  try { checkReceiptEmails(); } catch (err) { console.error('receipt emails: ' + err); }
}

// ---------- quotes, Drive folders and renames ----------

// the Jobs folder in Drive (Settings > "Jobs folder (Drive)"), or Lucky Catalog 8 > Jobs
function jobsFolder_() {
  var link = String(getSetting_('Jobs folder (Drive)') || '');
  var m = /folders\/([-\w]{20,})/.exec(link) || /^([-\w]{20,})$/.exec(link.trim());
  if (m) {
    try { return DriveApp.getFolderById(m[1]); } catch (err) {}
  }
  return child_(child_(DriveApp.getRootFolder(), String(getSetting_('Business name') || 'Lucky Catalog 8')), 'Jobs');
}

function idFromUrl_(url) {
  var m = /\/d\/([-\w]{20,})/.exec(url) || /[?&]id=([-\w]{20,})/.exec(url) || /folders\/([-\w]{20,})/.exec(url) || /^([-\w]{20,})$/.exec(String(url).trim());
  return m ? m[1] : '';
}

// every job gets its own folder in Jobs the first time the script sees it (a folder that
// already has the job's name is reused). nothing is ever moved out or trashed here.
function ensureJobFolders_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return 0;
  var n = jobs.getLastRow() - 1;
  var names = jobs.getRange(2, J.job, n, 1).getValues();
  var links = jobs.getRange(2, J.folder, n, 1).getValues();
  var parent = null, made = 0;
  names.forEach(function (r, i) {
    var name = String(r[0]).trim();
    if (!name || name === SHOP || String(links[i][0]).trim()) return;
    if (!parent) parent = jobsFolder_();
    jobs.getRange(i + 2, J.folder).setValue(child_(parent, name).getUrl());
    made++;
  });
  return made;
}

function documentRows_() {
  var sheet = ss_().getSheetByName(TAB.documents);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues().map(function (r, i) {
    return { row: i + 2, number: String(r[D.number - 1]).trim(), type: String(r[D.type - 1]).trim().toLowerCase(), date: r[D.date - 1], job: String(r[D.job - 1]).trim(),
      client: String(r[D.client - 1]).trim(), amount: Number(String(r[D.amount - 1]).replace(/[^0-9.]/g, '')) || 0, related: String(r[D.related - 1]).trim(), link: String(r[D.link - 1]).trim(), notes: String(r[D.notes - 1]) };
  });
}

function linkedQuotes_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  var out = {};
  if (!jobs || jobs.getLastRow() < 2) return out;
  jobs.getRange(2, J.quote, jobs.getLastRow() - 1, 1).getValues().forEach(function (r) {
    String(r[0]).split(/[,\s]+/).forEach(function (q) { if (q) out[q.toUpperCase()] = true; });
  });
  return out;
}

// quotes not tied to a job yet, newest first, for Jobo's new-job screen.
// a quote whose Notes say declined, lost or dead is left out.
function openQuotes_() {
  try {
    var taken = linkedQuotes_();
    return documentRows_()
      .filter(function (d) { return d.type === 'quote' && d.number && !taken[d.number.toUpperCase()] && !/declin|lost|dead|cancel/i.test(d.notes); })
      .reverse()
      .slice(0, 20)
      .map(function (d) {
        var m = /(\d+)% deposit \$([\d,]+(?:\.\d+)?)/.exec(d.notes || '');
        return { number: d.number, job: d.job || quoteTitle_(d.notes), client: d.client, amount: d.amount,
          deposit: m ? Number(m[2].replace(/,/g, '')) || 0 : 0, depositPct: m ? Number(m[1]) : 0 };
      });
  } catch (err) {
    return [];
  }
}

// Jobo says "this new job came from quote LC8-Q1004": fill the Quote column, and the
// client and price if they are still empty. the quote's file is moved into the job's folder by fileLinkedQuotes_.
function linkQuotes_(list) {
  if (!list.length) return 0;
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return 0;
  var docs = {};
  documentRows_().forEach(function (d) { if (d.type === 'quote') docs[d.number.toUpperCase()] = d; });
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  var count = 0;
  list.forEach(function (x) {
    if (!x || !x.job || !x.quote) return;
    var name = currentName_(x.job).toLowerCase();
    var q = docs[String(x.quote).trim().toUpperCase()];
    data.forEach(function (r, i) {
      if (String(r[J.job - 1]).trim().toLowerCase() !== name) return;
      var row = i + 2;
      var have = String(r[J.quote - 1]).trim();
      var number = q ? q.number : String(x.quote).trim();
      if (have.toUpperCase().indexOf(number.toUpperCase()) < 0) jobs.getRange(row, J.quote).setValue(have ? have + ', ' + number : number);
      if (q && !String(r[J.client - 1]).trim() && q.client) jobs.getRange(row, J.client).setValue(q.client);
      if (q && !(Number(r[J.price - 1]) > 0) && q.amount > 0) jobs.getRange(row, J.price).setValue(q.amount);
      count++;
    });
  });
  if (count) fileLinkedQuotes_();
  return count;
}

// for every job with a Quote: the quote's row in Documents gets the job's name, and its PDF
// moves from Quotes into the job's folder. safe to run again; it only acts on what is out of place.
function fileLinkedQuotes_() {
  var ss = ss_();
  var jobs = ss.getSheetByName(TAB.jobs);
  var docsSheet = ss.getSheetByName(TAB.documents);
  if (!jobs || !docsSheet || jobs.getLastRow() < 2) return 0;
  var byNumber = {};
  var drawings = [];
  documentRows_().forEach(function (d) {
    if (d.number) byNumber[d.number.toUpperCase()] = d;
    if (isSignOff_(d.type) && !d.job) drawings.push(d);
  });
  var moved = 0;
  jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var name = String(r[J.job - 1]).trim();
    var folderId = idFromUrl_(String(r[J.folder - 1]));
    if (!name) return;
    String(r[J.quote - 1]).split(/[,\s]+/).forEach(function (num) {
      var d = byNumber[num.toUpperCase()];
      if (!d) return;
      if (d.job !== name) {
        docsSheet.getRange(d.row, D.job).setValue(name);
        if (d.job) docsSheet.getRange(d.row, D.notes).setValue((d.notes ? d.notes + ' | ' : '') + 'quoted as ' + d.job);
        d.job = name;
      }
      quoteDeposit_(d, name, byNumber, docsSheet);
      // signed drawings, approval emails and signed approvals that came in before this was a job
      drawings.forEach(function (w) {
        if (w.job || !folderId || w.related.toUpperCase() !== num.toUpperCase()) return;
        try {
          var f = DriveApp.getFileById(idFromUrl_(w.link));
          f.moveTo(DriveApp.getFolderById(folderId));
          f.setName(f.getName().replace(/^(\d{4}-\d\d-\d\d) .* - ((?:Signed drawing|Approval email|Signed approval)( \d+)?\.\w+)$/, function (all, day, rest) { return day + ' ' + name + ' - ' + rest; }));
          docsSheet.getRange(w.row, D.job).setValue(name);
          w.job = name;
          moved++;
        } catch (err) { console.error('signed drawing ' + w.number + ': ' + err); }
      });
      var fileId = idFromUrl_(d.link);
      if (!folderId || !fileId) return;
      try {
        var file = DriveApp.getFileById(fileId);
        var parents = file.getParents();
        var inside = false;
        while (parents.hasNext()) if (parents.next().getId() === folderId) inside = true;
        if (!inside) { file.moveTo(DriveApp.getFolderById(folderId)); moved++; }
      } catch (err) {
        // a file the script can't reach stays where it is; the link in Documents still works
      }
    });
  });
  return moved;
}

// a quote that asked for a deposit ("| 50% deposit $1,200.00" in its Notes) gets a deposit record once it is a job:
// an Invoice row "<quote>-D" with no PDF and nothing sent, so Mark paid can receipt it and the final invoice subtracts it
function quoteDeposit_(d, name, byNumber, docsSheet) {
  if (d.type !== 'quote') return;
  var m = /(\d+)% deposit \$([\d,]+(?:\.\d+)?)/.exec(d.notes || '');
  if (!m) return;
  var number = d.number + '-D';
  if (byNumber[number.toUpperCase()]) return;
  var amount = Number(m[2].replace(/,/g, '')) || 0;
  if (!(amount > 0)) return;
  docsSheet.appendRow([number, 'Invoice', today_(), name, d.client, amount, d.number, '', 'Deposit ' + m[1] + '% asked on quote ' + d.number + ' (no invoice sent)']);
  byNumber[number.toUpperCase()] = { number: number, type: 'invoice', job: name };
  var j = jobRow_(name);
  if (j && !String(j.r[J.deposit - 1] || '').trim()) j.jobs.getRange(j.row, J.deposit).setValue(number);
}

// Office > Mark paid on a quote that asked for a deposit: the client paid, so the quote becomes a job (folder,
// client, price, Quote link, deposit record) and the deposit gets its receipt, client draft and review email.
// a quote that is already a job just marks that job's deposit paid, so it never makes a second job.
function payQuoteDeposit_(number, method) {
  var key = String(number || '').trim().toUpperCase();
  var d = documentRows_().filter(function (x) { return x.type === 'quote' && x.number && x.number.toUpperCase() === key; })[0];
  if (!d) return { made: [], problems: ['no quote ' + number], already: '' };
  if (!/(\d+)% deposit \$/.test(d.notes || '')) return { made: [], problems: [d.number + ' has no deposit; add it with + New job'], already: '' };
  var jobs = ss_().getSheetByName(TAB.jobs);
  var name = '';
  if (jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
      if (!name && String(r[J.quote - 1]).toUpperCase().split(/[,\s]+/).indexOf(key) >= 0) name = String(r[J.job - 1]).trim();
    });
  }
  if (!name) {
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var title = String(d.job || quoteTitle_(d.notes) || d.client || d.number).trim();
      var taken = {};
      jobNames_(jobs).forEach(function (n) { taken[n.toLowerCase()] = true; });
      name = taken[title.toLowerCase()] ? title + ' (' + d.number + ')' : title;
      addJobs_(jobs, [name]);
      var j = jobRow_(name);
      if (j) j.jobs.getRange(j.row, J.notes).setValue('from quote ' + d.number + ' (deposit paid on Jobo)');
      ensureJobFolders_();
      SpreadsheetApp.flush();
      linkQuotes_([{ job: name, quote: d.number }]);
      SpreadsheetApp.flush();
      updateJobStats_();
      // the receipt form's job list is slow to update: do it a minute later so Jobo gets its answer
      soon_('refreshJobChoices');
    } finally {
      lock.releaseLock();
    }
  }
  var out = markPaid_(name, method);
  out.job = name;
  return out;
}

// a deposit record made from a quote ("LC8-Q1003-D"): its quote's number, else ''
function quoteOfDeposit_(number) {
  var m = /^(.+)-D$/i.exec(String(number || ''));
  return m ? m[1] : '';
}

// ---------- job board: the numbers Jobo shows at a glance ----------

function board_() {
  try {
    var out = { owed: 0, owedCount: 0, overdue: 0, overdueCount: 0, quotes: 0, quoteCount: 0, weekSeconds: 0, jobSeconds: 0, shopSeconds: 0 };
    var bills = billing_();
    Object.keys(bills).forEach(function (k) {
      bills[k].invoices.forEach(function (inv) { if (!inv.paid) { out.owed += inv.amount; out.owedCount++; } });
    });
    overdueInvoices_().forEach(function (o) { out.overdue += o.amount; out.overdueCount++; });
    openQuotes_().forEach(function (q) { out.quotes += q.amount; out.quoteCount++; });
    // this week, Monday to now
    var now = new Date();
    var monday = new Date(now.getFullYear(), now.getMonth(), now.getDate() - ((now.getDay() + 6) % 7));
    var log = ss_().getSheetByName(TAB.log);
    if (log && log.getLastRow() > 1) {
      log.getRange(2, 1, log.getLastRow() - 1, 5).getValues().forEach(function (r) {
        var d = asDate_(r[0]);
        if (!d || d < monday) return;
        var secs = Number(r[4]) || 0;
        out.weekSeconds += secs;
        if (String(r[1]).trim() === SHOP) out.shopSeconds += secs; else out.jobSeconds += secs;
      });
    }
    return out;
  } catch (err) {
    return null;
  }
}

// ---------- clients ----------

var CLIENT_HEADERS = ['Client', 'Email', 'Phone', 'Address', 'Notes', 'Source', 'Updated'];
var C = { name: 1, email: 2, phone: 3, address: 4, notes: 5, source: 6, updated: 7 };

function clientsTab_() {
  return ss_().getSheetByName(TAB.clients) || tab_(TAB.clients, CLIENT_HEADERS);
}

function clientRows_() {
  var sh = clientsTab_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, CLIENT_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, name: String(r[0]).trim(), email: String(r[1]).trim(), phone: String(r[2]).trim(), address: String(r[3]).trim(), notes: String(r[4]).trim(), source: String(r[5]).trim() };
  }).filter(function (c) { return c.name; });
}

// add a client or fill in what's blank; never overwrites what Brent typed. returns true if anything changed
function upsertClient_(c, source) {
  var name = String(c.name || '').trim();
  if (!name) return false;
  var sh = clientsTab_();
  var rows = clientRows_();
  var key = name.toLowerCase();
  var email = String(c.email || '').trim().toLowerCase();
  var hit = rows.filter(function (x) { return x.name.toLowerCase() === key; })[0] ||
    (email ? rows.filter(function (x) { return x.email.toLowerCase() === email; })[0] : null);
  var stamp = today_();
  if (!hit) {
    sh.appendRow([name, c.email || '', c.phone ? "'" + c.phone : '', c.address || '', c.notes || '', source || '', stamp]);
    return true;
  }
  var changed = false;
  // the client sent their own details (client page or form): remember that, so quotes stop asking
  if (/^(Client page|Form)/.test(source || '') && !/^(Client page|Form)/.test(hit.source)) { sh.getRange(hit.row, C.source).setValue(source); changed = true; }
  [['email', C.email], ['phone', C.phone], ['address', C.address], ['notes', C.notes]].forEach(function (f) {
    var v = String(c[f[0]] || '').trim();
    if (v && !hit[f[0]]) { sh.getRange(hit.row, f[1]).setValue(f[0] === 'phone' ? "'" + v : v); changed = true; }
  });
  if (changed) sh.getRange(hit.row, C.updated).setValue(stamp);
  return changed;
}

// seed and keep up: every client on the Jobs and Documents tabs is on Clients, and jobs pick up a client's
// email and address from Clients when theirs are blank
function syncClients_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  var seen = {};
  if (jobs && jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
      var name = String(r[J.client - 1] || '').trim();
      if (name) upsertClient_({ name: name, email: r[J.email - 1], address: r[J.address - 1] }, 'Jobs');
    });
  }
  documentRows_().forEach(function (d) { if (d.client && !seen[d.client.toLowerCase()]) { seen[d.client.toLowerCase()] = 1; upsertClient_({ name: d.client }, 'Documents'); } });
  var byName = {};
  clientRows_().forEach(function (c) { byName[c.name.toLowerCase()] = c; });
  if (jobs && jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r, i) {
      var c = byName[String(r[J.client - 1] || '').trim().toLowerCase()];
      if (!c) return;
      if (c.email && !String(r[J.email - 1] || '').trim()) jobs.getRange(i + 2, J.email).setValue(c.email);
      if (c.address && !String(r[J.address - 1] || '').trim()) jobs.getRange(i + 2, J.address).setValue(c.address);
    });
  }
}

// names for Jobo's New quote: most recently updated first
function clientNames_() {
  try {
    var sh = ss_().getSheetByName(TAB.clients);
    if (!sh || sh.getLastRow() < 2) return [];
    return clientRows_().reverse().slice(0, 40).map(function (c) { return { name: c.name, detail: c.email ? 'EMAIL' : c.phone ? 'PHONE' : '' }; });
  } catch (err) {
    return [];
  }
}

// true when there's nothing to ask the client for: they sent their details themselves, or email, phone and
// address are all on file. Quotes then leave out the details link and the QR code.
function clientHasDetails_(name) {
  var c = clientFor_(name);
  return !!(c && c.email && ((c.phone && c.address) || /^(Client page|Form)/.test(c.source)));
}

function clientFor_(name) {
  var key = String(name || '').trim().toLowerCase();
  if (!key) return null;
  try { return clientRows_().filter(function (c) { return c.name.toLowerCase() === key; })[0] || null; } catch (err) { return null; }
}

// who a document is for. The Jobs tab has no phone column, so the phone comes from Clients, which also fills in
// an email or address the job doesn't have yet
function clientBlock_(name, email, address) {
  var own = { name: String(name || '').trim(), email: String(email || '').trim(), address: String(address || '').trim() };
  var c = clientFor_(own.name);
  if (!c && own.email) {
    // the client may be on Clients under another name (their business, say) with the same email
    try { c = clientRows_().filter(function (x) { return x.email.toLowerCase() === own.email.toLowerCase(); })[0]; } catch (err) { console.log('client phone: ' + err); }
  }
  c = c || {};
  return { name: own.name, email: own.email || c.email || '', address: own.address || c.address || '', phone: nicePhone_(c.phone) };
}

// 6195550123 -> 619-555-0123, like the shop's own number; anything that isn't a plain US number stays as typed
function nicePhone_(v) {
  var t = String(v || '').trim();
  var m = /^[+()\d\s.\-]+$/.test(t) && t.replace(/\D/g, '').match(/^1?(\d{3})(\d{3})(\d{4})$/);
  return m ? m[1] + '-' + m[2] + '-' + m[3] : t;
}

// a public form clients fill in themselves; answers land on the Clients tab (not on the receipts sheet)
var CF = { name: 'Your name or business', email: 'Email', phone: 'Phone', address: 'Address (for invoices and delivery)', notes: 'Anything else?' };
function ensureClientForm_() {
  var id = getSetting_('Client form id');
  var form = null;
  if (id) { try { form = FormApp.openById(id); } catch (err) { form = null; } }
  if (!form) {
    form = FormApp.create(getSetting_('Business name') + ' · client details');
    form.setDescription('So quotes, invoices and receipts reach you without back and forth. Takes a minute.');
    form.addTextItem().setTitle(CF.name).setRequired(true);
    form.addTextItem().setTitle(CF.email).setRequired(true)
      .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
    form.addTextItem().setTitle(CF.phone);
    form.addParagraphTextItem().setTitle(CF.address);
    form.addParagraphTextItem().setTitle(CF.notes);
    setSetting_('Client form id', form.getId());
    setSetting_('Client form', form.getPublishedUrl());
  }
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'onClientForm'; });
  if (!has) ScriptApp.newTrigger('onClientForm').forForm(form).onFormSubmit().create();
  return form;
}

function onClientForm(e) {
  var got = {};
  e.response.getItemResponses().forEach(function (ir) { got[ir.getItem().getTitle()] = String(ir.getResponse() || '').trim(); });
  var c = { name: got[CF.name], email: got[CF.email], phone: got[CF.phone], address: got[CF.address], notes: got[CF.notes] };
  if (!c.name) return;
  upsertClient_(c, 'Form');
  syncClients_();
  MailApp.sendEmail({ to: reportEmail_(), subject: 'Client details: ' + c.name,
    htmlBody: '<p><b>' + escape_(c.name) + '</b> filled in the client form.</p><p>' +
      [c.email, c.phone, c.address, c.notes].filter(String).map(escape_).join('<br>') + '</p><p>Saved on the Clients tab.</p>' });
}

// the public client details page (web/details). Anyone can reach it, so: honeypot, minimum fill time,
// field checks, rate limits, and it only adds to Clients (never overwrites a filled cell, like the form).
function clientIntake_(b) {
  var clean = function (v, max, raw) {
    v = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b-\u001f\u007f]/g, '').trim();
    if (v.length > max) return null;
    return !raw && /^[=+\-@]/.test(v) ? "'" + v : v;  // no formulas in the sheet
  };
  var ok = { ok: true };
  if (String(b.website || '')) return ok;              // bots fill the hidden field; pretend it worked
  if (!(Number(b.ms) >= 2500)) return { ok: false, error: 'Please try again.' };
  var c = { name: clean(b.name, 100), email: clean(b.email, 120), phone: clean(b.phone, 40, true), address: clean(b.address, 300), notes: clean(b.notes, 1000) };
  if (c.name === null || c.email === null || c.phone === null || c.address === null || c.notes === null) return { ok: false, error: 'Something is too long.' };
  if (!c.name) return { ok: false, error: 'Please add your name.' };
  c.email = c.email.toLowerCase();
  if (!/^[^\s@<>,;"']+@[^\s@<>,;"']+\.[a-z]{2,}$/i.test(c.email)) return { ok: false, error: 'Please check your email.' };
  if (c.phone && !/^[+()\d\s.\-x]{7,40}$/i.test(c.phone)) return { ok: false, error: 'Please check your phone number.' };
  if (((c.notes + ' ' + c.address).match(/https?:\/\/|www\./gi) || []).length > 1) return { ok: false, error: 'Please leave out links.' };
  var cache = CacheService.getScriptCache();
  var hour = 'intake' + Math.floor(Date.now() / 3600000), per = 'intake:' + c.email;
  var count = Number(cache.get(hour) || 0);
  if (count >= 30 || Number(cache.get(per) || 0) >= 3) return { ok: false, error: 'Too many tries. Please email ' + (getSetting_('Email') || 'us') + '.' };
  cache.put(hour, String(count + 1), 3700);
  cache.put(per, String(Number(cache.get(per) || 0) + 1), 3600);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // a link from a quote (?q=LC8-Q1007) files the details under that quote's client
    var quote = /^LC8-Q\d{3,6}$/i.test(String(b.quote || '')) ? String(b.quote).toUpperCase() : '';
    var d = quote ? documentRows_().filter(function (x) { return x.number && x.number.toUpperCase() === quote; })[0] : null;
    var typed = String(c.name).replace(/^'/, '');
    if (d && d.client) {
      if (typed.toLowerCase() !== d.client.toLowerCase()) c.notes = (c.notes ? c.notes + ' | ' : '') + 'Filled in as ' + typed;
      c.name = d.client;
    }
    upsertClient_(c, 'Client page' + (quote ? ' (' + quote + ')' : ''));
  } finally {
    lock.releaseLock();
  }
  try {
    MailApp.sendEmail({ to: reportEmail_(), subject: 'Client details: ' + String(c.name).replace(/^'/, '') + (quote ? ' (' + quote + ')' : ''),
      htmlBody: '<p><b>' + escape_(String(c.name).replace(/^'/, '')) + '</b> sent their details from the client page' + (quote ? ' for quote ' + escape_(quote) : '') + '.</p><p>' +
        [c.email, c.phone, c.address, c.notes].filter(String).map(function (v) { return escape_(String(v).replace(/^'/, '')); }).join('<br>') +
        '</p><p>Saved on the Clients tab (filled cells are never overwritten).</p>' });
  } catch (err) { console.log('intake email: ' + err); }
  return ok;
}

// a client answered one of our documents ("Re: Quote LC8-Q1004: ..."): save their email (and name) to Clients
function clientEmailsFromReplies_() {
  var props = PropertiesService.getScriptProperties();
  var seen = {};
  try { seen = JSON.parse(props.getProperty('clientReplies') || '{}'); } catch (err) {}
  var me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  var docs = {};
  documentRows_().forEach(function (d) { if (d.number) docs[d.number.toUpperCase()] = d; });
  var threads = GmailApp.search('newer_than:3d -from:me subject:(LC8)', 0, 30);
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var id = m.getId();
      if (seen[id]) return;
      seen[id] = 1;
      var from = m.getFrom();
      var mm = /^\s*"?([^"<]*?)"?\s*<([^>]+)>/.exec(from);
      var email = (mm ? mm[2] : from).trim().toLowerCase();
      if (!email || email === me || email === reportEmail_().toLowerCase()) return;
      var num = /(LC8-[A-Z]*\d+)/i.exec(m.getSubject() || '');
      var d = num && docs[num[1].toUpperCase()];
      if (!d || !d.client) return;
      upsertClient_({ name: d.client, email: email }, 'Email reply');
    });
  });
  var keys = Object.keys(seen);
  if (keys.length > 500) keys.slice(0, keys.length - 500).forEach(function (k) { delete seen[k]; });
  props.setProperty('clientReplies', JSON.stringify(seen));
}

// ---------- signed drawings and approval emails ----------

// a client replies with a signed drawing: save it in the job's folder as "YYYY-MM-DD Job - Signed drawing", log it on
// Documents (type "Signed drawing", Related to = the quote) and email you a short note. A quote that isn't a job yet
// keeps its drawing in Quotes until fileLinkedQuotes_ moves both. Anything unclear is emailed to you as a question;
// reply to it with the job name or quote number and the next hourly run files it.
// a quote with no drawing is signed off by a client's reply saying "Scope and quote approved": that email is saved as a PDF
// and logged the same way (type "Approval email"). Only the client's own words count, never the email quoted under them.
var DRAWING = 'Signed drawing';
var APPROVAL = 'Approval email';
var DRAWING_ASK = 'Which job is this drawing for?';
var APPROVAL_ASK = 'Is this quote approved?';

function isSignOff_(type) {
  type = String(type || '').trim().toLowerCase();
  return type === DRAWING.toLowerCase() || type === APPROVAL.toLowerCase() || type === SIGNED.toLowerCase();
}

function checkSignedDrawings() {
  var props = PropertiesService.getScriptProperties();
  // mail from before this was switched on is left alone
  var since = Number(props.getProperty('drawingsSince'));
  if (!since) { since = Date.now(); props.setProperty('drawingsSince', String(since)); }
  var done = {};
  try { done = JSON.parse(props.getProperty('drawingMsgs') || '{}'); } catch (err) {}
  // '1'-'2' = failed that many times, asked = waiting on your answer, done = finished
  var mark = function (id, state) {
    delete done[id];
    done[id] = state;
    var keys = Object.keys(done);
    keys.slice(0, Math.max(0, keys.length - 250)).forEach(function (k) { delete done[k]; });
    props.setProperty('drawingMsgs', JSON.stringify(done));
  };
  var attempt = function (m, work) {
    var id = m.getId();
    try {
      work();
    } catch (err) {
      console.error('signed drawing ' + id + ': ' + err);
      var tries = (Number(done[id]) || 0) + 1;
      mark(id, tries < 3 ? tries : 'done');
      if (tries >= 3) drawingNote_('Could not file a sign-off', '<p>"' + escape_(m.getSubject()) + '" from ' + escape_(m.getFrom()) + ' has a sign-off I could not file (' + escape_(String(err)) + '). It is still in Gmail.</p>');
    }
  };
  var fresh = function (m) { return m.getDate().getTime() >= since && (!done[m.getId()] || Number(done[m.getId()]) > 0); };
  var book = drawingBook_();
  var filed = [];

  // your answers to earlier questions
  GmailApp.search('newer_than:14d {subject:"' + DRAWING_ASK.replace('?', '') + '" subject:"' + APPROVAL_ASK.replace('?', '') + '"}', 0, 30).forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var ref = /\(ref (\w+)\)/.exec(m.getSubject() || '');
      if (!ref || !fresh(m) || !/^\s*re\s*:/i.test(m.getSubject()) || !drawingFromOwner_(m)) return;
      attempt(m, function () {
        var id = ref[1];
        var approval = done[id] === 'asked approval';
        if (done[id] !== 'asked' && !approval) { mark(m.getId(), 'done'); return; }
        var said = drawingTyped_(m);
        var target = drawingTarget_([said], book);
        if (!target.ok && !target.why) {
          var job = book.jobs.filter(function (j) { return new RegExp('(^|[^a-z0-9])' + j.name.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '([^a-z0-9]|$)').test(said.toLowerCase()); })
            .sort(function (a, b) { return b.name.length - a.name.length; })[0];
          if (job) target = { ok: true, job: job.name, quote: job.quotes.join(', '), client: job.client };
        }
        var original = GmailApp.getMessageById(id);
        if (!target.ok && !target.why && /^\s*(yes|yep|yeah|yup|correct|ok|okay|approved|file it)\b/i.test(said)) {
          var before = drawingSent_(original, original.getThread().getMessages());
          target = drawingTarget_(drawingTexts_(original, before, drawingFiles_(original, before)), book);
        }
        if (target.ok && approval) {
          filed.push(fileDrawing_(original, [approvalFile_(original)], target, [], APPROVAL));
          mark(id, 'done');
        } else if (target.ok) {
          var files = drawingFiles_(original, null);
          var good = files.filter(function (f) { return !f.same && !f.quote; });
          filed.push(fileDrawing_(original, good.length ? good : files, target));
          mark(id, 'done');
        } else if (/^\s*(no|none|skip|ignore|not)\b/i.test(said)) {
          mark(id, 'done');
        } else {
          drawingNote_((approval ? APPROVAL_ASK : DRAWING_ASK) + ' (ref ' + id + ')', '<p>I could not match that to a job' + (target.why ? ': ' + escape_(target.why) : '') + '. Reply with the exact job name or the quote number, or "skip".</p>');
        }
        mark(m.getId(), 'done');
      });
    });
  });

  // new mail with attachments
  GmailApp.search('newer_than:14d has:attachment', 0, 100).forEach(function (t) {
    var messages = t.getMessages();
    messages.forEach(function (m) {
      if (!fresh(m) || /\(ref \w+\)/.test(m.getSubject() || '')) return;
      if ((m.getTo() + ',' + m.getCc()).toLowerCase().indexOf(receiptAddress_().toLowerCase()) >= 0) return;
      var owner = drawingFromOwner_(m);
      var mine = drawingEmail_(m.getFrom()) === drawingMe_();
      // our own outgoing mail holds the unsigned drawing; only a reply or forward to ourselves can be a signed one
      if (mine && !(owner && /^\s*(re|fwd?|fw)\s*:/i.test(m.getSubject() || ''))) return;
      attempt(m, function () {
        var sent = drawingSent_(m, messages);
        var files = drawingFiles_(m, sent);
        if (!files.length) return;
        var said = drawingTyped_(m), subject = m.getSubject() || '';
        var target = drawingTarget_(drawingTexts_(m, sent, files), book);
        var signedWord = /\bsigned\b|signature/i;
        var saysSigned = signedWord.test(said) || signedWord.test(subject) || files.some(function (f) { return signedWord.test(f.name.replace(/[_-]/g, ' ')); });
        if (!target.ok && !target.number) {
          // no document number anywhere: only worth a question if it looks like our drawing coming back
          var known = owner || sent.length || book.emails[drawingEmail_(m.getFrom())];
          if (!known || !(saysSigned || files.some(function (f) { return f.returned; }))) return;
        }
        var good = files.filter(function (f) { return !f.same && !f.quote && drawingLooksRight_(f, said, subject); });
        var notYet = /\b(not|haven'?t|hasn'?t|didn'?t|can'?t|won'?t|will|i'?ll|before)\b[^.\n]{0,20}\bsign/i.test(said.replace(/\u2019/g, "'"));
        var why = !target.ok ? target.why || 'there is no quote number in the email'
          : notYet ? 'the email sounds like it is not signed yet'
          : good.length ? ''
          : files.every(function (f) { return f.same; }) ? 'the drawing came back exactly as it was sent, so it does not look signed'
          : 'I can\'t tell if the attachment is a signed drawing';
        if (why) {
          // the words alone sign it off: the approval check below files the email
          if (approvalWords_(m, sent) === 'clear') return;
          askDrawing_(m, files, why, target);
          mark(m.getId(), 'asked');
          return;
        }
        var left = files.filter(function (f) { return good.indexOf(f) < 0; }).map(function (f) { return f.name; });
        filed.push(fileDrawing_(m, good, target, left));
        book.signed[target.quote] = true;
        mark(m.getId(), 'done');
      });
    });
  });

  // replies that approve a quote in words
  GmailApp.search('newer_than:14d {approved approve approves}', 0, 100).forEach(function (t) {
    var messages = t.getMessages();
    messages.forEach(function (m) {
      if (!fresh(m) || /\(ref \w+\)/.test(m.getSubject() || '')) return;
      if ((m.getTo() + ',' + m.getCc()).toLowerCase().indexOf(receiptAddress_().toLowerCase()) >= 0) return;
      if (drawingEmail_(m.getFrom()) === drawingMe_() && !(drawingFromOwner_(m) && /^\s*re\s*:/i.test(m.getSubject() || ''))) return;
      attempt(m, function () {
        var sent = drawingSent_(m, messages);
        var words = approvalWords_(m, sent);
        if (!words) return;
        var target = drawingTarget_(drawingTexts_(m, sent, []), book);
        // a loose "approved" only matters on a quote that isn't signed off yet
        if (words !== 'clear' && !(target.ok ? target.isQuote && !book.signed[target.quote] : /^LC8-Q/.test(target.number))) return;
        var why = !target.ok ? target.why || 'there is no quote number in the email'
          : words !== 'clear' ? 'it doesn\'t plainly say "Scope and quote approved"'
          : !approverKnown_(m, sent, target, book) ? 'it came from an address I don\'t have for this client'
          : '';
        if (why) {
          drawingNote_(APPROVAL_ASK + ' (ref ' + m.getId() + ')',
            '<p>' + escape_(m.getFrom()) + ' wrote on "' + escape_(m.getSubject()) + '":</p><blockquote>' + escape_(drawingTyped_(m).slice(0, 1500)).replace(/\n/g, '<br>') + '</blockquote>' +
            '<p>I did not file it because ' + escape_(why) + '.' + (target.ok ? ' It looks like ' + escape_([target.job || target.title, target.quote].filter(function (x) { return x; }).join(', ')) + '.' : '') + '</p>' +
            '<p><b>Reply ' + (target.ok ? '"yes"' : 'with the job name or quote number') + '</b> and I\'ll file it as the approval within the hour. Reply "skip" to leave it.</p>');
          mark(m.getId(), 'asked approval');
          return;
        }
        filed.push(fileDrawing_(m, [approvalFile_(m)], target, [], APPROVAL));
        book.signed[target.quote] = true;
        mark(m.getId(), 'done');
      });
    });
  });
  return filed;
}

// our own earlier messages in the thread
function drawingSent_(m, messages) {
  return messages.filter(function (x) { return x.getId() !== m.getId() && x.getDate() < m.getDate() && drawingEmail_(x.getFrom()) === drawingMe_(); });
}

// where to look for the quote number, best place first
function drawingTexts_(m, sent, files) {
  var texts = [m.getSubject() || '', files.map(function (f) { return f.name; }).join(' '), drawingTyped_(m), m.getPlainBody() || ''];
  sent.forEach(function (x) { texts.push(x.getSubject() + ' ' + x.getAttachments().map(function (a) { return a.getName(); }).join(' ')); });
  return texts;
}

// 'clear' = the sender wrote "Scope and quote approved" with no ifs; 'unclear' = some other approval; '' = neither
function approvalWords_(m, sent) {
  var said = drawingTyped_(m).replace(/\u2019/g, "'");
  // a new subject is the sender's own words; on a reply it is ours
  if (!/^\s*(re|fwd?|fw)\s*:/i.test(m.getSubject() || '')) said = m.getSubject() + '.\n' + said;
  if (!/\bapprove[ds]?\b/i.test(said)) return '';
  // our own email showing up in "their" words means the quoted part was not cut off cleanly
  var squash = function (x) { return String(x || '').replace(/\s+/g, ' ').toLowerCase(); };
  var flat = squash(said);
  var mixed = sent.some(function (x) {
    return String(x.getPlainBody() || '').split(/\n/).some(function (line) { line = squash(line).trim(); return line.length >= 30 && flat.indexOf(line) >= 0; });
  });
  if (mixed) return 'unclear';
  var both = '(scope\\s*(and|&|\\+|\\/|,)\\s*(the\\s+)?quote|quote\\s*(and|&|\\+|\\/|,)\\s*(the\\s+)?scope)';
  var phrase = new RegExp(both + '\\s*(is|are|both|all|\\s)*\\s*approved\\b|\\bapproved?\\s+(both\\s+)?(the\\s+)?' + both, 'i');
  var clear = false, doubt = false;
  said.replace(/\s*\n\s*(?=[a-z])/g, ' ').split(/(?<=[.!?;])\s+|\n+/).forEach(function (line) {
    if (phrase.test(line)) {
      if (/\?|n't\b|\b(not|cannot|unless|until|once|when|if|but|except|however|pending|before|after|will|would|should|almost|provided|subject to)\b/i.test(line)) doubt = true;
      else clear = true;
    } else if (/\b(but|except|however|instead|unless|provided|not approved|change|changes|revise|revised)\b/i.test(line.replace(/\b(no|without)( \w+)? changes?\b/ig, ''))) doubt = true;
  });
  return clear && !doubt ? 'clear' : 'unclear';
}

// the approval came from someone we sent the quote to, or an address on file for this client
function approverKnown_(m, sent, target, book) {
  var from = drawingEmail_(m.getFrom());
  if ((book.clients[String(target.client || '').toLowerCase()] || []).indexOf(from) >= 0) return true;
  return sent.some(function (x) { return (x.getTo() + ',' + x.getCc()).toLowerCase().split(',').some(function (a) { return drawingEmail_(a) === from; }); });
}

// the email itself as a PDF
function approvalFile_(m) {
  var html = '<p style="font:12px sans-serif;color:#555">From: ' + escape_(m.getFrom()) + '<br>To: ' + escape_(m.getTo()) + '<br>Date: ' + escape_(String(m.getDate())) + '<br>Subject: ' + escape_(m.getSubject()) + '</p>' + m.getBody();
  return { blob: Utilities.newBlob(html, 'text/html', 'approval.html').getAs('application/pdf'), ext: '.pdf' };
}

// jobs, documents and client emails, read once per run
function drawingBook_() {
  var book = { docs: {}, jobs: [], emails: {}, clients: {}, signed: {} };
  var known = function (client, email) {
    client = String(client || '').trim().toLowerCase();
    email = String(email || '').trim().toLowerCase();
    if (!email) return;
    book.emails[email] = true;
    if (client) (book.clients[client] = book.clients[client] || []).push(email);
  };
  documentRows_().forEach(function (d) {
    if (d.number) book.docs[d.number.toUpperCase()] = d;
    if (isSignOff_(d.type) && d.related) book.signed[d.related.toUpperCase()] = true;
  });
  clientRows_().forEach(function (c) { known(c.name, c.email); });
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (jobs && jobs.getLastRow() > 1) jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var name = String(r[J.job - 1]).trim();
    if (!name || name === SHOP) return;
    book.jobs.push({ name: name, client: String(r[J.client - 1] || '').trim(), quotes: String(r[J.quote - 1] || '').toUpperCase().split(/[,\s]+/).filter(function (q) { return q; }) });
    known(r[J.client - 1], r[J.email - 1]);
  });
  return book;
}

// the job a drawing belongs to, from the first text that names a document (LC8-Q1004). more than one match is never guessed.
// -> { ok, job ('' = quote with no job yet), quote, client, title } or { ok: false, why, number }
function drawingTarget_(texts, book) {
  for (var i = 0; i < texts.length; i++) {
    var nums = {};
    (String(texts[i] || '').toUpperCase().match(/LC8-[A-Z]*\d+/g) || []).forEach(function (n) { nums[n] = true; });
    nums = Object.keys(nums);
    if (!nums.length) continue;
    var found = {}, unknown = [], why = '';
    nums.forEach(function (n) {
      var d = book.docs[n];
      if (!d) { unknown.push(n); return; }
      var quote = d.type === 'quote' ? n : '';
      var jobs = quote ? book.jobs.filter(function (j) { return j.quotes.indexOf(n) >= 0; }) : book.jobs.filter(function (j) { return j.name === d.job; });
      if (jobs.length > 1) why = n + ' is on more than one job (' + jobs.map(function (j) { return j.name; }).join(', ') + ')';
      if (!jobs.length && !quote) { unknown.push(n); return; }
      var job = jobs[0];
      found[job ? 'job ' + job.name : n] = { ok: true, isQuote: !!quote, job: job ? job.name : '', quote: quote || job.quotes.join(', '), client: d.client || (job && job.client) || '', title: quoteTitle_(d.notes) || d.client || n };
    });
    var keys = Object.keys(found);
    if (!why && keys.length > 1) why = 'the email names more than one quote or job (' + nums.join(', ') + ')';
    if (!why && !keys.length) why = unknown.join(', ') + ' doesn\'t match a quote or job in the sheet';
    return why ? { ok: false, why: why, number: nums[0] } : found[keys[0]];
  }
  return { ok: false, why: '', number: '' };
}

// PDFs and photos on a message, without signature logos. sent = our earlier messages in the thread, to spot a drawing
// that came back under the same name (returned) or without any change at all (same)
function drawingFiles_(m, sent) {
  var names = {}, hashes = {};
  (sent || []).forEach(function (x) {
    x.getAttachments().forEach(function (a) { names[drawingKey_(a.getName())] = true; hashes[a.getHash()] = true; });
  });
  return m.getAttachments({ includeInlineImages: true, includeAttachments: true }).map(function (a) {
    var name = a.getName() || '', type = String(a.getContentType() || '').toLowerCase();
    var ext = (/\.(pdf|jpe?g|png|heic|heif|tiff?|webp)$/i.exec(name) || [])[1];
    var pdf = type === 'application/pdf' || /^pdf$/i.test(ext || '');
    // phones put photos inline, so inline pictures count; logos are small
    if (!pdf && !(/^image\//.test(type) || ext) || a.getSize() < (pdf ? 1000 : 60000)) return null;
    return { blob: a, name: name, pdf: pdf, ext: '.' + (pdf ? 'pdf' : (ext || type.replace('image/', '').replace('jpeg', 'jpg')).toLowerCase()),
      same: !!hashes[a.getHash()], returned: !!names[drawingKey_(name)], quote: /\bquote\b/i.test(name) && !/drawing/i.test(name) };
  }).filter(function (f) { return f; });
}

// "Drawing (1).pdf" and "Drawing copy.pdf" are "drawing"
function drawingKey_(name) {
  return String(name || '').toLowerCase().replace(/\.\w+$/, '').replace(/(\s*\(\d+\)|\s+copy|[\s_-]+signed)+$/, '').trim();
}

function drawingLooksRight_(f, said, subject) {
  if (f.returned || /sign|drawing|dwg/i.test(f.name)) return true;
  if (/\bsigned\b/i.test(said)) return true;
  return f.pdf && /\bsign|drawing/i.test(said + ' ' + subject);
}

// what the sender typed, without the quoted email under it
function drawingTyped_(m) {
  var body = String(m.getPlainBody() || '').replace(/\r/g, '');
  var cut = body.search(/^On [^\n]*(\n[^\n]*)?wrote:|^-{2,}\s*(Original|Forwarded) message|^Begin forwarded message|^From:\s|^>/im);
  return (cut >= 0 ? body.slice(0, cut) : body).trim();
}

function drawingEmail_(from) {
  var m = /<([^>]+)>/.exec(from || '');
  return (m ? m[1] : String(from || '')).trim().toLowerCase();
}

function drawingMe_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

// Brent writing to this inbox: from the report address, or from this account to itself
function drawingFromOwner_(m) {
  var from = drawingEmail_(m.getFrom()), report = reportEmail_().trim().toLowerCase(), me = drawingMe_();
  if (from === me) return drawingEmail_(m.getTo()) === me && !m.getCc();
  return from === report;
}

// kind: DRAWING (default) or APPROVAL
function fileDrawing_(m, files, target, left, kind) {
  kind = kind || DRAWING;
  var j = target.job ? jobRow_(target.job) : null;
  if (target.job && !j) throw new Error('no job called ' + target.job);
  var folder = j ? jobFolderFor_(j.jobs, j.row, j.name) : child_(child_(DriveApp.getRootFolder(), String(getSetting_('Business name') || 'Lucky Catalog 8')), 'Quotes');
  var label = j ? j.name : target.title;
  var date = Utilities.formatDate(m.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var docs = documentsTab_();
  var taken = {};
  documentRows_().forEach(function (d) { taken[d.number.toUpperCase()] = true; });
  var made = [];
  try {
    var rows = files.map(function (f) {
      var name, number, n = 1;
      do { name = date + ' ' + label + ' - ' + kind + (n > 1 ? ' ' + n : '') + f.ext; n++; } while (folder.getFilesByName(name).hasNext());
      n = 1;
      var base = (target.quote ? target.quote.split(',')[0] : date.replace(/-/g, '')) + (kind === APPROVAL ? '-OK' : '-DWG');
      do { number = base + (n > 1 ? n : ''); n++; } while (taken[number.toUpperCase()]);
      taken[number.toUpperCase()] = true;
      var file = folder.createFile((kind === APPROVAL ? f.blob : f.blob.copyBlob()).setName(name));
      made.push(file);
      return [number, kind, date, j ? j.name : '', target.client, '', target.quote, file.getUrl(), 'Emailed by ' + drawingEmail_(m.getFrom())];
    });
    docs.getRange(docs.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
    SpreadsheetApp.flush();
  } catch (err) {
    // the next run tries again, so don't leave half of it behind
    made.forEach(function (f) { try { f.setTrashed(true); } catch (e) {} });
    throw err;
  }
  var names = made.map(function (f) { return f.getName(); });
  // it is filed by now, so a note that can't be sent must not file it twice
  try {
    drawingNote_(kind + ' filed: ' + label + (target.quote ? ' (' + target.quote + ')' : ''),
      '<p>From ' + escape_(m.getFrom()) + '.</p><p>Saved in <a href="' + folder.getUrl() + '">' + (j ? escape_(j.name) + '\'s job folder' : 'Quotes') + '</a>:<br>' +
      made.map(function (f) { return '<a href="' + f.getUrl() + '">' + escape_(f.getName()) + '</a>'; }).join('<br>') + '</p>' +
      (j ? '' : '<p>This quote isn\'t a job yet. It moves to the job folder when it is.</p>') +
      (left && left.length ? '<p>Also attached, not filed: ' + escape_(left.join(', ')) + '</p>' : '') + (kind === APPROVAL ? '<blockquote>' + escape_(drawingTyped_(m).slice(0, 600)).replace(/\n/g, '<br>') + '</blockquote>' : '<p>Open it to check the signature.</p>'));
  } catch (err) { console.error('signed drawing note: ' + err); }
  return names.join(', ');
}

function askDrawing_(m, files, why, target) {
  var attach = [], size = 0;
  files.forEach(function (f) { if (size + f.blob.getSize() < 20e6) { attach.push(f.blob.copyBlob()); size += f.blob.getSize(); } });
  drawingNote_(DRAWING_ASK + ' (ref ' + m.getId() + ')',
    '<p>' + escape_(m.getFrom()) + ' sent "' + escape_(m.getSubject()) + '" with: ' + escape_(files.map(function (f) { return f.name; }).join(', ')) + '.</p>' +
    '<p>I did not file it because ' + escape_(why) + '.' + (target.ok ? ' It looks like ' + escape_([target.job || target.title, target.quote].filter(function (x) { return x; }).join(', ')) + '.' : '') + '</p>' +
    '<p><b>Reply with the job name or quote number</b> and I\'ll file it within the hour. Reply "skip" to leave it.</p>', attach);
}

function drawingNote_(subject, html, files) {
  MailApp.sendEmail({ to: reportEmail_(), subject: subject, htmlBody: html, attachments: files || [] });
}

// Jobo (or the sheet) renamed jobs. old names are remembered so time still queued on Jobo
// under the old name lands on the new one.
function renameJobs_(list) {
  var count = 0;
  list.forEach(function (x) {
    if (x && x.from && x.to && carryRename_(String(x.from).trim(), String(x.to).trim(), true)) count++;
  });
  return count;
}

function renames_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('renames') || '{}'); } catch (err) { return {}; }
}

// a brand-new job that reuses an old name is its own job, not the renamed one
function forgetRename_(name) {
  var map = renames_();
  if (!map[String(name).trim().toLowerCase()]) return;
  delete map[String(name).trim().toLowerCase()];
  PropertiesService.getScriptProperties().setProperty('renames', JSON.stringify(map));
}

// the job's name today, following renames (A -> B -> C)
function currentName_(name) {
  var n = String(name || '').trim();
  var map = renames_();
  for (var i = 0; i < 10 && map[n.toLowerCase()]; i++) n = map[n.toLowerCase()];
  return n;
}

// moves everything keyed by the old name to the new one: the Jobs row (unless the sheet already
// did that), Log, Receipts, Documents, and the Drive folder's name. a name already in use is refused.
function carryRename_(from, to, renameRow) {
  if (!from || !to || from === to || to === SHOP || from === SHOP) return false;
  var ss = ss_();
  var jobs = ss.getSheetByName(TAB.jobs);
  var lower = from.toLowerCase();
  var target = to.toLowerCase();
  var names = jobNames_(jobs).map(function (n) { return n.toLowerCase(); });
  if (renameRow) {
    if (names.indexOf(target) >= 0 && target !== lower) return false;
    var idx = names.indexOf(lower);
    if (idx < 0) return false;
  }
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  data.forEach(function (r, i) {
    var name = String(r[J.job - 1]).trim();
    if (renameRow && name.toLowerCase() === lower) jobs.getRange(i + 2, J.job).setValue(to);
    if (name.toLowerCase() === lower || name.toLowerCase() === target) {
      var fid = idFromUrl_(String(r[J.folder - 1]));
      if (fid) { try { var f = DriveApp.getFolderById(fid); if (f.getName() === from) f.setName(to); } catch (err) {} }
    }
  });
  var swap = function (tab, col) {
    var sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    var range = sh.getRange(2, col, sh.getLastRow() - 1, 1);
    var vals = range.getValues();
    var hit = false;
    vals.forEach(function (v) { if (String(v[0]).trim().toLowerCase() === lower) { v[0] = to; hit = true; } });
    if (hit) range.setValues(vals);
  };
  swap(TAB.log, 2);
  swap(TAB.receipts, R.job);
  swap(TAB.documents, D.job);
  var map = renames_();
  map[lower] = to;
  delete map[target];
  PropertiesService.getScriptProperties().setProperty('renames', JSON.stringify(map));
  return true;
}

// ---------- receipts ----------

function ensureForm_() {
  var id = getSetting_('Receipt form id');
  var form = null;
  if (id) {
    try { form = FormApp.openById(id); } catch (err) { form = null; }
  }
  if (!form) {
    form = FormApp.create(getSetting_('Business name') + ' receipts');
    form.setDescription('Snap a material receipt and pick the job.');
    form.addListItem().setTitle(Q.job).setRequired(true);
    form.addTextItem().setTitle(Q.vendor);
    form.addTextItem().setTitle(Q.amount).setRequired(true)
      .setValidation(FormApp.createTextValidation().requireNumber().setHelpText('Numbers only, like 84.50').build());
    var bill = form.addMultipleChoiceItem().setTitle(Q.bill).setRequired(true);
    bill.setChoices([bill.createChoice('No'), bill.createChoice('Yes')]);
    bill.setHelpText('No: materials are included in the job price. Yes: add this receipt to the invoice.');
    form.addParagraphTextItem().setTitle(Q.notes);
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss_().getId());
    setSetting_('Receipt form id', form.getId());
    setSetting_('Receipt form', form.getPublishedUrl());
  }
  refreshJobChoices_();
  return form;
}

// one-off trigger (soon_): brings the receipt form's job list up to date
function refreshJobChoices() {
  removeTrigger_('refreshJobChoices');
  refreshJobChoices_();
}

function refreshJobChoices_() {
  var id = getSetting_('Receipt form id');
  if (!id) return;
  var form = FormApp.openById(id);
  var item = form.getItems(FormApp.ItemType.LIST).filter(function (i) { return i.getTitle() === Q.job; })[0];
  if (!item) return;
  var names = activeJobs_().map(function (j) { return j.name; });
  names.push(SHOP);
  item.asListItem().setChoiceValues(names);
}

function onReceipt(e) {
  var v = (e && e.namedValues) || {};
  var first = function (k) { return v[k] && v[k].length ? String(v[k][0]) : ''; };
  var photo = first(Q.photo);
  var match = /[-\w]{25,}/.exec(photo);
  var sheet = ss_().getSheetByName(TAB.receipts);
  sheet.appendRow([
    new Date(),
    currentName_(first(Q.job)),
    first(Q.vendor),
    Number(first(Q.amount)) || 0,
    first(Q.bill) || 'No',
    photo,
    match ? match[0] : '',
    first(Q.notes),
    '',
    photo ? 'Photo' : NO_RECEIPT,
  ]);
  updateJobStats_();
}

// ---------- weekly report ----------

function sundayReport() {
  var tz = Session.getScriptTimeZone();
  var week = weekRange_(new Date());
  updateJobStats_();

  var byJob = {};
  var shopByTask = {};
  var jobSecs = 0;
  var shopSecs = 0;
  var log = ss_().getSheetByName(TAB.log);
  if (log.getLastRow() > 1) {
    log.getRange(2, 1, log.getLastRow() - 1, 6).getValues().forEach(function (r) {
      var day = asDate_(r[0]);
      if (!day || day < week.start || day > week.end) return;
      var job = String(r[1]);
      var task = String(r[2]);
      var secs = Number(r[4]) || 0;
      if (String(r[5]) === 'Shop' || job === SHOP) {
        shopSecs += secs;
        shopByTask[task] = (shopByTask[task] || 0) + secs;
      } else {
        jobSecs += secs;
        byJob[job] = byJob[job] || {};
        byJob[job][task] = (byJob[job][task] || 0) + secs;
      }
    });
  }

  var mats = 0;
  var matsByJob = {};
  receiptRows_().forEach(function (r) {
    var day = asDate_(r.date);
    if (!day || day < week.start || day > week.end) return;
    mats += r.amount;
    matsByJob[r.job] = (matsByJob[r.job] || 0) + r.amount;
  });

  var done = [];
  var jobsSheet = ss_().getSheetByName(TAB.jobs);
  if (jobsSheet.getLastRow() > 1) {
    jobsSheet.getRange(2, 1, jobsSheet.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
      var day = asDate_(r[J.completed - 1]);
      if (!day || day < week.start || day > week.end) return;
      done.push({ name: r[J.job - 1], price: Number(r[J.price - 1]) || 0, hours: Number(r[J.hours - 1]) || 0, mats: Number(r[J.materials - 1]) || 0, rate: r[J.rate - 1] });
    });
  }

  var h = function (s) { return Math.round((s / 3600) * 10) / 10; };
  var money = function (n) { return '$' + (Math.round(n * 100) / 100).toFixed(2); };
  var label = Utilities.formatDate(week.start, tz, 'MMM d') + ' – ' + Utilities.formatDate(week.end, tz, 'MMM d, yyyy');

  // the Weekly tab: one readable block, rewritten each week
  var rows = [['Week of ' + label, ''], ['', ''], ['Total hours', h(jobSecs + shopSecs)], ['Job hours', h(jobSecs)], ['Shop hours (not billed)', h(shopSecs)], ['Materials spent', money(mats)], ['', ''], ['Hours by job', '']];
  Object.keys(byJob).sort().forEach(function (job) {
    var tasks = byJob[job];
    var total = Object.keys(tasks).reduce(function (a, t) { return a + tasks[t]; }, 0);
    var detail = Object.keys(tasks).map(function (t) { return t + ' ' + h(tasks[t]) + 'h'; }).join(', ');
    rows.push([job, h(total) + 'h  (' + detail + ')' + (matsByJob[job] ? '  materials ' + money(matsByJob[job]) : '')]);
  });
  rows.push(['', ''], ['Shop by task', '']);
  Object.keys(shopByTask).sort().forEach(function (t) { rows.push([t, h(shopByTask[t]) + 'h']); });
  rows.push(['', ''], ['Jobs finished this week', '']);
  done.forEach(function (d) {
    rows.push([d.name, money(d.price) + ' · ' + d.hours + 'h total · materials in price ' + money(d.mats) + (d.rate !== '' ? ' · ' + money(d.rate) + '/hr' : '')]);
  });
  var weekly = ss_().getSheetByName(TAB.weekly);
  weekly.clear();
  weekly.getRange(1, 1, rows.length, 2).setValues(rows);
  weekly.getRange(1, 1).setFontWeight('bold').setFontSize(14);
  weekly.setColumnWidth(1, 240);
  weekly.setColumnWidth(2, 640);

  var revenue = done.reduce(function (a, d) { return a + d.price; }, 0);
  ss_().getSheetByName(TAB.weeks)
    .appendRow([week.start, h(jobSecs + shopSecs), h(jobSecs), h(shopSecs), mats, done.length, revenue, h(weekData_(week).studioSecs)]);

  var html = '<h2>Week of ' + label + '</h2>' +
    '<p><b>' + h(jobSecs + shopSecs) + 'h</b> total: ' + h(jobSecs) + 'h on jobs, ' + h(shopSecs) + 'h shop. Materials ' + money(mats) + '.</p>' +
    '<table cellpadding="4">' + rows.slice(7).map(function (r) {
      return '<tr><td><b>' + escape_(String(r[0])) + '</b></td><td>' + escape_(String(r[1])) + '</td></tr>';
    }).join('') + '</table>' +
    '<p><a href="' + ss_().getUrl() + '">Open the sheet</a></p>';
  var pdf = weeklyPdf_(week);
  MailApp.sendEmail({ to: weeklyEmail_(), subject: getSetting_('Business name') + ' · week of ' + label, htmlBody: html + '<p>The full report is attached as a PDF.</p>', attachments: [pdf] });
}

// ---------- weekly PDF report ----------

// Run this any time from the Jobo menu (or the editor) to get this week's PDF so far.
// It saves to Drive and emails it; it does not touch the Weekly or Weeks tabs.
function weeklyPdfNow() {
  var pdf = weeklyPdf_(weekRange_(new Date()));
  var label = pdf.getName().replace(/\.pdf$/, '');
  MailApp.sendEmail({ to: reportEmail_(), subject: label + ' (so far)', htmlBody: '<p>This week so far is attached.</p>', attachments: [pdf] });
  try { ss_().toast('Weekly PDF emailed and saved to Drive', 'Jobo', 5); } catch (e) {}
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Jobo')
    .addItem('Weekly PDF now', 'weeklyPdfNow')
    .addToUi();
}

// one job, all time: the branded private job file (BrandedPdf.gs), emailed. Jobo's Office > Job file runs this.
function jobSummaryNow(name) {
  return jobFileNow_(String(name || '').trim());
}

function weekData_(week) {
  var ss = ss_();
  var d = { studioSecs: 0, studioDay: [0, 0, 0, 0, 0, 0, 0], studioRows: [], byJob: {}, jobDay: {}, shopByTask: {}, shopDay: [0, 0, 0, 0, 0, 0, 0], byDay: [0, 0, 0, 0, 0, 0, 0], jobSecs: 0, shopSecs: 0, receipts: [], mats: 0, done: [], active: [], info: {} };
  var log = ss.getSheetByName(TAB.log);
  if (log.getLastRow() > 1) {
    log.getRange(2, 1, log.getLastRow() - 1, 6).getValues().forEach(function (r) {
      var day = asDate_(r[0]);
      if (!day || day < week.start || day > week.end) return;
      var job = String(r[1]), task = String(r[2]), secs = Number(r[4]) || 0;
      var i = (day.getDay() + 6) % 7;
      d.byDay[i] += secs;
      if (String(r[5]) === 'Shop' || job === SHOP) {
        d.shopSecs += secs;
        d.shopDay[i] += secs;
        d.shopByTask[task] = (d.shopByTask[task] || 0) + secs;
      } else {
        d.jobSecs += secs;
        d.byJob[job] = d.byJob[job] || {};
        d.byJob[job][task] = (d.byJob[job][task] || 0) + secs;
        d.jobDay[job] = d.jobDay[job] || [0, 0, 0, 0, 0, 0, 0];
        d.jobDay[job][i] += secs;
      }
    });
  }
  var studio = ss.getSheetByName(TAB.studio);
  if (studio && studio.getLastRow() > 1) {
    studio.getRange(2, 1, studio.getLastRow() - 1, 5).getValues().forEach(function (r) {
      var day = asDate_(r[0]);
      if (!day || day < week.start || day > week.end) return;
      var secs = (Number(r[3]) || 0) * 3600;
      d.studioSecs += secs;
      d.studioDay[(day.getDay() + 6) % 7] += secs;
      d.studioRows.push({ day: day, inAt: r[1], outAt: r[2], secs: secs, auto: String(r[4]) === 'Yes' });
    });
  }
  receiptRows_().forEach(function (r) {
    var day = asDate_(r.date);
    if (!day || day < week.start || day > week.end) return;
    d.receipts.push(r);
    d.mats += r.amount;
  });
  var jobs = ss.getSheetByName(TAB.jobs);
  if (jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
      var name = String(r[J.job - 1]).trim();
      if (!name) return;
      var day = asDate_(r[J.completed - 1]);
      var isDone = String(r[J.status - 1]).toLowerCase() === 'done';
      var row = { reopened: asDate_(r[J.reopened - 1]), hoursBefore: Number(r[J.hoursBefore - 1]) || 0, name: name, client: r[J.client - 1], price: Number(r[J.price - 1]) || 0, hours: Number(r[J.hours - 1]) || 0, mats: Number(r[J.materials - 1]) || 0, rate: r[J.rate - 1], done: isDone, completed: day, doneThisWeek: isDone && day && day >= week.start && day <= week.end };
      d.info[name] = row;
      if (row.doneThisWeek) d.done.push(row);
      else if (!isDone) d.active.push(row);
    });
  }
  return d;
}

function weeklyPdf_(week) {
  updateJobStats_();
  var tz = Session.getScriptTimeZone();
  var d = weekData_(week);
  var biz = String(getSetting_('Business name') || 'Lucky Catalog 8');
  var label = Utilities.formatDate(week.start, tz, 'MMM d') + ' – ' + Utilities.formatDate(week.end, tz, 'MMM d, yyyy');
  var hrs = function (sec) { return (Math.round((sec / 3600) * 10) / 10).toFixed(1); };
  var money = function (n) { return '$' + (Math.round(n * 100) / 100).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); };
  var e = escape_;
  var sum = function (o) { var t = 0; for (var k in o) t += o[k]; return t; };
  var revenue = d.done.reduce(function (a, x) { return a + x.price; }, 0);
  var dayNames = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];

  var GREEN = '#2fb35a', AMBER = '#e0a020', INK = '#16181b', RED = '#d9482f', BLUE = '#3b6fd8';

  // the PDF converter drops backgrounds, so bars are drawn with thick borders
  var bar = function (sec, max, color) {
    if (!sec || !max) return '<table class="bar"><tr><td style="border-top:10px solid #e6e3dc"></td></tr></table>';
    var pct = Math.max(2, Math.round((sec / max) * 100));
    return '<table class="bar"><tr><td style="width:' + pct + '%;border-top:10px solid ' + color + '"></td><td style="width:' + (100 - pct) + '%;border-top:10px solid #e6e3dc"></td></tr></table>';
  };
  var tiles = function (list) {
    return '<table class="tiles"><tr>' + list.map(function (t) {
      return '<td class="tile" style="width:' + Math.floor(100 / list.length) + '%;border-top:6px solid ' + t[2] + '"><div class="big">' + t[0] + '</div><div class="small">' + t[1] + '</div></td>';
    }).join('') + '</tr></table>';
  };
  var section = function (title) { return '<h2>' + e(title) + '</h2>'; };
  var header = function (title, sub, color, first) {
    return '<div class="page' + (first ? '' : ' brk') + '"><div class="top" style="border-bottom-color:' + color + '"><div class="kicker">' + e(biz.toUpperCase()) + ' · ' + e(label.toUpperCase()) + '</div><div class="biz">' + e(title) + '</div>' + (sub ? '<div class="sub">' + sub + '</div>' : '') + '</div><div class="wrap">';
  };
  var close = '</div></div>';
  var days = function (arr, color) {
    var max = Math.max.apply(null, arr);
    var out = '<table class="grid">';
    dayNames.forEach(function (name, i) {
      var date = new Date(week.start); date.setDate(week.start.getDate() + i);
      out += '<tr><td style="width:18%">' + name + ' <span class="muted">' + Utilities.formatDate(date, tz, 'M/d') + '</span></td><td style="width:70%">' + bar(arr[i], max, color) + '</td><td class="num">' + (arr[i] ? hrs(arr[i]) + 'h' : '<span class="muted">–</span>') + '</td></tr>';
    });
    return out + '</table>';
  };
  var taskTable = function (tasks, color) {
    var names = Object.keys(tasks).sort(function (a, b) { return tasks[b] - tasks[a]; });
    if (!names.length) return '<p class="muted">No time logged this week.</p>';
    var max = tasks[names[0]], total = sum(tasks);
    var out = '<table class="grid"><tr><th>Task</th><th></th><th class="num">Hours</th><th class="num">Share</th></tr>';
    names.forEach(function (t) {
      out += '<tr><td style="width:22%">' + e(t) + '</td><td style="width:55%">' + bar(tasks[t], max, color) + '</td><td class="num">' + hrs(tasks[t]) + 'h</td><td class="num muted">' + Math.round((tasks[t] / total) * 100) + '%</td></tr>';
    });
    return out + '</table>';
  };
  var receiptTable = function (list, showJob) {
    if (!list.length) return '<p class="muted">No receipts this week.</p>';
    var total = 0;
    var out = '<table class="grid"><tr><th>Date</th>' + (showJob ? '<th>Job</th>' : '') + '<th>Vendor</th><th>Notes</th><th>On invoice?</th><th class="num">Amount</th></tr>';
    list.forEach(function (r) {
      var day = asDate_(r.date);
      total += r.amount;
      out += '<tr><td>' + (day ? Utilities.formatDate(day, tz, 'EEE M/d') : '') + '</td>' + (showJob ? '<td>' + e(r.job) + '</td>' : '') + '<td>' + e(r.vendor) + '</td><td class="muted">' + e(r.notes) + '</td><td>' + (r.bill ? 'Yes' : 'No') + '</td><td class="num">' + money(r.amount) + '</td></tr>';
    });
    return out + '<tr><td><b>Total</b></td>' + (showJob ? '<td></td>' : '') + '<td></td><td></td><td></td><td class="num"><b>' + money(total) + '</b></td></tr></table>';
  };

  var html = '<html><head><style>' +
    'body{font-family:Helvetica,Arial,sans-serif;color:#16181b;font-size:10.5pt;margin:0}' +
    '.brk{page-break-before:always}' +
    '.top{color:#16181b;padding:16px 22px 10px;border-top:14px solid #16181b;border-bottom:8px solid #ffc23a}' +
    '.kicker{color:#8a6400;font-size:9pt;font-weight:bold;letter-spacing:3px}' +
    '.top .biz{font-size:24pt;font-weight:bold;letter-spacing:1px;margin-top:4px}' +
    '.top .sub{color:#555;font-size:10pt;margin-top:3px}' +
    '.wrap{padding:6px 22px 20px}' +
    'h2{font-size:12pt;letter-spacing:2px;text-transform:uppercase;border-bottom:2px solid #16181b;padding-bottom:3px;margin:20px 0 8px}' +
    'table{border-collapse:collapse;width:100%}' +
    '.tiles{margin-top:14px}.tiles td.tile{padding:10px 8px;border-right:8px solid #fff;border-bottom:1px solid #d8d5cc;vertical-align:top}' +
    '.big{font-size:19pt;font-weight:bold}.small{font-size:8.5pt;color:#555;text-transform:uppercase;letter-spacing:1px;margin-top:2px}' +
    '.grid th{font-size:8.5pt;text-transform:uppercase;letter-spacing:1px;color:#555;text-align:left;padding:4px 6px;border-bottom:1px solid #bbb}' +
    '.grid td{padding:5px 6px;border-bottom:1px solid #e2e0da;vertical-align:middle}' +
    '.grid td.num,.grid th.num{text-align:right;white-space:nowrap}' +
    '.bar td{height:0;padding:0;font-size:1px;line-height:1px}' +
    '.muted{color:#777}.note{color:#777;font-size:8.5pt;margin-top:18px}' +
    '</style></head><body>';

  // ---- one page per job: anything with time, receipts, or finished this week ----
  var jobNames = {};
  Object.keys(d.byJob).forEach(function (j) { jobNames[j] = true; });
  d.receipts.forEach(function (r) { if (r.job && r.job !== SHOP) jobNames[r.job] = true; });
  d.done.forEach(function (x) { jobNames[x.name] = true; });
  var jobList = Object.keys(jobNames).sort(function (a, b) { return sum(d.byJob[b] || {}) - sum(d.byJob[a] || {}); });
  var first = true;

  jobList.forEach(function (j) {
    var info = d.info[j] || { client: '', price: 0, hours: 0, mats: 0, rate: '', done: false };
    var tasks = d.byJob[j] || {};
    var weekSecs = sum(tasks);
    var receipts = d.receipts.filter(function (r) { return r.job === j; });
    var weekMats = receipts.reduce(function (a, r) { return a + r.amount; }, 0);
    var status = info.doneThisWeek ? 'Finished ' + Utilities.formatDate(info.completed, tz, 'EEE MMM d') : info.done ? 'Done' : 'Open';
    var sub = [info.client ? e(String(info.client)) : '', status, info.price ? money(info.price) + ' quoted' : ''].filter(String).join(' · ');
    html += header(j, sub, GREEN, first); first = false;
    var t = [[hrs(weekSecs) + 'h', 'This week', GREEN], [info.hours + 'h', 'All time', INK], [money(weekMats), 'Materials this week', RED]];
    if (info.done && info.rate !== '' && info.rate !== null) t.push([money(Number(info.rate)), 'Effective $/hr', BLUE]);
    else if (info.price && info.hours) t.push([money(info.price / info.hours), '$/hr so far', BLUE]);
    html += tiles(t);
    if (info.reopened) {
      html += '<p class="note">Reopened ' + Utilities.formatDate(info.reopened, tz, 'EEE MMM d') + '. Original work ' + info.hoursBefore + 'h, after reopening ' + (Math.round((info.hours - info.hoursBefore) * 100) / 100) + 'h.</p>';
    }
    html += section('Time by task') + taskTable(tasks, GREEN);
    html += section('Time by day') + days(d.jobDay[j] || [0, 0, 0, 0, 0, 0, 0], GREEN);
    html += section('Material receipts') + receiptTable(receipts, false);
    html += close;
  });

  // ---- shop page ----
  var shopReceipts = d.receipts.filter(function (r) { return r.job === SHOP; });
  html += header('Shop', 'Not billed to any job', AMBER, first); first = false;
  html += tiles([[hrs(d.shopSecs) + 'h', 'Shop time this week', AMBER], [(d.shopSecs + d.jobSecs ? Math.round((d.shopSecs / (d.shopSecs + d.jobSecs)) * 100) : 0) + '%', 'Of all your time', INK], [money(shopReceipts.reduce(function (a, r) { return a + r.amount; }, 0)), 'Shop materials', RED]]);
  html += section('Time by task') + taskTable(d.shopByTask, AMBER);
  html += section('Time by day') + days(d.shopDay, AMBER);
  html += section('Material receipts') + receiptTable(shopReceipts, false);
  html += close;

  // ---- studio ----
  html += header('Studio', 'Clocked in at the studio, separate from job and shop time', BLUE, first); first = false;
  var studioDays = d.studioDay.filter(function (x) { return x > 0; }).length;
  html += tiles([[hrs(d.studioSecs) + 'h', 'In the studio', BLUE], [String(studioDays), 'Days in', INK], [studioDays ? hrs(d.studioSecs / studioDays) + 'h' : '–', 'Average day', INK], [d.studioSecs ? Math.round(((d.jobSecs + d.shopSecs) / d.studioSecs) * 100) + '%' : '–', 'Of studio time logged on work', GREEN]]);
  html += section('Time by day') + days(d.studioDay, BLUE);
  html += section('Clock ins');
  if (!d.studioRows.length) html += '<p class="muted">No studio time this week.</p>';
  else {
    html += '<table class="grid"><tr><th>Day</th><th>In</th><th>Out</th><th class="num">Hours</th></tr>';
    d.studioRows.forEach(function (x) {
      var t = function (v) { var dd = asDate_(v) || (v instanceof Date ? v : null); return dd ? Utilities.formatDate(dd, tz, 'h:mm a') : ''; };
      html += '<tr><td>' + Utilities.formatDate(x.day, tz, 'EEE M/d') + '</td><td>' + t(x.inAt) + '</td><td>' + t(x.outAt) + (x.auto ? ' <span class="muted">(auto)</span>' : '') + '</td><td class="num">' + hrs(x.secs) + 'h</td></tr>';
    });
    html += '</table>';
  }
  html += close;

  // ---- everything ----
  html += header('Everything', 'Jobs and shop together', INK, first);
  html += tiles([[hrs(d.studioSecs) + 'h', 'Studio (clocked in)', BLUE], [hrs(d.jobSecs + d.shopSecs) + 'h', 'Total logged', INK], [hrs(d.jobSecs) + 'h', 'On jobs', GREEN], [hrs(d.shopSecs) + 'h', 'Shop (not billed)', AMBER], [money(d.mats), 'Materials spent', RED], [String(d.done.length), 'Jobs finished', BLUE]]);
  // hourly rate, two ways. jobs finished this week: their price over all hours ever logged on them,
  // then the same with this week's shop time added on top.
  var doneHours = d.done.reduce(function (acc, x) { return acc + x.hours; }, 0);
  var withShop = doneHours + d.shopSecs / 3600;
  html += section('Hourly rate (jobs finished this week)');
  if (!d.done.length || !doneHours) html += '<p class="muted">No finished jobs with logged hours this week.</p>';
  else {
    html += tiles([[money(revenue / doneHours), 'Per hour, job time only', GREEN], [money(revenue / withShop), 'Per hour, incl. shop time', AMBER], [money(revenue), 'Earned', BLUE], [(Math.round(withShop * 10) / 10).toFixed(1) + 'h', 'Job + shop hours', INK]]);
    html += '<p class="note">Job time only: price of jobs finished this week divided by every hour logged on those jobs. Incl. shop: the same price divided by those hours plus this week\'s shop hours.</p>';
  }
  html += section('Time by day');
  var maxDay = Math.max.apply(null, d.byDay);
  html += '<table class="grid"><tr><th>Day</th><th></th><th class="num">Jobs</th><th class="num">Shop</th><th class="num">Total</th></tr>';
  dayNames.forEach(function (name, i) {
    var date = new Date(week.start); date.setDate(week.start.getDate() + i);
    var jobDaySecs = d.byDay[i] - d.shopDay[i];
    html += '<tr><td style="width:15%">' + name + ' <span class="muted">' + Utilities.formatDate(date, tz, 'M/d') + '</span></td><td style="width:50%">' + bar(d.byDay[i], maxDay, INK) + '</td><td class="num">' + (jobDaySecs ? hrs(jobDaySecs) + 'h' : '–') + '</td><td class="num">' + (d.shopDay[i] ? hrs(d.shopDay[i]) + 'h' : '–') + '</td><td class="num"><b>' + (d.byDay[i] ? hrs(d.byDay[i]) + 'h' : '–') + '</b></td></tr>';
  });
  html += '</table>';

  html += section('Where the time went');
  var rows = jobList.filter(function (j) { return d.byJob[j]; }).map(function (j) { return [j, sum(d.byJob[j]), GREEN]; });
  if (d.shopSecs) rows.push(['Shop', d.shopSecs, AMBER]);
  if (!rows.length) html += '<p class="muted">No time logged this week.</p>';
  else {
    var maxRow = Math.max.apply(null, rows.map(function (r) { return r[1]; }));
    var all = d.jobSecs + d.shopSecs;
    html += '<table class="grid"><tr><th>Job</th><th></th><th class="num">Hours</th><th class="num">Share</th></tr>';
    rows.forEach(function (r) {
      html += '<tr><td style="width:25%"><b>' + e(r[0]) + '</b></td><td style="width:52%">' + bar(r[1], maxRow, r[2]) + '</td><td class="num">' + hrs(r[1]) + 'h</td><td class="num muted">' + Math.round((r[1] / all) * 100) + '%</td></tr>';
    });
    html += '</table>';
  }

  html += section('Jobs finished this week');
  if (!d.done.length) html += '<p class="muted">No jobs marked done this week.</p>';
  else {
    html += '<table class="grid"><tr><th>Job</th><th>Client</th><th class="num">Price</th><th class="num">Hours (all time)</th><th class="num">Materials in price</th><th class="num">Effective $/hr</th></tr>';
    d.done.forEach(function (x) {
      html += '<tr><td><b>' + e(x.name) + '</b></td><td>' + e(String(x.client || '')) + '</td><td class="num">' + money(x.price) + '</td><td class="num">' + x.hours + 'h</td><td class="num">' + money(x.mats) + '</td><td class="num"><b>' + (x.rate !== '' && x.rate !== null ? money(Number(x.rate)) : '–') + '</b></td></tr>';
    });
    html += '<tr><td><b>Total</b></td><td></td><td class="num"><b>' + money(revenue) + '</b></td><td></td><td></td><td></td></tr></table>';
  }

  html += section('Still open');
  if (!d.active.length) html += '<p class="muted">No open jobs.</p>';
  else {
    html += '<table class="grid"><tr><th>Job</th><th>Client</th><th class="num">Price</th><th class="num">Hours so far</th></tr>';
    d.active.forEach(function (x) {
      html += '<tr><td><b>' + e(x.name) + '</b></td><td>' + e(String(x.client || '')) + '</td><td class="num">' + (x.price ? money(x.price) : '–') + '</td><td class="num">' + x.hours + 'h</td></tr>';
    });
    html += '</table>';
  }

  html += section('All material receipts') + receiptTable(d.receipts, true);
  html += '<p class="note">Private records. Made by Jobo on ' + e(Utilities.formatDate(new Date(), tz, 'EEE MMM d, yyyy h:mm a')) + '.</p>';
  html += close + '</body></html>';

  var name = biz + ' weekly report ' + Utilities.formatDate(week.start, tz, 'yyyy-MM-dd');
  var pdf = Utilities.newBlob(html, 'text/html', name + '.html').getAs('application/pdf').setName(name + '.pdf');
  var root = child_(DriveApp.getRootFolder(), biz);
  var folder = child_(root, 'Weekly reports');
  var old = folder.getFilesByName(name + '.pdf');
  while (old.hasNext()) old.next().setTrashed(true);
  folder.createFile(pdf);
  return pdf;
}

function weekRange_(now) {
  var d = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  var dow = d.getDay(); // 0 sunday
  var start = new Date(d);
  start.setDate(d.getDate() - (dow === 0 ? 6 : dow - 1));
  var end = new Date(start);
  end.setDate(start.getDate() + 6);
  end.setHours(23, 59, 59, 999);
  return { start: start, end: end };
}

// ---------- branded invoices (made right here, same layout as the lc8-documents skill) ----------

// Jobo's Office > Invoice a job marks the job "Requested" in the Jobs tab's Invoice column (or Extra
// invoice, for billed work after a reopen) and makes the branded PDF on the spot: next invoice number
// from Settings, PDF filed in the job's Drive folder, a row on the Documents tab, the number written over
// "Requested", and the PDF emailed to the report email. Nothing ever goes to a client.
// If it can't be made (no client name or price), the cell says "Needs info: ..." and the email says what's
// missing; fix the row and press Invoice again. Anything left "Requested" is retried by hourly().
var REQUESTED = 'Requested';
var NEEDS_INFO = 'Needs info';

function isRequested_(v) {
  return String(v || '').trim().toLowerCase() === REQUESTED.toLowerCase();
}

function needsInfo_(v) {
  return String(v || '').trim().toLowerCase().indexOf(NEEDS_INFO.toLowerCase()) === 0;
}

// returns { made: ['LC8-1001'], problems: ['no client name'], already: 'LC8-1001' or '', requested: n }
function requestInvoice_(jobName) {
  var only = String(jobName || '').trim().toLowerCase();
  var jobs = ss_().getSheetByName(TAB.jobs);
  var out = { made: [], problems: [], already: '', requested: 0 };
  if (!only || jobs.getLastRow() < 2) return out;
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    var name = String(r[J.job - 1]).trim();
    if (name.toLowerCase() !== only || !isFinished_(r[J.status - 1])) continue;
    var row = i + 2;
    var inv = r[J.invoice - 1];
    var extra = r[J.extraInvoice - 1];
    var wantsExtra = asDate_(r[J.reopened - 1]) && String(r[J.billExtra - 1]) === 'Yes';
    var open = function (v) { return !v || isRequested_(v) || needsInfo_(v); };
    if (open(inv)) { jobs.getRange(row, J.invoice).setValue(REQUESTED); out.requested++; }
    if (wantsExtra && open(extra)) { jobs.getRange(row, J.extraInvoice).setValue(REQUESTED); out.requested++; }
    if (!out.requested) {
      // already invoiced: email the existing invoice(s) again
      var sent = [inv, wantsExtra ? extra : ''].filter(function (v) { return v && !open(v); }).map(cellText_);
      if (sent.length) {
        resendInvoices_(name, sent);
        out.already = sent[sent.length - 1];
      }
      return out;
    }
    SpreadsheetApp.flush();
    var res = makeRequestedInvoices_(name);
    out.made = res.made;
    out.problems = res.problems;
    break;
  }
  return out;
}

// makes every "Requested" invoice (one job, or all when no name is given). safe to run again.
function makeRequestedInvoices_(onlyJob) {
  var only = String(onlyJob || '').trim().toLowerCase();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var res = { made: [], problems: [] };
  try {
    var jobs = ss_().getSheetByName(TAB.jobs);
    if (!jobs || jobs.getLastRow() < 2) return res;
    var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
    var todo = [];
    data.forEach(function (r, i) {
      var name = String(r[J.job - 1]).trim();
      if (!name || (only && name.toLowerCase() !== only)) return;
      if (isRequested_(r[J.invoice - 1])) todo.push({ row: i + 2, r: r, extra: false });
      if (isRequested_(r[J.extraInvoice - 1])) todo.push({ row: i + 2, r: r, extra: true });
    });
    if (!todo.length) return res;
    var assets = brandAssets_();
    var made = [];
    todo.forEach(function (t) {
      var x = makeInvoice_(jobs, t.row, t.r, t.extra, assets);
      if (x.number) made.push(x);
      else res.problems.push(x.problem);
    });
    made.forEach(function (m) {
      docDraft_({ kind: 'Invoice', number: m.number, title: m.job, client: m.client, to: m.email, amount: m.amount, blob: m.blob, url: m.url, folder: m.folder, note: m.note });
    });
    if (made.length) res.made = made.map(function (m) { return m.number; });
    return res;
  } finally {
    lock.releaseLock();
  }
}

function makeInvoice_(jobs, row, r, extra, assets) {
  var name = String(r[J.job - 1]).trim();
  var col = extra ? J.extraInvoice : J.invoice;
  var price = Number(extra ? r[J.extraPrice - 1] : r[J.price - 1]) || 0;
  var client = String(r[J.client - 1] || '').trim();
  var missing = [];
  if (!client) missing.push('client name');
  if (!(price > 0)) missing.push(extra ? 'extra price' : 'price');
  if (missing.length) {
    jobs.getRange(row, col).setValue(NEEDS_INFO + ': ' + missing.join(', '));
    var why = name + (extra ? ' (additional work)' : '') + ': no ' + missing.join(' or ');
    MailApp.sendEmail({ to: reportEmail_(), subject: 'Invoice not made: ' + name, htmlBody: '<p>' + escape_(why) + '.</p><p>Fill it in on the Jobs tab, then press Invoice a job on Jobo again.</p>' });
    return { problem: why };
  }

  var tz = Session.getScriptTimeZone();
  var settings = settingsMap_();
  var prefix = String(settings['Invoice prefix'] || 'LC8-');
  var next = Number(settings['Next invoice number']) || 1001;
  var number = prefix + next;
  var date = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var reopened = asDate_(r[J.reopened - 1]);
  var title = extra ? name + ' (additional work)' : name;

  // material receipts marked "Add to invoice?" = Yes (extra work: only those since the reopen)
  var billed = receiptRows_().filter(function (x) {
    if (x.job !== name || !x.bill) return false;
    if (!extra) return true;
    var d = asDate_(x.date);
    return d && reopened && d >= reopened;
  });
  var items = [{ description: title, amount: price }];
  billed.forEach(function (b) {
    var head = b.vendor || b.what || 'receipt';
    var about = [b.vendor ? b.what : '', b.notes.replace(/^Added on Jobo$/, '')].filter(function (x) { return String(x || '').trim(); }).join(', ');
    items.push({ description: 'Materials: ' + head + (about ? ' (' + about + ')' : ''), amount: b.amount });
  });
  // deposits already invoiced come off the final invoice
  if (!extra) {
    documentRows_().forEach(function (d) {
      if (d.type === 'invoice' && d.job === name && isDeposit_(d.notes) && d.amount > 0) items.push({ description: quoteOfDeposit_(d.number) ? 'Less deposit (quote ' + quoteOfDeposit_(d.number) + ')' : 'Less deposit ' + d.number, amount: -d.amount });
    });
  }
  var photos = [], skipped = [];
  billed.forEach(function (b) {
    if (!b.fileId) return;
    try {
      var blob = DriveApp.getFileById(b.fileId).getBlob();
      var type = blob.getContentType();
      var format = type === 'image/jpeg' ? 'JPEG' : type === 'image/png' ? 'PNG' : '';
      if (format) photos.push({ data: Utilities.base64Encode(blob.getBytes()), format: format });
      else skipped.push((b.vendor || 'receipt') + ' (' + type + ')');
    } catch (err) {
      skipped.push(b.vendor || 'receipt');
    }
  });

  var spec = {
    type: 'invoice', number: number, date: date, job: title,
    client: clientBlock_(client, r[J.email - 1], r[J.address - 1]),
    items: items,
    payment_terms: String(settings['Payment terms'] || ''),
    payment_instructions: payInstructions_(settings, items.reduce(function (a, it) { return a + (Number(it.amount) || 0); }, 0)),
    qr: payQr_(number, items.reduce(function (a, it) { return a + (Number(it.amount) || 0); }, 0))
  };
  var bytes = lc8DocPdf_(assets.jsPDF, { regular: assets.regular, bold: assets.bold, mascot: assets.mascot, photos: photos }, spec);
  var total = items.reduce(function (a, it) { return a + (Number(it.amount) || 0); }, 0);

  var fileName = date + ' ' + title + ' - Invoice ' + number + '.pdf';
  var blob = Utilities.newBlob(Array.prototype.slice.call(bytes).map(function (b) { return b > 127 ? b - 256 : b; }), 'application/pdf', fileName);
  var folder = jobFolderFor_(jobs, row, name);
  var file = folder.createFile(blob);

  // only now that the PDF exists: number, Documents row, Jobs cell
  setSetting_('Next invoice number', next + 1);
  var related = extra ? cellText_(jobs.getRange(row, J.invoice).getFormula() || r[J.invoice - 1]) : String(r[J.quote - 1] || '').trim();
  var docs = ss_().getSheetByName(TAB.documents) || ss_().insertSheet(TAB.documents);
  if (docs.getLastRow() === 0) docs.appendRow(['Number', 'Type', 'Date', 'Job', 'Client', 'Amount', 'Related to', 'File link', 'Notes']);
  docs.appendRow([number, 'Invoice', date, name, client, total, related, file.getUrl(), extra ? 'Additional work after reopen. Made from Jobo' : 'Made from Jobo']);
  jobs.getRange(row, col).setFormula('=HYPERLINK("' + file.getUrl() + '","' + number + '")');
  SpreadsheetApp.flush();

  return { number: number, job: title, client: client, email: String(r[J.email - 1] || '').trim(), amount: total, total: '$' + total.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','), url: file.getUrl(), folder: folder.getName(), blob: blob,
    note: skipped.length ? 'Receipt photos not attached (only JPEG/PNG can go in the PDF): ' + skipped.join(', ') : '' };
}

// the job's own folder (Jobs tab "Drive folder"); made in the Jobs folder if missing or broken
function jobFolderFor_(jobs, row, name) {
  var id = idFromUrl_(String(jobs.getRange(row, J.folder).getValue() || ''));
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) {}
  }
  var folder = child_(jobsFolder_(), name);
  jobs.getRange(row, J.folder).setValue(folder.getUrl());
  return folder;
}

// fonts, mascot and the PDF library, from this repo's sheet/assets (checked against fixed hashes)
var ASSET_BASE = 'https://raw.githubusercontent.com/luckycatalog/jobclock/main/sheet/assets/';
var ASSET_SHA256 = {
  'jspdf.umd.min.js': 'e6551fcdc32f09d6853b2c5126d18d01d9447e0da618a41a11ebeee0f6c20d54',
  'DejaVuSans.ttf': 'ae7b7855e115a5966d8b1b3f80f254ccc117ec86f9965e202ee2940453837280',
  'DejaVuSans-Bold.ttf': '5c1247acef7f2b8522a31742c76d6adcb5569bacc0be7ceaa4dc39dd252ce895',
  'mascot.png': '95899340a7f7e2179cf7af3016ac6122bf891f6720e51387d46eb82216a41aec',
  'mascot-striped.png': '5d5e54ba1c975b1e235841d860fab9238cdb4161308d989215f6626be6984543',
  'qrcode.js': '79ec86f82856005b1c887905cfccfcfbec3821ca61c7fd5a952faa5f778f791c'
};

function fetchAsset_(name) {
  var res = UrlFetchApp.fetch(ASSET_BASE + name, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('could not fetch ' + name + ' (' + res.getResponseCode() + ')');
  var bytes = res.getContent();
  var hex = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
  if (hex !== ASSET_SHA256[name]) throw new Error(name + ' does not match its checksum');
  return bytes;
}

function brandAssets_(withPrivate) {
  var g = globalThis;
  lc8Polyfill_(g);
  if (!g.jspdf) (0, eval)(Utilities.newBlob(fetchAsset_('jspdf.umd.min.js')).getDataAsString());
  return {
    jsPDF: g.jspdf.jsPDF,
    regular: Utilities.base64Encode(fetchAsset_('DejaVuSans.ttf')),
    bold: Utilities.base64Encode(fetchAsset_('DejaVuSans-Bold.ttf')),
    mascot: Utilities.base64Encode(fetchAsset_('mascot.png')),
    privateMascot: withPrivate ? Utilities.base64Encode(fetchAsset_('mascot-striped.png')) : ''
  };
}

// QR code for a link, as rows of '1' (dark) and '0' for BrandedPdf.gs to draw (qrcode-generator, MIT)
function qrModules_(text) {
  var g = globalThis;
  if (!g.qrcode) (0, eval)(Utilities.newBlob(fetchAsset_('qrcode.js')).getDataAsString());
  var q = g.qrcode(0, 'M');
  q.addData(String(text));
  q.make();
  var n = q.getModuleCount(), rows = [];
  for (var r = 0; r < n; r++) {
    var row = '';
    for (var c = 0; c < n; c++) row += q.isDark(r, c) ? '1' : '0';
    rows.push(row);
  }
  return rows;
}

// the branded client details page (web/details in this repo, on GitHub Pages); ?q= ties it to a quote
function clientPageUrl_(quote) {
  var base = String(getSetting_('Client page') || '').trim();
  if (!base) return '';
  return base + (quote ? (base.indexOf('?') < 0 ? '?' : '&') + 'q=' + encodeURIComponent(quote) : '');
}

// the note asking a client for their contact and billing details, for quote and signed copy emails:
// a boxed, bold block that's hard to miss. null when their details are already on file.
// when: 'signed' in their signed copy, 'approve' in a quote email with an approval link (it comes after they
// sign, so no link yet), 'go' in a quote email that needs no approval, 'go pay' when there's a deposit under it
function detailsNote_(client, quote, when) {
  var url = clientPageUrl_(quote) || String(getSetting_('Client form') || '').trim();
  if (!url || clientHasDetails_(client)) return null;
  var need = 'We need your contact and billing details so the invoice and receipts reach you. It takes a minute.';
  var say = {
    signed: ['One more step: add your billing details', need + ' Already sent them? You\'re all set.'],
    approve: ['After you approve: add your billing details', 'Once you sign, you\'ll see a link to add your contact and billing details, so the invoice and receipts reach you. It\'s in your signed copy email too.'],
    go: ['Add your details', need],
    'go pay': ['Add your details', need + ' Then pay below.']
  }[when];
  var title = say[0], line = say[1], link = when !== 'approve';
  return {
    text: '*** ' + title.toUpperCase() + ' ***\n' + line + (link ? '\n' + url : '') + '\n\n',
    html: '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;margin:4px 0 20px"><tr><td style="border:2px solid #111;padding:16px 18px;color:#111">' +
      '<div style="font-weight:bold">' + escape_(title) + '</div><div>' + escape_(line) + '</div>' +
      (link ? '<div style="margin-top:14px"><a href="' + escape_(url) + '" style="display:inline-block;background:#111;color:#fff;font-weight:bold;text-decoration:none;padding:12px 18px">Add your details</a></div>' : '') +
      '</td></tr></table>'
  };
}

// the approval link in a quote email, as a box with a button: { text, html } like detailsNote_
function approveNote_(url) {
  var intro = 'When it all looks right, please approve it here:', line = 'It takes a minute, and you\'ll get a signed copy by email. This link is private to you.';
  return {
    text: intro + ' ' + url + '\n' + line + '\n\n',
    html: '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;margin:4px 0 20px"><tr><td style="border:2px solid #111;padding:16px 18px;color:#111">' +
      '<div style="margin-bottom:12px">' + escape_(intro) + '</div>' +
      '<a href="' + escape_(url) + '" style="display:inline-block;background:#111;color:#fff;font-size:17px;font-weight:bold;text-decoration:none;padding:14px 26px">Review and approve</a>' +
      '<div style="margin-top:12px">' + escape_(line) + '</div>' +
      '<div style="margin-top:12px;font-size:13px;color:#555">Button not working? Open this link:<br><a href="' + escape_(url) + '" style="color:#555;word-break:break-all">' + escape_(url) + '</a></div></td></tr></table>'
  };
}

// a plain email body as HTML, with each note's box (approveNote_, detailsNote_, payNote_) where its text is. '' when no note has a box
function emailHtml_(body, notes) {
  notes = [].concat(notes).filter(function (n) { return n && n.html && body.indexOf(n.text) >= 0; });
  if (!notes.length) return '';
  var html = function (text) {
    return text.split(/\n{2,}/).filter(function (p) { return p.trim(); }).map(function (p) {
      return '<p style="margin:0 0 16px">' + escape_(p.trim()).replace(/https?:\/\/[^\s<]+/g, '<a href="$&" style="word-break:break-all">$&</a>').replace(/\n/g, '<br>') + '</p>';
    }).join('');
  };
  notes.sort(function (a, b) { return body.indexOf(a.text) - body.indexOf(b.text); });
  var out = '', from = 0;
  notes.forEach(function (n) {
    var at = body.indexOf(n.text, from);
    out += html(body.slice(from, at)) + n.html;
    from = at + n.text.length;
  });
  return '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;color:#111">' + out + html(body.slice(from)) + '</div>';
}

// the Drive folder a file sits in. Emails that attach a PDF link its folder, not the file: Gmail shows a file
// link as a second attachment card, so the PDF looked attached twice.
function folderUrl_(fileOrUrl) {
  try {
    var f = typeof fileOrUrl === 'string' ? DriveApp.getFileById(idFromUrl_(fileOrUrl)) : fileOrUrl;
    var parents = f.getParents();
    return parents.hasNext() ? parents.next().getUrl() : '';
  } catch (err) {
    return '';
  }
}

function pdfBlob_(bytes, name) {
  return Utilities.newBlob(Array.prototype.slice.call(bytes).map(function (b) { return b > 127 ? b - 256 : b; }), 'application/pdf', name);
}

// run from the Apps Script editor to check the branded PDF: emails a sample invoice (no number used, nothing logged)
function testBrandedInvoice() {
  var a = brandAssets_();
  var bytes = lc8DocPdf_(a.jsPDF, a, { type: 'invoice', number: 'LC8-SAMPLE', date: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    job: 'Sample job', client: { name: 'Sample client', email: 'client@example.com', address: '1 Example St, Brooklyn, NY', phone: '212-555-0123' }, items: [{ description: 'Sample job', amount: 1200 }],
    payment_terms: String(getSetting_('Payment terms') || '') });
  var blob = Utilities.newBlob(Array.prototype.slice.call(bytes).map(function (b) { return b > 127 ? b - 256 : b; }), 'application/pdf', 'Sample invoice.pdf');
  MailApp.sendEmail({ to: reportEmail_(), subject: 'Sample branded invoice (test)', body: 'Test PDF from the sheet script. Nothing was logged.', attachments: [blob] });
}

// run from the Apps Script editor after updating: approves Gmail drafts (for Overdue) and emails a sample
// receipt, quote and private job file. no numbers used, nothing logged, nothing sent to clients.
function testNewDocs() {
  GmailApp.getDrafts();
  var a = brandAssets_(true);
  var date = today_();
  var client = { name: 'Sample client', email: 'client@example.com', address: '1 Example St, Brooklyn, NY', phone: '212-555-0123' };
  var receipt = pdfBlob_(lc8DocPdf_(a.jsPDF, a, { type: 'receipt', number: 'LC8-R-SAMPLE', date: date, job: 'Sample job', client: client,
    items: [{ description: 'Payment for invoice LC8-SAMPLE: Sample job', amount: 1200 }], paid_date: date, payment_method: 'Zelle', invoice_ref: 'LC8-SAMPLE' }), 'Sample receipt.pdf');
  var quote = pdfBlob_(lc8DocPdf_(a.jsPDF, a, { type: 'quote', number: 'LC8-Q-SAMPLE', date: date, job: 'Sample pedestal', client: { name: 'Sample client' },
    items: [{ description: 'Sample pedestal', amount: 1800 }] }), 'Sample quote.pdf');
  var job = pdfBlob_(lc8JobFilePdf_(a.jsPDF, a, { job: 'Sample job', client: 'Sample client', price: 1200, status: 'Done', completed: date, made: date,
    log: [{ date: date, task: 'Fab', hours: 6 }, { date: date, task: 'Install', hours: 2.5 }], receipts: [{ date: date, vendor: 'Sample vendor', amount: 84.5, add_to_invoice: false }],
    documents: [{ number: 'LC8-SAMPLE', type: 'Invoice', date: date, amount: 1200 }] }), 'Sample job file.pdf');
  MailApp.sendEmail({ to: reportEmail_(), subject: 'Sample receipt, quote and job file (test)', body: 'Test PDFs from the sheet script. Nothing was logged.', attachments: [receipt, quote, job] });
  console.log(JSON.stringify({ archive: archivedJobs_(), overdue: overdueInvoices_() }));
}

function cellText_(v) {
  return String(v).replace(/^=HYPERLINK\("[^"]*","([^"]*)"\)$/, '$1').trim();
}

// emails existing invoices again (PDF attached when it can be opened), found on the Documents tab
function resendInvoices_(name, numbers) {
  var docs = ss_().getSheetByName(TAB.documents);
  var links = {};
  if (docs && docs.getLastRow() > 1) {
    docs.getRange(2, 1, docs.getLastRow() - 1, 8).getValues().forEach(function (d) {
      var n = String(d[D.number - 1]).trim();
      if (numbers.indexOf(n) >= 0 && d[D.link - 1]) links[n] = String(d[D.link - 1]);
    });
  }
  var files = [];
  numbers.forEach(function (n) {
    var id = links[n] && idFromUrl_(links[n]);
    if (!id) return;
    try { files.push(DriveApp.getFileById(id).getBlob()); } catch (err) {}
  });
  MailApp.sendEmail({ to: reportEmail_(), subject: name + ' was already invoiced', attachments: files, htmlBody: '<p>No new invoice made. Existing:</p><ul>' + numbers.map(function (n) {
    return '<li><b>' + escape_(n) + '</b> · ' + escape_(name) + (links[n] ? ' · PDF attached' : ' · (file link not found on the Documents tab)') + '</li>';
  }).join('') + '</ul>' });
}

// the old Monday invoice trigger: removed. Kept as a no-op so a leftover trigger can't fail,
// and hourly() deletes that trigger.
function mondayInvoices() {
  removeTrigger_('mondayInvoices');
}

function removeTrigger_(handler) {
  try {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === handler) ScriptApp.deleteTrigger(t);
    });
  } catch (err) {}
}

// ---------- job life: done, closed ----------

function isFinished_(v) {
  var s = String(v || '').trim().toLowerCase();
  return s === 'done' || s === 'closed';
}

function isClosed_(v) {
  return String(v || '').trim().toLowerCase() === 'closed';
}

// the Status column's dropdown: Active, Done, Closed (set once per version of the list)
function ensureStatusRule_(force) {
  var props = PropertiesService.getScriptProperties();
  if (!force && props.getProperty('statusRule') === STATUSES.join('|')) return;
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs) return;
  jobs.getRange(2, J.status, Math.max(999, jobs.getMaxRows() - 1), 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
  props.setProperty('statusRule', STATUSES.join('|'));
}

// Jobo's Close a job: status Closed (it leaves Jobo, even the Archive), folder moves to Jobs > Closed.
// nothing is deleted. set the Status back to Done in the sheet to bring it back.
function closeJobs_(names) {
  if (!names.length) return [];
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return names;
  var want = {};
  names.forEach(function (n) { want[currentName_(n).toLowerCase()] = true; });
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  data.forEach(function (r, i) {
    if (!want[String(r[J.job - 1]).trim().toLowerCase()]) return;
    jobs.getRange(i + 2, J.status).setValue(CLOSED);
    if (!r[J.completed - 1]) jobs.getRange(i + 2, J.completed).setValue(new Date());
  });
  SpreadsheetApp.flush();
  try { syncClosedFolders_(); } catch (err) { console.error('closed folders: ' + err); }
  names.forEach(function (n) { jobFileDone_(currentName_(n), false); });
  soon_('makeClosedJobFiles');
  return names;
}

// ---------- job file when a job closes ----------

// closed jobs that already got their closing job file (Script Properties "closedFiles")
function jobFileDone_(name, done) {
  var props = PropertiesService.getScriptProperties();
  var map = {};
  try { map = JSON.parse(props.getProperty('closedFiles') || '{}'); } catch (err) {}
  if (done) map[name.toLowerCase()] = true;
  else delete map[name.toLowerCase()];
  props.setProperty('closedFiles', JSON.stringify(map));
  return map;
}

// every closed job gets a final job file in its folder (made right after closing; hourly catches up)
function makeClosedJobFiles() {
  removeTrigger_('makeClosedJobFiles');
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return [];
  var done = {};
  try { done = JSON.parse(PropertiesService.getScriptProperties().getProperty('closedFiles') || '{}'); } catch (err) {}
  var made = [];
  jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var name = String(r[J.job - 1]).trim();
    if (!name || !isClosed_(r[J.status - 1]) || done[name.toLowerCase()]) return;
    try {
      made.push(jobFileNow_(name));
      jobFileDone_(name, true);
    } catch (err) {
      console.error('job file ' + name + ': ' + err);
    }
  });
  return made;
}

// runs a function about a minute from now, so Jobo's sync isn't kept waiting
function soon_(handler) {
  try {
    removeTrigger_(handler);
    ScriptApp.newTrigger(handler).timeBased().after(60 * 1000).create();
  } catch (err) {
    console.error('trigger ' + handler + ': ' + err);
  }
}

// a closed job's folder lives in Jobs > Closed; a job that isn't closed has its folder back in Jobs
function syncClosedFolders_() {
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return 0;
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  var parent = null, closedDir = null, moved = 0;
  data.forEach(function (r) {
    var id = idFromUrl_(String(r[J.folder - 1]));
    if (!id) return;
    if (!parent) { parent = jobsFolder_(); closedDir = child_(parent, CLOSED_FOLDER); }
    try {
      var folder = DriveApp.getFolderById(id);
      var inClosed = false, inJobs = false;
      var ps = folder.getParents();
      while (ps.hasNext()) {
        var pid = ps.next().getId();
        if (pid === closedDir.getId()) inClosed = true;
        if (pid === parent.getId()) inJobs = true;
      }
      if (isClosed_(r[J.status - 1]) && inJobs) { folder.moveTo(closedDir); moved++; }
      if (!isClosed_(r[J.status - 1]) && inClosed) { folder.moveTo(parent); moved++; }
    } catch (err) {
      // a folder the script can't reach stays where it is
    }
  });
  return moved;
}

// ---------- billing: who has paid ----------

// invoices per job (Documents tab) and which ones a payment receipt covers (receipt's Related to)
function billing_() {
  var out = {};
  var paid = {};
  var rows = documentRows_();
  rows.forEach(function (d) {
    if (d.type !== 'receipt') return;
    String(d.related || '').split(/[,\s]+/).forEach(function (n) { if (n) paid[n.toUpperCase()] = d.number; });
  });
  rows.forEach(function (d) {
    if (d.type !== 'invoice' || !d.number || /void|cancel/i.test(d.notes)) return;
    var key = d.job.toLowerCase();
    var b = out[key] = out[key] || { invoiced: 0, unpaid: 0, unpaidNumbers: [], invoices: [] };
    b.invoiced += d.amount;
    var isPaid = !!paid[d.number.toUpperCase()];
    b.invoices.push({ number: d.number, amount: d.amount, date: d.date, link: d.link, job: d.job, client: d.client, notes: d.notes, paid: isPaid, receipt: paid[d.number.toUpperCase()] || '' });
    if (!isPaid) { b.unpaid += d.amount; b.unpaidNumbers.push(d.number); }
  });
  return out;
}

// unpaid invoices older than "Overdue after (days)" (14), oldest first, for Jobo's Office > Overdue
function overdueInvoices_() {
  try {
    var after = Number(getSetting_('Overdue after (days)')) || 14;
    var bills = billing_();
    var now = new Date();
    var out = [];
    Object.keys(bills).forEach(function (k) {
      bills[k].invoices.forEach(function (inv) {
        var d = asDate_(inv.date);
        // a deposit asked on a quote has no invoice to remind about
        if (inv.paid || !d || quoteOfDeposit_(inv.number)) return;
        var days = Math.floor((now - d) / 86400000);
        if (days < after) return;
        out.push({ number: inv.number, job: inv.job, client: inv.client, amount: inv.amount, days: days });
      });
    });
    out.sort(function (a, b) { return b.days - a.days; });
    return out.slice(0, 20);
  } catch (err) {
    return [];
  }
}

// ---------- numbering and filing ----------

function nextNumber_(prefixKey, nextKey, defPrefix, defNext) {
  var settings = settingsMap_();
  var prefix = String(settings[prefixKey] || defPrefix);
  var next = Number(settings[nextKey]) || defNext;
  return { number: prefix + next, commit: function () { setSetting_(nextKey, next + 1); } };
}

function documentsTab_() {
  var docs = ss_().getSheetByName(TAB.documents) || ss_().insertSheet(TAB.documents);
  if (docs.getLastRow() === 0) docs.appendRow(['Number', 'Type', 'Date', 'Job', 'Client', 'Amount', 'Related to', 'File link', 'Notes']);
  return docs;
}

function jobRow_(name) {
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return null;
  var want = currentName_(name).toLowerCase();
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][J.job - 1]).trim().toLowerCase() === want) return { jobs: jobs, row: i + 2, r: data[i], name: String(data[i][J.job - 1]).trim() };
  }
  return null;
}

function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function money_(n) {
  return '$' + (Math.round(Number(n) * 100) / 100).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

// ---------- how to pay: Zelle at the invoice total, Venmo grossed up for its fee ----------

function venmoFee_(settings) {
  var num = function (v, d) { return v === '' || v === undefined || v === null || isNaN(Number(v)) ? d : Number(v); };
  var pct = num(settings['Venmo fee %'], 1.9), fixed = num(settings['Venmo fee fixed'], 0.10);
  return { pct: pct, fixed: fixed, label: pct + '% + ' + money_(fixed) };
}

// the Venmo price that leaves the invoice total after Venmo takes pct% + fixed (rounded up to the cent)
function venmoTotal_(total, settings) {
  var v = venmoFee_(settings);
  return Math.ceil(((Number(total) + v.fixed) / (1 - v.pct / 100)) * 100 - 1e-6) / 100;
}

function payInstructions_(settings, total) {
  var lines = [];
  var zelle = String(settings['Zelle'] || '').trim(), venmo = String(settings['Venmo'] || '').trim();
  if (zelle) lines.push('Zelle to ' + zelle + (total > 0 ? ': ' + money_(total) : ''));
  if (venmo) lines.push('Venmo to ' + venmo + (total > 0 ? ': ' + money_(venmoTotal_(total, settings)) + ' (includes Venmo\'s ' + venmoFee_(settings).label + ' fee)' : ''));
  var extra = String(settings['Payment instructions'] || '').trim();
  if (extra) lines.push(extra);
  return lines.join('\n');
}

// ---------- pay page: a private link per invoice or quote deposit ----------
//
// web/pay in this repo. The link is the invoice number plus a code only this script can make (after the #, so it
// never reaches the web host's logs). Nothing is stored per invoice: the page asks the sheet each time, so it
// always shows today's Zelle, Venmo and paid status. A quote's deposit uses its number with -D, like its record.

function paySecret_() {
  var props = PropertiesService.getScriptProperties(), secret = props.getProperty('paySecret');
  if (!secret) {
    // changing this breaks every pay link already sent
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('paySecret', secret);
  }
  return secret;
}

// about 130 bits. letters and digits only: mail apps cut a - or _ off the end of a link
function payCode_(number) {
  var bytes = Utilities.computeHmacSha256Signature(String(number).toUpperCase(), paySecret_());
  return Utilities.base64Encode(bytes).replace(/[^A-Za-z0-9]/g, '').slice(0, 22);
}

// '' when Settings "Pay page" is blank: documents and emails then only list the Zelle and Venmo details
function payUrl_(number) {
  var base = String(getSetting_('Pay page') || '').trim();
  return base && number ? base + '#' + String(number).toUpperCase() + '-' + payCode_(number) : '';
}

// just the handle or address: Settings may say more, like "@luckycatalog (Lucky Catalog 8)"
function venmoHandle_(v) {
  var m = /@([\w-]+)/.exec(v) || /([\w-]+)/.exec(v);
  return m ? m[1] : '';
}

// Zelle has no link worth using: its own goes through a web page and a bank search first (Brent, Dec 28 2026),
// so the pay page only copies these
function zelleAddress_(v) {
  var m = /[^\s()<>,;]+@[^\s()<>,;]+\.[a-z]{2,}/i.exec(v) || /\+?1?[\s.(-]*\d{3}[\s.)-]*\d{3}[\s.-]*\d{4}/.exec(v);
  return m ? m[0].trim() : String(v).trim();
}

// Pay links tab: the deposit link for each coming quote number, made ahead of time. Quoto makes its own quotes and
// can't run this script, so it looks its number up here. Nothing to claim: a link works once its quote is on Documents
var PAY_LINKS_AHEAD = 20;

function ensurePayLinks_() {
  if (!getSetting_('Pay page')) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var settings = settingsMap_(), prefix = String(settings['Quote prefix'] || 'LC8-Q');
    var next = Number(settings['Next quote number']) || 1001;
    var sheet = tab_('Pay links', ['Quote', 'Deposit pay link (quotes of $1,000 or less)']);
    var have = {};
    if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim().toUpperCase()] = true; });
    var rows = [];
    for (var n = Math.max(1001, next - 5); n < next + PAY_LINKS_AHEAD; n++) {
      if (!have[(prefix + n).toUpperCase()]) rows.push([prefix + n, payUrl_(prefix + n + '-D')]);
    }
    if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 2).setValues(rows);
  } finally {
    lock.releaseLock();
  }
}

// Venmo opens with who, how much and what for filled in
function venmoLink_(handle, amount, note) {
  return 'https://venmo.com/' + encodeURIComponent(venmoHandle_(handle)) + '?txn=pay&amount=' + Number(amount).toFixed(2) + '&note=' + encodeURIComponent(note);
}

// what a number is for and what's owed on it: { label, job, amount, paid }, or null when there's nothing to pay.
// unsigned: true = a quote over the approval limit that isn't signed yet, so it can't be paid
function payable_(number) {
  number = String(number || '').toUpperCase();
  // the $1 sample from testClientDraft, to try the page on a phone
  if (number === 'LC8-SAMPLE') return { label: 'Invoice LC8-SAMPLE', job: 'Sample job', amount: 1, paid: false };
  var bills = billing_(), inv = null, quote = quoteOfDeposit_(number);
  Object.keys(bills).forEach(function (k) {
    bills[k].invoices.forEach(function (x) { if (x.number.toUpperCase() === number) inv = x; });
  });
  if (inv) return inv.amount > 0 ? { label: quote ? 'Deposit for quote ' + quote : 'Invoice ' + inv.number, job: inv.job, amount: inv.amount, paid: inv.paid } : null;
  // a deposit asked on a quote that isn't a job yet
  var d = quote && documentRows_().filter(function (x) { return x.type === 'quote' && x.number.toUpperCase() === quote; })[0];
  var m = d && !/declin|lost|dead|cancel/i.test(d.notes) && /(\d+)% deposit \$([\d,]+(?:\.\d+)?)/.exec(d.notes);
  var amount = m ? Number(m[2].replace(/,/g, '')) || 0 : 0;
  // signed online with a deposit that isn't in the quote's Notes: what they signed counts
  var over = d && d.amount > approvalOver_();
  var approval = d && (over || !m) && !/declin|lost|dead|cancel/i.test(d.notes) ? approvalOfQuote_(quote) : null;
  var signed = !!(approval && approval.record);
  if (signed && !m) amount = approval.deposit;
  if (over && !signed && amount > 0) return { unsigned: true };
  return amount > 0 ? { label: (m && m[1] === '100' ? 'Payment for quote ' : 'Deposit for quote ') + quote, job: d.job || quoteTitle_(d.notes), amount: amount, paid: false } : null;
}

function payGet_(b) {
  try {
    var m = /^([A-Z0-9-]{3,30})-([A-Za-z0-9]{22})$/.exec(String(b.key || ''));
    if (!m || payCode_(m[1]) !== m[2]) return { ok: true, state: 'unknown' };
    var p = payable_(m[1]);
    if (!p) return { ok: true, state: 'closed' };
    if (p.unsigned) return { ok: true, state: 'unsigned' };
    var out = { ok: true, state: p.paid ? 'paid' : 'due', label: p.label, job: p.job, amount: p.amount };
    if (p.paid) return out;
    var settings = settingsMap_();
    var zelle = String(settings['Zelle'] || '').trim(), venmo = String(settings['Venmo'] || '').trim();
    if (zelle) out.zelle = { to: zelleAddress_(zelle), name: LC8_BIZ.owner, amount: p.amount };
    if (venmo) {
      var total = venmoTotal_(p.amount, settings);
      out.venmo = { to: '@' + venmoHandle_(venmo), amount: total, fee: venmoFee_(settings).label, url: venmoLink_(venmo, total, p.label) };
    }
    out.extra = String(settings['Payment instructions'] || '').trim();
    return out;
  } catch (err) {
    console.error('payGet: ' + (err && err.stack || err));
    return { ok: false, error: 'Something went wrong. Please email ' + LC8_BIZ.email + '.' };
  }
}

// over the approval limit, how to pay waits until they've signed: this line stands in for it on the quote and its email
function payLater_(number, full) {
  var url = '';
  try { url = payUrl_(number + '-D'); } catch (err) { console.error('pay link: ' + err); }
  return 'Once you approve, you\'ll get ' + (url ? 'a button to pay' + (full ? '' : ' the deposit') : 'the payment details') + '.';
}

// how to pay, for client emails: { text, html } like detailsNote_, with a button when there's a pay page. null = nothing to say
function payNote_(number, amount) {
  var plain = payInstructions_(settingsMap_(), amount), url = '';
  try { if (amount > 0) url = payUrl_(number); } catch (err) { console.error('pay link: ' + err); }
  if (!plain) return null;
  if (!url) return { text: 'How to pay:\n' + plain + '\n\n', html: '' };
  var line = 'Venmo opens filled in. For Zelle, tap to copy my details and paste them in your bank\'s app.';
  return {
    text: 'Pay here: ' + url + '\n' + line + '\n\nOr pay by hand:\n' + plain + '\n\n',
    html: '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;margin:4px 0 20px"><tr><td style="border:2px solid #111;padding:16px 18px;color:#111">' +
      '<a href="' + escape_(url) + '" style="display:inline-block;background:#111;color:#fff;font-size:17px;font-weight:bold;text-decoration:none;padding:14px 26px">Pay ' + escape_(money_(amount)) + '</a>' +
      '<div style="margin-top:12px">' + escape_(line) + '</div>' +
      '<div style="margin-top:12px;font-size:13px;color:#555">Or pay by hand:<br>' + escape_(plain).replace(/\n/g, '<br>') + '</div></td></tr></table>'
  };
}

// the QR code for a PDF, or null
function payQr_(number, amount, title) {
  try {
    var url = amount > 0 ? payUrl_(number) : '';
    return url ? { modules: qrModules_(url), title: title || 'PAY THIS INVOICE', link: url,
      text: 'Scan the code, or click the link, to pay ' + money_(amount) + ' by Venmo or Zelle.' } : null;
  } catch (err) {
    console.log('no pay QR on ' + number + ': ' + err);
    return null;
  }
}

// add Settings rows that newer versions use, without touching what's there
function ensureSettings_() {
  var have = settingsMap_();
  SETTINGS_DEFAULTS.forEach(function (d) { if (!(d[0] in have)) setSetting_(d[0], d[1]); });
}

// ---------- mark paid: branded client payment receipt ----------

// one receipt per unpaid invoice of the job. returns { made: ['LC8-R1001'], problems: [], already: '' }
function markPaid_(name, method) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var out = { made: [], problems: [], already: '' };
    var j = jobRow_(name);
    if (!j) { out.problems.push('no job called ' + name); return out; }
    var b = billing_()[j.name.toLowerCase()];
    if (!b || !b.invoices.length) { out.problems.push('not invoiced yet'); return out; }
    var unpaid = b.invoices.filter(function (inv) { return !inv.paid; });
    if (!unpaid.length) { out.already = b.invoices[b.invoices.length - 1].receipt; return out; }
    var assets = brandAssets_();
    var client = String(j.r[J.client - 1] || '').trim() || unpaid[0].client;
    var date = today_();
    var made = [];
    var settings = settingsMap_();
    // deposits: the receipt says it's a deposit only, with the project total and what's left to pay
    var projectTotal = (Number(j.r[J.price - 1]) || 0) + b.invoices.filter(function (inv) { return isChangeOrder_(inv.notes); }).reduce(function (a, inv) { return a + inv.amount; }, 0);
    var depositsPaid = b.invoices.filter(function (inv) { return inv.paid && isDeposit_(inv.notes); }).reduce(function (a, inv) { return a + inv.amount; }, 0);
    unpaid.forEach(function (inv) {
      var n = nextNumber_('Receipt prefix', 'Next receipt number', 'LC8-R', 1001);
      var depositNote = '';
      if (isDeposit_(inv.notes)) {
        depositsPaid += inv.amount;
        depositNote = projectTotal > 0
          ? 'Deposit only. Project total ' + money_(projectTotal) + '; paid so far ' + money_(depositsPaid) + '; balance due ' + money_(Math.max(0, Math.round((projectTotal - depositsPaid) * 100) / 100)) + ', on the final invoice.'
          : 'Deposit only. The balance is due on the final invoice.';
      }
      var what = isDeposit_(inv.notes) ? 'Deposit payment' : isChangeOrder_(inv.notes) ? 'Change order payment' : 'Payment';
      var fromQuote = quoteOfDeposit_(inv.number);
      var items = [{ description: what + (fromQuote ? ' for quote ' + fromQuote : ' for invoice ' + inv.number) + ': ' + j.name, amount: inv.amount }];
      // Venmo payers cover Venmo's business fee, Zelle and the rest pay the invoice total
      if (/venmo/i.test(method || '') && inv.amount > 0) {
        var v = venmoFee_(settings);
        items.push({ description: 'Venmo fee (' + v.label + ')', amount: Math.round((venmoTotal_(inv.amount, settings) - inv.amount) * 100) / 100 });
      }
      var paidTotal = Math.round(items.reduce(function (a, it) { return a + it.amount; }, 0) * 100) / 100;
      var spec = {
        type: 'receipt', number: n.number, date: date, job: j.name,
        client: clientBlock_(client, j.r[J.email - 1], j.r[J.address - 1]),
        items: items,
        paid_date: date, payment_method: method, invoice_ref: fromQuote || inv.number, ref_label: fromQuote ? 'For quote' : '', paid_label: isDeposit_(inv.notes) ? 'Deposit paid' : '', notes: depositNote
      };
      var fileName = date + ' ' + j.name + ' - Receipt ' + n.number + '.pdf';
      var blob = pdfBlob_(lc8DocPdf_(assets.jsPDF, assets, spec), fileName);
      var folder = jobFolderFor_(j.jobs, j.row, j.name);
      var file = folder.createFile(blob);
      n.commit();
      documentsTab_().appendRow([n.number, 'Receipt', date, j.name, client, paidTotal, inv.number, file.getUrl(), 'Paid' + (method ? ' by ' + method : '') + '. Made from Jobo']);
      j.jobs.getRange(j.row, J.paid).setFormula('=HYPERLINK("' + file.getUrl() + '","' + n.number + ' ' + date + '")');
      SpreadsheetApp.flush();
      made.push({ number: n.number, invoice: inv.number, amount: paidTotal, depositNote: depositNote, total: money_(paidTotal), url: file.getUrl(), folder: folder.getName(), blob: blob });
    });
    made.forEach(function (m) {
      docDraft_({ kind: 'Receipt', number: m.number, invoice: m.invoice, title: j.name, line: 'receipt for ' + (quoteOfDeposit_(m.invoice) ? 'deposit on quote ' + quoteOfDeposit_(m.invoice) : m.invoice) + (method ? ', paid by ' + method : ''),
        client: client, to: String(j.r[J.email - 1] || '').trim(), amount: m.amount, blob: m.blob, url: m.url, folder: m.folder, depositNote: m.depositNote });
    });
    out.made = made.map(function (m) { return m.number; });
    return out;
  } finally {
    lock.releaseLock();
  }
}

// ---------- quotes from Jobo ----------

// a quote's working title is kept in Notes until it becomes a job
function quoteTitle_(notes) {
  var t = String(notes || '').split('|')[0].trim();
  return t.length && t.length <= 40 && !/made from|declin|lost/i.test(t) ? t : '';
}

// the branded quote. q: { number, date, client, title, price, pct, deposit, scope, approve }; approve = the client's private approval link
function quotePdf_(q, fileName) {
  var assets = brandAssets_();
  var spec = { type: 'quote', number: q.number, date: q.date, job: q.title, client: clientBlock_(q.client), items: [{ description: q.title, amount: q.price }] };
  if (q.scope) spec.scope_notes = q.scope;
  // over the approval limit nobody pays before signing: how to pay comes with the signed copy instead
  var later = q.approve || q.price > approvalOver_();
  if (q.deposit > 0) {
    spec.deposit_note = q.pct === 100
      ? 'Payment in full required: ' + money_(q.deposit) + '.'
      : q.pct + '% deposit required: ' + money_(q.deposit) + '. The deposit comes off the final invoice.';
    if (later) spec.deposit_note += ' ' + payLater_(q.number, q.pct === 100);
    else spec.payment_instructions = payInstructions_(settingsMap_(), q.deposit);
  }
  spec.qr = [];
  if (q.deposit > 0 && !later) spec.qr.push(payQr_(q.number + '-D', q.deposit, q.pct === 100 ? 'PAY IN FULL' : 'PAY THE DEPOSIT'));
  // QR code to the approval page, or on smaller quotes to the client details page, so a printed quote works too
  var page = q.approve || (clientHasDetails_(q.client) ? '' : clientPageUrl_(q.number));
  if (page) {
    try {
      spec.qr.push({ modules: qrModules_(page), title: q.approve ? 'APPROVE THIS QUOTE' : 'YOUR DETAILS', link: page,
        text: q.approve ? 'Scan the code, or click the link, to approve the scope and price. This link is private to you.' : 'Scan the code, or click the link, to send your contact and billing details.' });
    } catch (err) { console.log('no QR on quote: ' + err); }
  }
  return pdfBlob_(lc8DocPdf_(assets.jsPDF, assets, spec), fileName);
}

// { client, title, price } -> branded quote in Lucky Catalog 8 > Quotes, logged with Job blank (not a job yet)
function makeQuote_(q) {
  var out = { made: [], problems: [] };
  var client = String(q.client || '').trim(), title = String(q.title || '').trim(), price = Number(q.price) || 0;
  if (!client) out.problems.push('no client name');
  if (!title) out.problems.push('no description');
  if (!(price > 0)) out.problems.push('no price');
  if (out.problems.length) return out;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var n = nextNumber_('Quote prefix', 'Next quote number', 'LC8-Q', 1001);
    var date = today_();
    // optional deposit on the quote: the amount and how to pay it, so the client can pay it without another email
    var pct = Number(q.deposit) || 0, deposit = pct > 0 && pct <= 100 ? Math.round(price * pct) / 100 : 0;
    var fileName = date + ' ' + client + ' - Quote ' + n.number + '.pdf';
    var blob = quotePdf_({ number: n.number, date: date, client: client, title: title, price: price, pct: pct, deposit: deposit }, fileName);
    var biz = String(getSetting_('Business name') || 'Lucky Catalog 8');
    var file = child_(child_(DriveApp.getRootFolder(), biz), 'Quotes').createFile(blob);
    n.commit();
    documentsTab_().appendRow([n.number, 'Quote', date, '', client, price, '', file.getUrl(), title + (deposit ? ' | ' + pct + '% deposit ' + money_(deposit) : '')]);
    SpreadsheetApp.flush();
    var to = clientEmail_(client) || (clientFor_(client) || {}).email || '';
    out.made = [n.number];
    // over the limit the client approves it on a page, which needs your scope first: the client draft waits for that
    if (price > approvalOver_()) {
      startApproval_({ number: n.number, title: title, client: client, to: to, price: price, deposit: deposit, url: file.getUrl() });
      return out;
    }
    docDraft_({ kind: 'Quote', number: n.number, title: title, client: client, to: to, amount: price, deposit: deposit, depositPct: pct, blob: blob, url: file.getUrl(), folder: 'Quotes',
      note: 'When it turns into a job, pick it under + New job on Jobo and the PDF moves into the job\'s folder.' });
    return out;
  } finally {
    lock.releaseLock();
  }
}

// ---------- quote approval page (quotes over Settings "Approval page over ($)") ----------
//
// The client opens a private link (web/approve in this repo; the key is after the #, so it never reaches the
// web host's logs), reads the scope, price and drawing, and signs by typing their name. One row per link on the
// Approvals tab. Jobo quotes add their own row and wait for your scope; Quoto fills in a spare row, whose link is
// already made. The page sends back a fingerprint of exactly what it showed, and an approval only counts if that is
// still what the row and its files say. Once signed, what was agreed is frozen in the row and nothing changes it.

var A = { link: 1, status: 2, quote: 3, client: 4, email: 5, job: 6, price: 7, deposit: 8, scope: 9, pdf: 10, drawing: 11, signedBy: 12, signedAt: 13, copy: 14, sent: 15, print: 16, record: 17, own: 18 };
var APPROVAL_HEADERS = ['Link', 'Status', 'Quote', 'Client', 'Client email', 'Job', 'Price', 'Deposit', 'Scope', 'Quote PDF', 'Drawing', 'Signed by', 'Signed at', 'Signed copy', 'Emailed', 'Fingerprint', 'Record (don\'t edit)', 'Scope link (private)'];
var SIGNED = 'Signed approval';
var SPARE = 'Spare', NEEDS_SCOPE = 'Needs scope', READY = 'Ready', APPROVED = 'Approved', REPLACED = 'Replaced';
var SPARE_LINKS = 5;
var APPROVAL_CHECK = 'Scope and quote approved';

function approvalsTab_() {
  var sheet = tab_('Approvals', APPROVAL_HEADERS);
  return sheet;
}

// about 130 random bits, short enough to print. letters and digits only: mail apps cut a - or _ off the end of a link
function approvalKey_() {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  return Utilities.base64Encode(bytes).replace(/[^A-Za-z0-9]/g, '').slice(0, 22);
}

function approvalUrl_(key, own) {
  var base = String(getSetting_('Approval page') || '').trim();
  return base ? base + '#' + (own ? 'own.' : '') + key : '';
}

function approvalKeyOf_(link) {
  var m = /#(?:own\.)?([\w-]{22})$/.exec(String(link || '').trim());
  return m ? m[1] : '';
}

// the price a quote has to be over to need approval; 0 or blank in Settings turns the page off for Jobo quotes
function approvalOver_() {
  var v = getSetting_('Approval page over ($)');
  return v === '' || !(Number(v) > 0) || !getSetting_('Approval page') ? Infinity : Number(v);
}

function approvalRows_() {
  var sheet = ss_().getSheetByName('Approvals');
  if (!sheet || sheet.getLastRow() < 2) return [];
  var num = function (v) { return Math.round((Number(String(v == null ? '' : v).replace(/[^0-9.\-]/g, '')) || 0) * 100) / 100; };
  var text = function (v) { return String(v == null ? '' : v).trim(); };
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, APPROVAL_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, sheet: sheet, link: text(r[A.link - 1]), status: text(r[A.status - 1]), quote: text(r[A.quote - 1]).toUpperCase(), client: text(r[A.client - 1]),
      email: text(r[A.email - 1]).toLowerCase(), job: text(r[A.job - 1]), price: num(r[A.price - 1]), deposit: num(r[A.deposit - 1]), scope: text(r[A.scope - 1]).replace(/\r\n?/g, '\n'),
      pdf: text(r[A.pdf - 1]), drawing: text(r[A.drawing - 1]), signedBy: text(r[A.signedBy - 1]), copy: text(r[A.copy - 1]), sent: text(r[A.sent - 1]),
      print: text(r[A.print - 1]), record: text(r[A.record - 1]), own: text(r[A.own - 1]) };
  });
}

function approvalSet_(a, col, value) {
  a.sheet.getRange(a.row, col).setValue(value);
}

function approvalByKey_(key, own) {
  key = String(key || '');
  if (!/^[\w-]{22}$/.test(key)) return null;
  return approvalRows_().filter(function (a) { return approvalKeyOf_(own ? a.own : a.link) === key; })[0] || null;
}

// the newest live approval row of a quote
function approvalOfQuote_(number) {
  number = String(number || '').toUpperCase();
  return approvalRows_().filter(function (a) { return a.quote === number && a.status !== REPLACED; }).pop() || null;
}

// always a few links ready for Quoto to use
function ensureSpareLinks_() {
  if (!getSetting_('Approval page')) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = approvalsTab_();
    var spare = approvalRows_().filter(function (a) { return a.link && !a.quote && a.status === SPARE; }).length;
    for (; spare < SPARE_LINKS; spare++) sheet.appendRow([approvalUrl_(approvalKey_()), SPARE]);
  } finally {
    lock.releaseLock();
  }
}

function sha_(bytes) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

var APPROVAL_TYPES = { 'application/pdf': '.pdf', 'image/png': '.png', 'image/jpeg': '.jpg' };

// a file the approval covers: { type, sha, blob }. the fingerprint is remembered until the file changes, so the page opens faster
function approvalFileInfo_(link, withBlob) {
  var file = DriveApp.getFileById(idFromUrl_(link));
  var type = file.getMimeType();
  if (!APPROVAL_TYPES[type]) throw new Error('"' + file.getName() + '" is not a PDF, PNG or JPG');
  if (file.isTrashed()) throw new Error('"' + file.getName() + '" is in the trash');
  if (file.getSize() > 15e6) throw new Error('"' + file.getName() + '" is over 15 MB');
  var cache = CacheService.getScriptCache(), key = 'sha:' + file.getId() + ':' + file.getLastUpdated().getTime();
  var sha = withBlob ? '' : cache.get(key);
  var blob = null;
  if (!sha) {
    blob = file.getBlob();
    sha = sha_(blob.getBytes());
    cache.put(key, sha, 21600);
  }
  return { type: type, sha: sha, blob: blob };
}

// what the client agrees to, word for word. it is part of the fingerprint and is kept with the signature
function approvalTerms_(a) {
  var what = a.drawing ? 'the scope, drawing and price' : 'the scope and price';
  var start = !(a.deposit > 0) ? 'Work starts once this approval is in.'
    : 'Work starts once this approval and the ' + money_(a.deposit) + (a.deposit >= a.price ? ' payment' : ' deposit') + ' are in.';
  return 'I approve quote ' + a.quote + ': ' + what + ' of ' + money_(a.price) + ', exactly as shown here. I can approve this for ' + a.client + '. ' + start +
    ' Any change to the work or price needs approval from both of us in writing. I agree to sign electronically, and typing my name is my signature.';
}

// why a row can't be approved yet, in words for you; '' = it can
function approvalProblem_(a, doc) {
  if (!a.quote) return 'no quote number';
  if (!a.client) return 'no client';
  if (!a.job) return 'no job name';
  if (!(a.price > 0)) return 'no price';
  if (a.deposit < 0 || a.deposit > a.price) return 'the deposit is more than the price';
  if (!a.scope) return 'no scope';
  if (a.scope.length > 3000) return 'the scope is too long (over 3,000 characters)';
  if (!a.pdf) return 'no quote PDF';
  if (doc && doc.amount && Math.abs(doc.amount - a.price) > 0.005) return 'the price here (' + money_(a.price) + ') is not the one on Documents (' + money_(doc.amount) + ')';
  return '';
}

function approvalDoc_(a) {
  return documentRows_().filter(function (d) { return d.type === 'quote' && d.number.toUpperCase() === a.quote; })[0] || null;
}

// everything on the page, plus its fingerprint. throws if the row isn't ready
function approvalContent_(a) {
  var doc = approvalDoc_(a);
  var problem = approvalProblem_(a, doc);
  if (problem) throw new Error(problem);
  var date = doc && asDate_(doc.date);
  var c = { quote: a.quote, client: a.client, job: a.job, price: a.price, deposit: a.deposit, scope: a.scope,
    date: date ? Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '', check: APPROVAL_CHECK, terms: approvalTerms_(a),
    pdf: approvalFileInfo_(a.pdf).sha, drawing: a.drawing ? approvalFileInfo_(a.drawing).sha : '' };
  return { content: c, print: approvalPrint_(c) };
}

function approvalPrint_(content) {
  return sha_(Utilities.newBlob(JSON.stringify(content)).getBytes());
}

// a declined quote or a row you or Quoto marked Replaced can't be approved
function approvalDead_(a) {
  if (a.status === REPLACED) return true;
  var doc = approvalDoc_(a);
  return !!doc && /declin|lost|dead|cancel/i.test(doc.notes);
}

function maskEmail_(e) {
  return e ? e.replace(/^(.)[^@]*/, '$1\u2022\u2022\u2022') : '';
}

function approvalEmail_(a) {
  var e = a.email || clientEmail_(a.client) || (clientFor_(a.client) || {}).email || '';
  e = String(e).trim().toLowerCase();
  return isEmail_(e) ? e : '';
}

function isEmail_(e) {
  return e.length <= 120 && /^[^\s@<>,;"']+@[^\s@<>,;"']+\.[a-z]{2,}$/i.test(e);
}

// the page's requests. no sync key: each one needs a link's own key, and can only touch that row
function approvalRequest_(b) {
  var action = String(b.action), oops = { ok: false, error: 'Something went wrong. Please email ' + LC8_BIZ.email + '.' };
  try {
    if (action === 'approvalScope') return approvalScope_(b);
    var a = approvalByKey_(b.key);
    if (!a || !a.quote) return { ok: true, state: 'unknown' };
    if (action === 'approvalGet') return approvalGet_(a);
    if (action === 'approvalFile') return approvalSend_(a, String(b.which));
    if (action === 'approve') return approve_(b);
    if (action === 'approvalFinish') { finishApprovals(); return approvalGet_(approvalByKey_(b.key)); }
  } catch (err) {
    console.error(action + ': ' + (err && err.stack || err));
  }
  return oops;
}

function approvalSignedView_(a) {
  var r = JSON.parse(a.record);
  return { ok: true, state: 'approved', quote: r.content, name: r.name, when: r.when, copy: !!a.copy, email: maskEmail_(r.email),
    details: clientHasDetails_(r.content.client) ? '' : clientPageUrl_(r.content.quote),
    pay: r.content.deposit > 0 ? payUrl_(r.content.quote + '-D') : '' };
}

function approvalGet_(a) {
  if (a.record) return approvalSignedView_(a);
  if (approvalDead_(a)) return { ok: true, state: 'replaced', quote: { quote: a.quote } };
  var c;
  try {
    c = approvalContent_(a);
  } catch (err) {
    console.log('approval ' + a.quote + ' not ready: ' + err);
    return { ok: true, state: 'notready', quote: { quote: a.quote } };
  }
  return { ok: true, state: 'ready', quote: c.content, print: c.print, email: maskEmail_(approvalEmail_(a)) };
}

function approvalSend_(a, which) {
  var link = which === 'copy' ? a.copy : which === 'pdf' ? a.pdf : which === 'drawing' ? a.drawing : '';
  if (!link || (which !== 'copy' && !a.record && approvalDead_(a))) return { ok: false, error: 'not here' };
  var f = approvalFileInfo_(link, true);
  return { ok: true, type: f.type, sha: f.sha, data: Utilities.base64Encode(f.blob.getBytes()) };
}

// the client pressed Approve. saves the signature first; the PDF, filing and emails follow in finishApprovals
function approve_(b) {
  var name = String(b.name == null ? '' : b.name).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim();
  if (b.check !== true) return { ok: false, error: 'Please tick "' + APPROVAL_CHECK + '" first.' };
  if (name.length > 80 || !/\S\s+\S/.test(name)) return { ok: false, error: 'Please type your first and last name.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var a = approvalByKey_(b.key);
    if (a.record) return approvalSignedView_(a);
    if (approvalDead_(a)) return approvalGet_(a);
    var now;
    try { now = approvalContent_(a); } catch (err) { return approvalGet_(a); }
    if (String(b.print) !== now.print) { var fresh = approvalGet_(a); fresh.changed = true; return fresh; }
    var email = approvalEmail_(a);
    if (!email) {
      email = String(b.email || '').trim().toLowerCase();
      if (!isEmail_(email)) return { ok: false, error: 'Please add your email so we can send your signed copy.' };
    }
    var at = new Date();
    var record = { content: now.content, print: now.print, name: name, email: email, at: at.toISOString(),
      when: Utilities.formatDate(at, Session.getScriptTimeZone(), 'MMMM d, yyyy \'at\' h:mm:ss a z') };
    // one write, so a signature is saved whole or not at all
    a.sheet.getRange(a.row, A.signedBy, 1, 6).setValues([[/^[=+\-@]/.test(name) ? '\'' + name : name, record.when, '', '', now.print, JSON.stringify(record)]]);
    approvalSet_(a, A.status, APPROVED);
    SpreadsheetApp.flush();
    soon_('finishApprovals');  // in case they close the page before it asks
    return approvalSignedView_(approvalByKey_(b.key));
  } finally {
    lock.releaseLock();
  }
}

// signed rows without their PDF or emails yet: from the page, a minute later, and hourly
function finishApprovals() {
  var todo = function (a) { return a.record && (!a.copy || !/client/.test(a.sent) || !/you/.test(a.sent)); };
  if (!approvalRows_().some(todo)) { removeTrigger_('finishApprovals'); return; }
  var lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    approvalRows_().filter(todo).forEach(function (a) {
      try { finishApproval_(a); } catch (err) { console.error('approval ' + a.quote + ': ' + (err && err.stack || err)); }
    });
  } finally {
    lock.releaseLock();
  }
}

function finishApproval_(a) {
  var r = JSON.parse(a.record), c = r.content;
  var tz = Session.getScriptTimeZone(), at = new Date(r.at);
  var kept = [];  // the exact quote and drawing that were approved
  [['Quote', a.pdf, c.pdf], ['Drawing', a.drawing, c.drawing]].forEach(function (f) {
    if (!f[2]) return;
    try {
      var info = approvalFileInfo_(f[1], true);
      kept.push({ label: f[0], blob: info.blob, ext: APPROVAL_TYPES[info.type], same: info.sha === f[2] });
    } catch (err) { console.error('approval ' + c.quote + ' ' + f[0] + ': ' + err); }
  });
  var changed = [['Quote', c.pdf], ['Drawing', c.drawing]].filter(function (f) { return f[1] && !kept.some(function (k) { return k.label === f[0] && k.same; }); }).map(function (f) { return f[0].toLowerCase(); });
  kept = kept.filter(function (k) { return k.same; });

  if (!a.copy) {
    var linked = ss_().getSheetByName(TAB.jobs), job = null;
    if (linked && linked.getLastRow() > 1) linked.getRange(2, 1, linked.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (x) {
      if (!job && String(x[J.quote - 1] || '').toUpperCase().split(/[,\s]+/).indexOf(c.quote) >= 0) job = jobRow_(String(x[J.job - 1]));
    });
    var biz = child_(DriveApp.getRootFolder(), String(getSetting_('Business name') || 'Lucky Catalog 8'));
    var folder = job ? jobFolderFor_(job.jobs, job.row, job.name) : child_(biz, 'Quotes');
    var taken = {}, number, n = 1;
    documentRows_().forEach(function (d) { taken[d.number.toUpperCase()] = true; });
    do { number = c.quote + '-OK' + (n > 1 ? n : ''); n++; } while (taken[number]);
    var day = Utilities.formatDate(at, tz, 'yyyy-MM-dd');
    var label = (job ? job.name : c.job).replace(/[\/\\]/g, '-');
    var assets = brandAssets_();
    var blob = pdfBlob_(lc8ApprovalPdf_(assets.jsPDF, assets, { number: number, date: day, content: c, name: r.name, when: r.when, print: r.print }), day + ' ' + label + ' - ' + SIGNED + '.pdf');
    var file = folder.createFile(blob);
    // untouched copies of all of it, in one place that never moves
    var made = [file];
    try {
      var safe = child_(child_(biz, 'Approvals'), number + ' ' + c.job.replace(/[\/\\]/g, '-') + ' ' + day);
      [{ label: SIGNED, blob: blob, ext: '.pdf' }].concat(kept).forEach(function (k) { made.push(safe.createFile(k.blob.copyBlob().setName(number + ' ' + k.label + k.ext))); });
      documentsTab_().appendRow([number, SIGNED, day, job ? job.name : '', c.client, '', c.quote, file.getUrl(), 'Signed by ' + r.name + ' on the approval page']);
      approvalSet_(a, A.copy, file.getUrl());
      SpreadsheetApp.flush();
    } catch (err) {
      made.forEach(function (f) { try { f.setTrashed(true); } catch (e) {} });
      throw err;
    }
    a.copy = file.getUrl();
  }

  var signed = DriveApp.getFileById(idFromUrl_(a.copy));
  var files = [signed.getBlob()].concat(kept.map(function (k) { return k.blob.copyBlob().setName(c.quote + ' ' + k.label + k.ext); }));
  var size = 0;
  files = files.filter(function (f) { size += f.getBytes().length; return size < 20e6; });
  var note = function (word) { a.sent = a.sent ? a.sent + ', ' + word : word; approvalSet_(a, A.sent, a.sent); SpreadsheetApp.flush(); };
  if (!/client/.test(a.sent)) {
    // the one email that goes to a client by itself (Brent, Dec 28 2026): their own signed copy
    try {
      var ask = detailsNote_(c.client, c.quote, 'signed');
      var pay = c.deposit > 0 ? payNote_(c.quote + '-D', c.deposit) : null;
      var body = 'Hi ' + (r.name.split(' ')[0]) + ',\n\nThanks for approving quote ' + c.quote + ' for ' + c.job + ' (' + money_(c.price) + '). Your signed copy is attached' + (kept.length ? ', with the ' + kept.map(function (k) { return k.label.toLowerCase(); }).join(' and ') + ' it covers' : '') + '.\n\n' +
          (ask ? ask.text : '') +
          (c.deposit > 0 ? 'Next is the ' + money_(c.deposit) + (c.deposit >= c.price ? ' payment' : ' deposit') + (pay ? '.\n\n' + pay.text : '. I\'ll send you the payment details.\n\n') : '') +
          'If you didn\'t approve this, please reply right away.\n\nThanks,\n' + LC8_BIZ.owner.split(' ')[0] + '\n' + LC8_BIZ.business_name + ' \u00b7 ' + LC8_BIZ.phone;
      var mail = { to: r.email, name: LC8_BIZ.business_name, replyTo: LC8_BIZ.email, subject: 'Your signed copy: quote ' + c.quote + ', ' + c.job, attachments: files, body: body };
      var mailHtml = emailHtml_(body, [ask, pay]);
      if (mailHtml) mail.htmlBody = mailHtml;
      MailApp.sendEmail(mail);
      note('client');
    } catch (err) {
      console.error('approval copy to client: ' + err);
      note('client (failed)');
    }
  }
  if (!/you/.test(a.sent)) {
    var where = folderUrl_(signed);
    MailApp.sendEmail({ to: reportEmail_(), subject: 'Approved: ' + c.quote + ' \u00b7 ' + c.client + ' \u00b7 ' + money_(c.price), attachments: files,
      htmlBody: '<p><b>' + escape_(r.name) + '</b> approved <b>' + escape_(c.quote) + '</b>, ' + escape_(c.job) + ', ' + money_(c.price) + ', on ' + escape_(r.when) + '.</p>' +
        '<p>' + (/failed/.test(a.sent) ? '<b>Their copy could not be sent</b> to ' + escape_(r.email) + '. Please forward it.' : 'Their copy went to ' + escape_(r.email) + '.') + '</p>' +
        (c.deposit > 0 ? '<p>' + (c.deposit >= c.price ? 'Payment' : 'Deposit') + ' to collect: ' + money_(c.deposit) + '. Office > Mark paid when it comes in.</p>' : '') +
        (changed.length ? '<p><b>Heads up:</b> the ' + changed.join(' and ') + ' file changed or went missing right after they signed, so it isn\'t attached. The signed copy still has the scope, price and the file\'s fingerprint.</p>' : '') +
        (where ? '<p><a href="' + where + '">Open the folder it\'s filed in</a></p>' : '') });
    note('you');
  }
}

// your private page for a Jobo quote over the limit: add the scope, then the quote, its link and the client draft get made
function approvalScope_(b) {
  var a = approvalByKey_(b.own, true);
  if (!a) return { ok: true, state: 'unknown' };
  if (a.record) return { ok: true, state: 'done', quote: { quote: a.quote, job: a.job } };
  if (approvalDead_(a)) return { ok: true, state: 'replaced', quote: { quote: a.quote } };
  var view = { ok: true, state: 'scope', quote: { quote: a.quote, client: a.client, job: a.job, price: a.price, deposit: a.deposit, scope: a.scope } };
  if (b.scope === undefined) return view;
  var scope = String(b.scope).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, ' ').replace(/[ \t]+$/gm, '').replace(/\n{3,}/g, '\n\n').trim();
  if (!scope) return { ok: false, error: 'Add at least one line.' };
  if (scope.length > 3000) return { ok: false, error: 'That\'s over 3,000 characters. Please trim it.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    a = approvalByKey_(b.own, true);
    if (a.record) return { ok: true, state: 'done', quote: { quote: a.quote, job: a.job } };
    var doc = approvalDoc_(a);
    if (!doc) return { ok: false, error: a.quote + ' is not on the Documents tab.' };
    var old = DriveApp.getFileById(idFromUrl_(a.pdf));
    var date = asDate_(doc.date) || new Date();
    var pct = a.deposit > 0 ? Math.round(a.deposit / a.price * 100) : 0;
    var blob = quotePdf_({ number: a.quote, date: Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd'), client: a.client, title: a.job, price: a.price, pct: pct, deposit: a.deposit, scope: scope, approve: a.link }, old.getName());
    var file = old.getParents().next().createFile(blob);
    // link the new PDF everywhere before the one without a scope goes to the trash
    documentsTab_().getRange(doc.row, D.link).setValue(file.getUrl());
    a.sheet.getRange(a.row, A.scope, 1, 2).setValues([[/^[=+\-@']/.test(scope) ? '\'' + scope : scope, file.getUrl()]]);
    approvalSet_(a, A.status, READY);
    SpreadsheetApp.flush();
    old.setTrashed(true);
    docDraft_({ kind: 'Quote', number: a.quote, title: a.job, client: a.client, to: approvalEmail_(a), amount: a.price, deposit: a.deposit, depositPct: pct, blob: blob, url: file.getUrl(), folder: 'Quotes', approve: a.link,
      note: a.scope ? 'You changed the scope, so this draft replaces the earlier one. Delete the old draft in Gmail.' : 'The client approves it on their private page. You both get a signed copy.' });
    view.saved = true;
    view.quote.scope = scope;
    return view;
  } finally {
    lock.releaseLock();
  }
}

// a Jobo quote over the limit: its row, and the email that asks you for the scope
function startApproval_(q) {
  var link = approvalUrl_(approvalKey_()), own = approvalUrl_(approvalKey_(), true);
  var row = [];
  for (var i = 0; i < APPROVAL_HEADERS.length; i++) row.push('');
  row[A.link - 1] = link; row[A.status - 1] = NEEDS_SCOPE; row[A.quote - 1] = q.number; row[A.client - 1] = q.client; row[A.email - 1] = q.to;
  row[A.job - 1] = q.title; row[A.price - 1] = q.price; row[A.deposit - 1] = q.deposit || ''; row[A.pdf - 1] = q.url; row[A.own - 1] = own;
  approvalsTab_().appendRow(row);
  SpreadsheetApp.flush();
  MailApp.sendEmail({ to: reportEmail_(), subject: 'Add the scope: ' + q.number + ' \u00b7 ' + q.client + ' \u00b7 ' + money_(q.price),
    htmlBody: '<p><b>' + escape_(q.number) + '</b> \u00b7 ' + escape_(q.title) + ' \u00b7 ' + money_(q.price) + '</p>' +
      '<p>It\'s over ' + money_(approvalOver_()) + ', so the client approves it on their private page. Add what\'s included first, then the finished quote and the client draft get made.</p>' +
      '<p><a href="' + own + '"><b>Add the scope</b></a></p><p style="color:#666">That link is only for you. Don\'t forward it. Nothing was sent to the client.</p>' });
}

// hourly: more spare links, leftovers, status of the rows Quoto filled in, and one email per row that can't be approved
function approvalChecks_() {
  if (!getSetting_('Approval page')) return;
  finishApprovals();
  var told = doneSet_('approvalProblems');
  approvalRows_().forEach(function (a) {
    if (!a.quote || a.record || a.status === REPLACED || a.status === NEEDS_SCOPE) return;
    var why = '';
    try { if (!approvalDead_(a)) approvalContent_(a); } catch (err) { why = String(err && err.message || err); }
    var status = why ? 'Problem: ' + why : READY;
    if (a.status !== status) approvalSet_(a, A.status, status);
    var id = approvalKeyOf_(a.link).toUpperCase() + ' ' + why.toUpperCase();
    if (!why || told[id]) return;
    MailApp.sendEmail({ to: reportEmail_(), subject: 'Approval page not ready: ' + a.quote, htmlBody: '<p>The approval link for <b>' + escape_(a.quote) + '</b>' + (a.client ? ' (' + escape_(a.client) + ')' : '') +
      ' can\'t be used yet: ' + escape_(why) + '. Fix it on the Approvals tab, or ask Quoto to. Until then the client sees "not ready yet".</p>' });
    markDone_('approvalProblems', id);
  });
  ensureSpareLinks_();
}

// ---------- overdue nudge ----------

// a friendly reminder as a Gmail draft to the client (never sent), invoice PDF attached
function overdueDraft_(number) {
  var out = { made: [], problems: [] };
  var inv = null;
  var bills = billing_();
  Object.keys(bills).forEach(function (k) {
    bills[k].invoices.forEach(function (x) { if (x.number.toUpperCase() === number.toUpperCase()) inv = x; });
  });
  if (!inv) { out.problems.push('no invoice ' + number); return out; }
  if (inv.paid) { out.problems.push('already paid'); return out; }
  var j = jobRow_(inv.job);
  var to = j ? String(j.r[J.email - 1] || '').trim() : '';
  var client = (j && String(j.r[J.client - 1] || '').trim()) || inv.client || '';
  reminderDraft_(inv, to, client);
  markDone_('nudgedInvoices', inv.number);
  out.made = [inv.number];
  if (!to) out.problems.push('no client email');
  return out;
}

// the reminder itself: a Gmail draft (never sent) with the invoice PDF attached when it can be opened
function reminderDraft_(inv, to, client) {
  var first = client.split(/\s+/)[0] || 'there';
  var sent = asDate_(inv.date);
  var when = sent ? Utilities.formatDate(sent, Session.getScriptTimeZone(), 'MMMM d') : '';
  var owner = String(LC8_BIZ.owner || '').split(' ')[0] || '';
  var pay = payNote_(inv.number, inv.amount);
  var body = 'Hi ' + first + ',\n\n' +
    'Just a friendly reminder that invoice ' + inv.number + ' for ' + inv.job + ' (' + money_(inv.amount) + ')' + (when ? ', sent ' + when + ',' : '') + ' is still open. ' +
    'I\'ve attached it again here. Let me know if you have any questions.\n\n' +
    (pay ? pay.text : '') +
    'Thanks,\n' + owner + '\n' + LC8_BIZ.business_name + ' · ' + LC8_BIZ.phone;
  var files = [];
  var id = idFromUrl_(inv.link);
  if (id) { try { files.push(DriveApp.getFileById(id).getBlob()); } catch (err) {} }
  makeDraft_(to, 'Reminder: invoice ' + inv.number + ' for ' + inv.job, body, files, 'Overdue: ' + inv.number + ' · ' + (client || inv.job) + ' · ' + money_(inv.amount),
    { htmlBody: emailHtml_(body, pay) });
}

// a Gmail draft (never sent), then an email to you so it doesn't sit unnoticed in Drafts
function makeDraft_(to, subject, body, files, what, extra) {
  extra = extra || {};
  var draft, addressed = to, options = { attachments: files, name: LC8_BIZ.business_name };
  if (extra.htmlBody) options.htmlBody = extra.htmlBody;
  try {
    draft = GmailApp.createDraft(to, subject, body, options);
  } catch (err) {
    if (to) throw err;
    // no client email on file: the draft is addressed to you instead; change the To line before sending
    addressed = '';
    draft = GmailApp.createDraft(reportEmail_(), subject, body, options);
  }
  var link = 'https://mail.google.com/mail/u/0/#drafts';
  try { link += '?compose=' + draft.getMessage().getId(); } catch (err) {}
  var notice = {
    to: reportEmail_(), subject: (extra.subject || 'Draft ready') + ': ' + what,
    htmlBody: (extra.html || '') + '<p>A draft is waiting in Gmail: <b>' + escape_(subject) + '</b>.</p><p>' +
      (addressed ? 'To: ' + escape_(addressed) + '.' : '<b>No client email on file</b>, so it\'s addressed to you. Change the To line before sending.') +
      '</p><p><a href="' + link + '">Open the draft</a>. Nothing was sent to the client.</p>'
  };
  if (extra.attach) notice.attachments = files;
  MailApp.sendEmail(notice);
  return draft;
}

// a client document (invoice, quote, receipt): Gmail draft to the client with the PDF, and one email to you
// with the same PDF to review and a link to the draft. Never sends to the client.
// d: { kind: 'Invoice', number, title, client, to, amount, blob, url, folder, note, line }
function docDraft_(d) {
  var first = String(d.client || '').split(/\s+/)[0] || 'there';
  var owner = String(LC8_BIZ.owner || '').split(' ')[0] || '';
  var sign = 'Thanks,\n' + owner + '\n' + LC8_BIZ.business_name + ' · ' + LC8_BIZ.phone;
  var subject, msg, approve = null, ask = null, payBox = null;
  if (d.kind === 'Quote') {
    subject = 'Quote ' + d.number + ': ' + d.title;
    msg = 'Attached is quote ' + d.number + ' for ' + d.title + ' (' + money_(d.amount) + '). Let me know if you have any questions' + (d.approve ? '' : ', or if you\'d like to go ahead') + '.\n\n';
    if (d.approve) {
      approve = approveNote_(d.approve);
      msg += approve.text;
    }
    ask = detailsNote_(d.client, d.number, d.approve ? 'approve' : d.deposit ? 'go pay' : 'go');
    if (ask) msg += ask.text;
    if (d.deposit) {
      if (!d.approve) payBox = payNote_(d.number + '-D', d.deposit);
      msg += (d.depositPct === 100 ? 'Payment in full required: ' : d.depositPct + '% deposit required: ') + money_(d.deposit) + '.' + (d.approve ? ' ' + payLater_(d.number, d.depositPct === 100) : '') + '\n\n' + (payBox ? payBox.text : '');
    }
  } else if (d.kind === 'Receipt') {
    subject = 'Receipt ' + d.number + ': ' + d.title;
    msg = 'Thank you for your payment. Attached is receipt ' + d.number + (d.invoice ? (quoteOfDeposit_(d.invoice) ? ' for your deposit on quote ' + quoteOfDeposit_(d.invoice) : ' for invoice ' + d.invoice) : '') + ' (' + money_(d.amount) + ' received).\n\n' + (d.depositNote ? d.depositNote + '\n\n' : '');
  } else {
    subject = 'Invoice ' + d.number + ': ' + d.title;
    payBox = payNote_(d.number, d.amount);
    msg = 'Attached is invoice ' + d.number + ' for ' + (d.line || d.title) + ' (' + money_(d.amount) + ').\n\n' + (payBox ? payBox.text : '');
  }
  var body = 'Hi ' + first + ',\n\n' + msg + sign;
  var html = '<p><b>' + escape_(d.number) + '</b> · ' + escape_(d.line || d.title) + ' · ' + escape_(money_(d.amount)) + (d.deposit ? ' · ' + d.depositPct + '% deposit ' + escape_(money_(d.deposit)) : '') +
    (d.folder ? ' · filed to ' + (d.url && folderUrl_(d.url) ? '<a href="' + folderUrl_(d.url) + '">' + escape_(d.folder) + '</a>' : escape_(d.folder)) : '') + '</p>' +
    (d.note ? '<p><i>' + escape_(d.note) + '</i></p>' : '') + '<p>The PDF is attached so you can check it first.</p>';
  try {
    makeDraft_(d.to || '', subject, body, [d.blob], d.number + ' · ' + (d.client || d.title) + ' · ' + money_(d.amount), { subject: d.kind + ' ready', html: html, attach: true, htmlBody: emailHtml_(body, [approve, ask, payBox]) });
  } catch (err) {
    // no draft (bad address, Gmail down): still send you the PDF
    MailApp.sendEmail({ to: reportEmail_(), subject: d.kind + ' ready (no draft): ' + d.title + ' ' + d.number,
      htmlBody: html + '<p>The client draft could not be made (' + escape_(String(err && err.message || err)) + ').</p>', attachments: [d.blob] });
  }
}

// run from the editor: a sample invoice draft addressed to you, plus the review email (nothing is logged or sent to a client)
function testClientDraft() {
  var assets = brandAssets_();
  var settings = settingsMap_();
  var spec = { type: 'invoice', number: 'LC8-SAMPLE', date: today_(), job: 'Sample job', client: { name: 'Sample Client' }, items: [{ description: 'Sample job', amount: 1 }],
    payment_terms: String(settings['Payment terms'] || ''), payment_instructions: payInstructions_(settings, 1), qr: payQr_('LC8-SAMPLE', 1) };
  docDraft_({ kind: 'Invoice', number: 'LC8-SAMPLE', title: 'Sample job', client: 'Sample Client', to: reportEmail_(), amount: 1,
    blob: pdfBlob_(lc8DocPdf_(assets.jsPDF, assets, spec), 'Sample invoice.pdf'), note: 'Test from the sheet script. Nothing was logged.' });
}

// a client's email from any Jobs row with the same client name (for quotes, which have no job yet)
function clientEmail_(client) {
  var key = String(client || '').trim().toLowerCase();
  if (!key) return '';
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return '';
  var found = '';
  jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var e = String(r[J.email - 1] || '').trim();
    if (e && String(r[J.client - 1] || '').trim().toLowerCase() === key) found = e;
  });
  return found;
}

// run from the editor to see what Overdue makes: a sample reminder draft addressed to you (nothing is sent)
function testOverdueDraft() {
  var d = new Date();
  d.setDate(d.getDate() - 21);
  reminderDraft_({ number: 'LC8-SAMPLE', job: 'Sample job', amount: 1, date: d, link: '' }, reportEmail_(), 'Sample Client');
}

// ---------- direct links in Quoto's drafts ----------

// Claude's Gmail tool, which Quoto writes its quote drafts with, turns every link into a google.com/url redirect that
// stops the client at a "Redirect Notice". Every minute this looks at new drafts with a quote number in the subject and
// puts the real links back. To, wording and attachments stay as they are. It never sends to a client: the only email
// it makes is the review copy (or a note that it failed) to this Gmail account itself.
var WRAPPED_LINK = /https?:\/\/(?:www\.)?google\.com\/url\?([^\s"'<>]*[^\s"'<>.,;:!)\]])/gi;

function directLinks_(text, html) {
  return String(text || '').replace(WRAPPED_LINK, function (all, query) {
    var q = query.split(/&amp;|&/).filter(function (p) { return /^q=/.test(p); })[0];
    var url = '';
    try { url = decodeURIComponent(q.slice(2)); } catch (err) {}
    if (!/^(https?:\/\/|mailto:|tel:)[^\s"'<>]+$/i.test(url)) return all;
    return html ? escape_(url) : url;
  });
}

function hasWrappedLink_(text) {
  return directLinks_(text) !== String(text || '');
}

function fixDraftLinks() {
  // Gmail and trigger time are limited per day, so it rests at night
  var hour = Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'H'));
  if (hour >= 2 && hour < 6) return;
  var lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var before = props.getProperty('draftsSeen') || '', seen = {};
    before.split(',').forEach(function (id) { seen[id] = true; });
    var drafts = GmailApp.getDrafts();
    // a draft gets a new message id each time it changes, so an edited one is looked at again.
    // written down before the work: a draft that fails is reported once, not every minute
    var ids = drafts.map(function (d) { return d.getMessageId(); }).slice(0, 400).join(',');
    if (ids !== before) props.setProperty('draftsSeen', ids);
    drafts.forEach(function (d) {
      if (seen[d.getMessageId()]) return;
      var subject = '';
      try {
        var msg = d.getMessage();
        subject = msg.getSubject();
        if (!/\bLC8-Q\d+/i.test(subject) || !hasWrappedLink_(msg.getBody())) return;
        fixDraft_(d, msg, function (id) { props.setProperty('draftsSeen', props.getProperty('draftsSeen') + ',' + id); });
      } catch (err) {
        console.error('draft links ' + subject + ': ' + (err && err.stack || err));
        if (subject) MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: 'LINKS NOT FIXED: ' + subject,
          htmlBody: '<p>The links in this draft could not be made direct: ' + escape_(String(err && err.message || err)) + '</p><p>Please check the draft before you send it. Nothing was sent to the client.</p>' });
      }
    });
  } finally {
    lock.releaseLock();
  }
}

// mark(id): remembers the rewritten draft, so one that still fails a check below isn't tried and reported every minute
function fixDraft_(draft, msg, mark) {
  var subject = msg.getSubject(), to = msg.getTo(), html = msg.getBody();
  if (!to) throw new Error('the draft has no To address');
  if (/\bcid:/i.test(html)) throw new Error('it has a picture inside the text');
  var files = msg.getAttachments(), names = files.map(function (f) { return f.getName(); }).join(', ');
  var from = /^\s*"?([^"<@]+?)"?\s*</.exec(msg.getFrom() || '');
  var body = directLinks_(msg.getPlainBody()), fixed = directLinks_(html, true);
  var options = { htmlBody: fixed, attachments: files, name: from ? from[1] : LC8_BIZ.business_name };
  if (msg.getCc()) options.cc = msg.getCc();
  if (msg.getBcc()) options.bcc = msg.getBcc();
  var same = function (m) { return emailsIn_(m.getTo()) === emailsIn_(to) && emailsIn_(m.getCc()) === emailsIn_(options.cc) && emailsIn_(m.getBcc()) === emailsIn_(options.bcc); };

  // a reply to a client's email has to stay in that conversation, and update() would take it out
  var earlier = msg.getThread().getMessages().filter(function (m) { return !m.isDraft(); }).pop(), done = null;
  if (earlier) {
    options.subject = subject;
    done = earlier.createDraftReply(body, options);
    if (same(done.getMessage())) draft.deleteDraft();
    else { done.deleteDraft(); done = null; }
    delete options.subject;
  }
  if (!done) done = draft.update(to, subject, body, options);

  var now = done.getMessage();
  mark(now.getId());
  if (!same(now)) throw new Error('the To line changed');
  if (hasWrappedLink_(now.getBody())) throw new Error('Gmail kept the redirect links');
  if (now.getAttachments().map(function (f) { return f.getName(); }).join(', ') !== names) throw new Error('the attachments changed');

  var note = 'Review copy for Brent. Not sent to the client. The real one is in your Gmail drafts.\nTo: ' + to + (options.cc ? '\nCc: ' + options.cc : '') + (options.bcc ? '\nBcc: ' + options.bcc : '') + '\nAttached: ' + (names || 'nothing');
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), name: LC8_BIZ.business_name, subject: 'REVIEW COPY: ' + subject, attachments: files,
    body: note + '\n\n' + body, htmlBody: '<p style="color:#666">' + escape_(note).replace(/\n/g, '<br>') + '</p><hr>' + fixed });
}

// just the addresses, so "Dana <d@x.com>" and "d@x.com" count as the same
function emailsIn_(line) {
  return (String(line || '').toLowerCase().match(/[^\s<>,;"']+@[^\s<>,;"']+/g) || []).sort().join(',');
}

function ensureDraftLinksTrigger_() {
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'fixDraftLinks'; });
  if (!has) ScriptApp.newTrigger('fixDraftLinks').timeBased().everyMinutes(1).create();
}

// ---------- materials logged on Jobo ----------

// [{ id, job, amount, bill, what, receipt }] -> Receipts rows (no photo; receipt 'pending' = a photo/PDF comes later by Siri or email). ids already seen are skipped, so a retried sync never doubles.
function addMaterials_(list) {
  if (!list.length) return [];
  var props = PropertiesService.getScriptProperties();
  var seen = [];
  try { seen = JSON.parse(props.getProperty('materialIds') || '[]'); } catch (err) {}
  var got = [];
  list.forEach(function (m) {
    if (!m || !m.id) return;
    got.push(m.id);
    if (seen.indexOf(m.id) >= 0) return;
    seen.push(m.id);
    addReceipt_({ job: m.job, amount: m.amount, bill: m.bill ? 'Yes' : 'No', vendor: '', what: m.what || '', receipt: m.receipt === 'pending' ? 'pending' : 'none', notes: 'Added on Jobo' });
  });
  props.setProperty('materialIds', JSON.stringify(seen.slice(-300)));
  return got;
}

// ---------- private job file ----------

// everything on one job in a branded PDF with the striped private mascot, saved in the job's folder and
// emailed with the job's quote/invoice/receipt PDFs attached. returns the file name.
function jobFileNow_(name) {
  updateJobStats_();
  var j = jobRow_(name);
  if (!j) throw new Error('No job called ' + name);
  var tz = Session.getScriptTimeZone();
  var ymd = function (v) { var d = asDate_(v); return d ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : ''; };
  var r = j.r;

  var log = [];
  var sheet = ss_().getSheetByName(TAB.log);
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues().forEach(function (x) {
      if (String(x[1]).trim() !== j.name || String(x[5]) === 'Shop') return;
      log.push({ date: ymd(x[0]), task: String(x[2]), hours: (Number(x[4]) || 0) / 3600 });
    });
  }
  var photos = 0;
  var receipts = receiptRows_().filter(function (x) { return x.job === j.name; }).map(function (x) {
    var photo = null;
    if (x.fileId && photos < 15) {
      try {
        var blob = DriveApp.getFileById(x.fileId).getBlob();
        var type = blob.getContentType();
        var format = type === 'image/jpeg' ? 'JPEG' : type === 'image/png' ? 'PNG' : '';
        if (format && blob.getBytes().length < 6e6) { photo = { data: Utilities.base64Encode(blob.getBytes()), format: format }; photos++; }
      } catch (err) {}
    }
    var tag = x.receipt === NO_RECEIPT ? 'NO RECEIPT' : x.receipt === PENDING_RECEIPT ? 'receipt to come' : '';
    var about = [x.what, x.notes.replace(/^Added on Jobo$/, ''), tag].filter(function (t) { return String(t || '').trim(); }).join(' · ');
    return { date: ymd(x.date), vendor: x.vendor, amount: x.amount, add_to_invoice: x.bill, notes: about, photo: photo };
  });
  var quotes = String(r[J.quote - 1] || '').toUpperCase().split(/[,\s]+/);
  var docs = documentRows_().filter(function (d) { return d.number && (d.job === j.name || (d.type === 'quote' && quotes.indexOf(d.number.toUpperCase()) >= 0)); });
  var documents = docs.map(function (d) {
    return { number: d.number, type: d.type.charAt(0).toUpperCase() + d.type.slice(1), date: ymd(d.date), amount: isSignOff_(d.type) ? '' : d.amount, related: d.related, link: d.link };
  });
  var notes = [String(r[J.notes - 1] || '').replace(/^added on the Car Thing$/i, '')];
  if (r[J.reopened - 1]) notes.push('Reopened ' + ymd(r[J.reopened - 1]) + ' (' + (Number(r[J.hoursBefore - 1]) || 0) + 'h before), extra work ' + (String(r[J.billExtra - 1]) === 'Yes' ? 'billed ' + money_(Number(r[J.extraPrice - 1]) || 0) : 'not billed') + '.');
  var extra = String(r[J.billExtra - 1]) === 'Yes' ? Number(r[J.extraPrice - 1]) || 0 : 0;

  var assets = brandAssets_(true);
  var spec = {
    job: j.name, client: String(r[J.client - 1] || ''), client_email: String(r[J.email - 1] || ''), client_address: String(r[J.address - 1] || ''), client_phone: clientBlock_(r[J.client - 1], r[J.email - 1]).phone,
    price: (Number(r[J.price - 1]) || 0) + extra + (changeOrderTotals_()[j.name.toLowerCase()] || 0), status: String(r[J.status - 1] || ''), completed: ymd(r[J.completed - 1]),
    notes: notes.filter(function (n) { return n; }).join(' '), day_rate: Number(getSetting_('Day rate')) || 600,
    made: Utilities.formatDate(new Date(), tz, 'MMMM d, yyyy h:mm a'),
    log: log, receipts: receipts, documents: documents, miles: mileageRows_().filter(function (m) { return m.job === j.name; }).map(function (m) { return { date: ymd(m.date), miles: m.miles, notes: m.notes }; })
  };
  var fileName = today_() + ' ' + j.name + ' - Job File.pdf';
  var blob = pdfBlob_(lc8JobFilePdf_(assets.jsPDF, assets, spec), fileName);
  var folder = jobFolderFor_(j.jobs, j.row, j.name);
  var file = folder.createFile(blob);

  var attach = [blob], size = blob.getBytes().length;
  documents.forEach(function (d) {
    var id = idFromUrl_(d.link);
    if (!id) return;
    try {
      var b = DriveApp.getFileById(id).getBlob();
      if (size + b.getBytes().length < 20e6) { attach.push(b); size += b.getBytes().length; }
    } catch (err) {}
  });
  MailApp.sendEmail({
    to: reportEmail_(), subject: 'Job file: ' + j.name + ' (private)',
    htmlBody: '<p>The private job file for <b>' + escape_(j.name) + '</b> is attached, with its ' + (attach.length - 1) + ' document PDF(s). ' +
      '<a href="' + (folderUrl_(file) || file.getUrl()) + '">Saved in the job folder</a>.</p><p>Private: hours and rates. Don\'t forward to the client.</p>',
    attachments: attach
  });
  return fileName;
}

// ---------- change orders and deposits ----------

function isDeposit_(notes) {
  return /^deposit/i.test(String(notes || '').trim());
}

function isChangeOrder_(notes) {
  return /^change order/i.test(String(notes || '').trim());
}

// change order invoice totals per job (lower-case name), added to the job's price for $/hr and the job file
function changeOrderTotals_() {
  var out = {};
  documentRows_().forEach(function (d) {
    if (d.type === 'invoice' && d.job && isChangeOrder_(d.notes)) out[d.job.toLowerCase()] = (out[d.job.toLowerCase()] || 0) + d.amount;
  });
  return out;
}

// one extra branded invoice for a job (change order or deposit): numbered, filed, logged, emailed
function makeExtraInvoice_(name, line, amount, notes, col, kind) {
  var out = { made: [], problems: [] };
  var j = jobRow_(name);
  if (!j) { out.problems.push('no job called ' + name); return out; }
  var client = String(j.r[J.client - 1] || '').trim();
  if (!client) out.problems.push('no client name');
  if (!(amount > 0)) out.problems.push('no price');
  if (out.problems.length) return out;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var assets = brandAssets_();
    var n = nextNumber_('Invoice prefix', 'Next invoice number', 'LC8-', 1001);
    var date = today_();
    var settings = settingsMap_();
    var spec = {
      type: 'invoice', number: n.number, date: date, job: j.name,
      client: clientBlock_(client, j.r[J.email - 1], j.r[J.address - 1]),
      items: [{ description: line, amount: amount }],
      payment_terms: String(settings['Payment terms'] || ''), payment_instructions: payInstructions_(settings, amount), qr: payQr_(n.number, amount)
    };
    var fileName = date + ' ' + j.name + ' - Invoice ' + n.number + ' (' + kind + ').pdf';
    var blob = pdfBlob_(lc8DocPdf_(assets.jsPDF, assets, spec), fileName);
    var folder = jobFolderFor_(j.jobs, j.row, j.name);
    var file = folder.createFile(blob);
    n.commit();
    var related = cellText_(j.jobs.getRange(j.row, J.invoice).getFormula() || j.r[J.invoice - 1] || '') || String(j.r[J.quote - 1] || '').trim();
    documentsTab_().appendRow([n.number, 'Invoice', date, j.name, client, amount, related, file.getUrl(), notes + '. Made from Jobo']);
    var have = cellText_(j.jobs.getRange(j.row, col).getFormula() || j.r[col - 1] || '');
    if (have) j.jobs.getRange(j.row, col).setValue(have + ', ' + n.number);
    else j.jobs.getRange(j.row, col).setFormula('=HYPERLINK("' + file.getUrl() + '","' + n.number + '")');
    SpreadsheetApp.flush();
    docDraft_({ kind: 'Invoice', number: n.number, title: j.name, line: line, client: client, to: String(j.r[J.email - 1] || '').trim(), amount: amount, blob: blob, url: file.getUrl(), folder: folder.getName() });
    out.made = [n.number];
    return out;
  } finally {
    lock.releaseLock();
  }
}

// { title, price } -> "Change order: <title>" invoice on its own; the job's price for stats grows by it
function makeChangeOrder_(name, c) {
  var title = String(c.title || '').trim();
  if (!title) return { made: [], problems: ['no description'] };
  return makeExtraInvoice_(name, 'Change order: ' + title, Number(c.price) || 0, 'Change order: ' + title, J.changes, 'Change order');
}

// a percentage of the job's price, invoiced now; the job's final invoice subtracts it
function makeDeposit_(name, percent) {
  var j = jobRow_(name);
  if (!j) return { made: [], problems: ['no job called ' + name] };
  var price = Number(j.r[J.price - 1]) || 0;
  if (!(price > 0)) return { made: [], problems: ['no price'] };
  if (!(percent > 0 && percent <= 100)) return { made: [], problems: ['no percent'] };
  var amount = Math.round(price * percent) / 100;
  return makeExtraInvoice_(j.name, 'Deposit (' + percent + '% of ' + money_(price) + '): ' + j.name, amount, 'Deposit ' + percent + '%', J.deposit, 'Deposit');
}

// ---------- mileage ----------

// [{ id, job, miles, date }] from Jobo -> Mileage tab, deduped by id
function addMiles_(list) {
  if (!list.length) return [];
  var sheet = ss_().getSheetByName(TAB.mileage) || tab_(TAB.mileage, MILEAGE_HEADERS);
  var seen = {};
  if (sheet.getLastRow() > 1) sheet.getRange(2, 5, sheet.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
  var got = [], rows = [];
  list.forEach(function (m) {
    if (!m || !m.id) return;
    got.push(m.id);
    if (seen[m.id]) return;
    seen[m.id] = true;
    rows.push([parseDay_(m.date), currentName_(m.job || SHOP), Number(m.miles) || 0, String(m.notes || 'Logged on Jobo'), m.id]);
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  return got;
}

// jobs with "Friend job" in their Notes (Jobs tab): kept in full everywhere, but not business,
// so the monthly summary, the quarterly set-aside and the year-end packet count neither their income nor their costs
function friendJobs_() {
  var out = {};
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (jobs && jobs.getLastRow() > 1) jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    if (/\bfriend job\b/i.test(String(r[J.notes - 1]))) out[String(r[J.job - 1]).trim().toLowerCase()] = true;
  });
  return out;
}

// for .filter(): rows of documentRows_ / receiptRows_ / mileageRows_ that are business
function businessOnly_() {
  var friends = friendJobs_();
  return function (x) { return !friends[String(x.job).trim().toLowerCase()]; };
}

function mileageRows_() {
  var sheet = ss_().getSheetByName(TAB.mileage);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues().map(function (r) {
    return { date: r[0], job: String(r[1]).trim(), miles: Number(r[2]) || 0, notes: String(r[3] || '') };
  });
}

// ---------- drafts that make themselves (once a day) ----------

function doneSet_(key) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(key) || '{}'); } catch (err) { return {}; }
}

function markDone_(key, id) {
  var map = doneSet_(key);
  map[String(id).toUpperCase()] = today_();
  PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(map));
}

// mornings: a follow-up draft for each quote with no answer after 7 days, and a reminder draft for each
// invoice that just went overdue. each one once, each with a notice email. nothing is ever sent.
function dailyDrafts_(force) {
  var props = PropertiesService.getScriptProperties();
  var now = new Date();
  if (!force && (props.getProperty('dailyDrafts') === today_() || now.getHours() < 8)) return;
  props.setProperty('dailyDrafts', today_());
  var nudged = doneSet_('nudgedInvoices');
  overdueInvoices_().forEach(function (o) {
    if (nudged[o.number.toUpperCase()]) return;
    try { overdueDraft_(o.number); } catch (err) { console.error('overdue draft ' + o.number + ': ' + err); }
  });
  var after = Number(getSetting_('Quote follow-up after (days)')) || 7;
  var followed = doneSet_('followedQuotes');
  var taken = linkedQuotes_();
  var emails = {};
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (jobs.getLastRow() > 1) jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var c = String(r[J.client - 1] || '').trim().toLowerCase(), e = String(r[J.email - 1] || '').trim();
    if (c && e) emails[c] = e;
  });
  documentRows_().forEach(function (d) {
    if (d.type !== 'quote' || !d.number || d.job || taken[d.number.toUpperCase()] || followed[d.number.toUpperCase()]) return;
    if (/declin|lost|dead|cancel|accepted/i.test(d.notes)) return;
    // already approved, or still waiting for its scope (so the client never got it)
    var ap = approvalOfQuote_(d.number);
    if (ap && (ap.record || ap.status === NEEDS_SCOPE)) return;
    var date = asDate_(d.date);
    // older quotes than a month are left alone
    if (!date || (now - date) / 86400000 < after || (now - date) / 86400000 > 30) return;
    try {
      quoteFollowUp_(d, emails[d.client.toLowerCase()] || '');
      markDone_('followedQuotes', d.number);
    } catch (err) { console.error('quote follow-up ' + d.number + ': ' + err); }
  });
}

function quoteFollowUp_(d, to) {
  var first = String(d.client || '').split(/\s+/)[0] || 'there';
  var title = quoteTitle_(d.notes) || 'the work';
  var ap = approvalOfQuote_(d.number);
  var sent = asDate_(d.date);
  var when = sent ? Utilities.formatDate(sent, Session.getScriptTimeZone(), 'MMMM d') : '';
  var owner = String(LC8_BIZ.owner || '').split(' ')[0] || '';
  var body = 'Hi ' + first + ',\n\n' +
    'Just following up on the quote I sent' + (when ? ' on ' + when : '') + ' for ' + title + ' (' + money_(d.amount) + ', ' + d.number + '). ' +
    'I\'ve attached it again. Happy to answer any questions or adjust anything, and I can get it on the schedule whenever you\'re ready.\n\n' +
    (ap && ap.status === READY ? 'You can approve it here: ' + ap.link + '\n\n' : '') +
    'Thanks,\n' + owner + '\n' + LC8_BIZ.business_name + ' · ' + LC8_BIZ.phone;
  var files = [];
  var id = idFromUrl_(d.link);
  if (id) { try { files.push(DriveApp.getFileById(id).getBlob()); } catch (err) {} }
  makeDraft_(to, 'Following up: quote ' + d.number + ' for ' + title, body, files, 'Quote follow-up: ' + d.number + ' · ' + d.client + ' · ' + money_(d.amount));
}

// ---------- monthly summary (the 1st, 8 am) ----------

function ensureMonthlyTrigger_() {
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'monthlySummary'; });
  if (!has) ScriptApp.newTrigger('monthlySummary').timeBased().onMonthDay(1).atHour(8).create();
}

// income (payment receipts), invoiced, materials and mileage by month: the Months tab is rewritten and
// last month plus the year so far are emailed. for your records and your accountant; not tax advice.
function monthlySummary() {
  var tz = Session.getScriptTimeZone();
  var key = function (v) { var d = asDate_(v); return d ? Utilities.formatDate(d, tz, 'yyyy-MM') : ''; };
  var m = {};
  var at = function (k) { return m[k] = m[k] || { invoiced: 0, paid: 0, materials: 0, miles: 0, closed: 0 }; };
  var business = businessOnly_();
  documentRows_().filter(business).forEach(function (d) {
    var k = key(d.date);
    if (!k) return;
    if (d.type === 'invoice') at(k).invoiced += d.amount;
    if (d.type === 'receipt') at(k).paid += d.amount;
  });
  receiptRows_().filter(business).forEach(function (r) { var k = key(r.date); if (k) at(k).materials += r.amount; });
  mileageRows_().filter(business).forEach(function (r) { var k = key(r.date); if (k) at(k).miles += r.miles; });
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (jobs.getLastRow() > 1) jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    if (isClosed_(r[J.status - 1]) && business({ job: r[J.job - 1] })) { var k = key(r[J.completed - 1]); if (k) at(k).closed++; }
  });
  var rate = Number(getSetting_('Mileage rate')) || 0.725;
  var now = new Date();
  var last = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  var lastKey = Utilities.formatDate(last, tz, 'yyyy-MM');
  var months = Object.keys(m).filter(function (k) { return k <= lastKey; }).sort();
  if (months.indexOf(lastKey) < 0) { at(lastKey); months.push(lastKey); months.sort(); }
  var label = function (k) { return Utilities.formatDate(new Date(Number(k.slice(0, 4)), Number(k.slice(5)) - 1, 1), tz, 'MMM yyyy'); };
  var round = function (n) { return Math.round(n * 100) / 100; };

  var sheet = ss_().getSheetByName(TAB.months) || tab_(TAB.months, MONTHS_HEADERS);
  sheet.clearContents();
  var rows = [MONTHS_HEADERS].concat(months.map(function (k) {
    var x = m[k];
    return [label(k), round(x.invoiced), round(x.paid), round(x.materials), round(x.miles), round(x.miles * rate), x.closed];
  }));
  sheet.getRange(1, 1, rows.length, MONTHS_HEADERS.length).setValues(rows);
  sheet.getRange(1, 1, 1, MONTHS_HEADERS.length).setFontWeight('bold');
  sheet.getRange(2, 2, Math.max(1, rows.length - 1), 3).setNumberFormat('$#,##0.00');
  sheet.getRange(2, 6, Math.max(1, rows.length - 1), 1).setNumberFormat('$#,##0.00');

  var year = lastKey.slice(0, 4);
  var ytd = months.filter(function (k) { return k.slice(0, 4) === year; });
  var sum = function (f) { return ytd.reduce(function (a, k) { return a + m[k][f]; }, 0); };
  var x = m[lastKey];
  var td = function (v, b) { return '<td style="padding:4px 10px;text-align:right' + (b ? ';font-weight:bold' : '') + '">' + v + '</td>'; };
  var table = '<table style="border-collapse:collapse"><tr>' + ['Month', 'Invoiced', 'Paid', 'Materials', 'Miles', 'Mileage deduction'].map(function (h) {
    return '<th style="padding:4px 10px;text-align:right;border-bottom:2px solid #111">' + h + '</th>'; }).join('') + '</tr>' +
    ytd.map(function (k) { var y = m[k]; return '<tr>' + td(label(k)) + td(money_(y.invoiced)) + td(money_(y.paid)) + td(money_(y.materials)) + td(round(y.miles)) + td(money_(y.miles * rate)) + '</tr>'; }).join('') +
    '<tr>' + td(year + ' so far', true) + td(money_(sum('invoiced')), true) + td(money_(sum('paid')), true) + td(money_(sum('materials')), true) + td(round(sum('miles')), true) + td(money_(sum('miles') * rate), true) + '</tr></table>';
  MailApp.sendEmail({
    to: reportEmail_(), subject: getSetting_('Business name') + ' · ' + label(lastKey) + ' summary',
    htmlBody: '<h2>' + escape_(label(lastKey)) + '</h2><p><b>' + money_(x.paid) + '</b> paid to you · ' + money_(x.invoiced) + ' invoiced · ' + money_(x.materials) + ' materials · ' +
      round(x.miles) + ' miles (' + money_(x.miles * rate) + ' at $' + rate + '/mi) · ' + x.closed + ' job(s) closed.</p>' + table +
      '<p style="color:#666">Paid = client payment receipts by date. Materials = everything on the Receipts tab (jobs and shop). Mileage at the IRS standard rate in Settings. ' +
      'For your records and your accountant, not tax advice. <a href="' + ss_().getUrl() + '">Months tab</a></p>'
  });
}

// ---------- helpers ----------

function child_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function parseDay_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : new Date();
}

function asDate_(v) {
  if (v instanceof Date) return v;
  if (!v) return null;
  var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

// the Sunday report can go to more inboxes than everything else
function weeklyEmail_() {
  return String(getSetting_('Weekly report email') || reportEmail_());
}

function reportEmail_() {
  return String(getSetting_('Report email') || Session.getEffectiveUser().getEmail());
}

function escape_(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}


// ---------- taxes: quarterly set-aside estimate and the year-end packet (Lucky Catalog 8 > Taxes > <year>) ----------

// IRS and NY estimated-tax periods: Jan-Mar (due Apr 15), Apr-May (Jun 15), Jun-Aug (Sep 15), Sep-Dec (Jan 15 next year)
function taxPeriods_(year) {
  var d = function (y, m, day) { return new Date(y, m, day); };
  return [
    { q: 1, year: year, start: d(year, 0, 1), end: d(year, 3, 1), due: d(year, 3, 15) },
    { q: 2, year: year, start: d(year, 3, 1), end: d(year, 5, 1), due: d(year, 5, 15) },
    { q: 3, year: year, start: d(year, 5, 1), end: d(year, 8, 1), due: d(year, 8, 15) },
    { q: 4, year: year, start: d(year, 8, 1), end: d(year + 1, 0, 1), due: d(year + 1, 0, 15) }
  ];
}

function taxFolder_(year) {
  var biz = String(getSetting_('Business name') || 'Lucky Catalog 8');
  return child_(child_(child_(DriveApp.getRootFolder(), biz), 'Taxes'), String(year));
}

// income (client payments by receipt date), payment fees (Venmo), materials, miles in [start, end)
function taxNumbers_(start, end) {
  var inRange = function (v) { var d = asDate_(v); return d && d >= start && d < end; };
  var business = businessOnly_();
  var docs = documentRows_().filter(business);
  var invAmount = {};
  docs.forEach(function (d) { if (d.type === 'invoice') invAmount[d.number.toUpperCase()] = d.amount; });
  var out = { income: 0, fees: 0, invoiced: 0, materials: 0, miles: 0, mileage: 0, payments: [], invoices: [], receipts: [], trips: [] };
  docs.forEach(function (d) {
    if (!inRange(d.date)) return;
    if (d.type === 'invoice' && !/void|cancel/i.test(d.notes)) { out.invoiced += d.amount; out.invoices.push(d); }
    if (d.type === 'receipt') {
      out.income += d.amount;
      out.payments.push(d);
      if (/venmo/i.test(d.notes)) {
        var paidFor = String(d.related || '').split(/[,\s]+/).reduce(function (a, n) { return a + (invAmount[n.toUpperCase()] || 0); }, 0);
        if (paidFor > 0 && d.amount > paidFor) out.fees += d.amount - paidFor;
      }
    }
  });
  receiptRows_().filter(business).forEach(function (r) { if (inRange(r.date)) { out.materials += r.amount; out.receipts.push(r); } });
  mileageRows_().filter(business).forEach(function (r) { if (inRange(r.date)) { out.miles += r.miles; out.trips.push(r); } });
  out.mileage = out.miles * (Number(getSetting_('Mileage rate')) || 0.725);
  out.net = out.income - out.fees - out.materials - out.mileage;
  return out;
}

// a rough set-aside: SE tax on 92.35% of profit, income taxes on profit less half the SE tax. rates on Settings.
function taxEstimate_(net) {
  var st = settingsMap_();
  var pct = function (key, d) { var v = st[key]; return (v === '' || v === undefined || isNaN(Number(v)) ? d : Number(v)) / 100; };
  var profit = Math.max(0, net);
  var se = profit * 0.9235 * pct('Set-aside: self-employment %', 15.3);
  var base = Math.max(0, profit - se / 2);
  var e = { se: se, fed: base * pct('Set-aside: federal income %', 12), ny: base * pct('Set-aside: NY State %', 5.5), nyc: base * pct('Set-aside: NYC %', 3.5) };
  e.total = e.se + e.fed + e.ny + e.nyc;
  e.state = e.ny + e.nyc;
  return e;
}

// money taken off: −$46.71
function moneyLess_(n) { return Number(n) ? '\u2212' + money_(Math.abs(n)) : money_(0); }

function niceDay_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMM d, yyyy'); }
function isoDay_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

// period: one of taxPeriods_(). save: file it in Taxes/<year>. returns { file, blob, est, n }
function taxReminderPdf_(period, save) {
  var lastDay = new Date(period.end.getTime() - 86400000);
  var n = taxNumbers_(period.start, period.end);
  var est = taxEstimate_(n.net);
  var ytd = taxNumbers_(new Date(period.year, 0, 1), period.end);
  var ytdEst = taxEstimate_(ytd.net);
  var m = money_;
  var spec = {
    kicker: 'ESTIMATE  \u00b7  NOT TAX ADVICE',
    title: 'Quarterly tax set-aside',
    subtitle: 'Q' + period.q + ' ' + period.year + '  \u00b7  ' + niceDay_(period.start) + ' \u2013 ' + niceDay_(lastDay) + '  \u00b7  due ' + niceDay_(period.due),
    tiles: [['INCOME RECEIVED', m(n.income)], ['MATERIALS', m(n.materials)], ['MILEAGE DEDUCTION', m(n.mileage)],
      ['NET PROFIT', m(n.net)], ['SET ASIDE', m(est.total)], ['PAY BY', niceDay_(period.due)]],
    notes: [
      'Set aside ' + m(est.total) + ': federal ' + m(est.se + est.fed) + ' (self-employment ' + m(est.se) + ' + income ' + m(est.fed) + ') and New York ' + m(est.state) + ' (state ' + m(est.ny) + ' + NYC ' + m(est.nyc) + ').',
      'Rough estimate from the Job Clock sheet using the Set-aside rates on the Settings tab. It is not tax advice: your real tax depends on your whole year and other income. Check with your accountant before you pay. Federal: IRS Direct Pay (Form 1040-ES). New York State and NYC: NY Online Services (IT-2105).'
    ],
    sections: [
      { name: 'ESTIMATE', cols: ['', 'This period', 'Year to date'], widths: [3.6, 1.7, 1.7], align: ['l', 'r', 'r'], rows: [
        ['Income received (client payments)', m(n.income), m(ytd.income)],
        ['Payment fees (Venmo)', moneyLess_(n.fees), moneyLess_(ytd.fees)],
        ['Materials and supplies', moneyLess_(n.materials), moneyLess_(ytd.materials)],
        ['Mileage (' + Math.round(n.miles) + ' mi this period)', moneyLess_(n.mileage), moneyLess_(ytd.mileage)],
        ['__Net profit', m(n.net), m(ytd.net)],
        ['Self-employment tax', m(est.se), m(ytdEst.se)],
        ['Federal income tax', m(est.fed), m(ytdEst.fed)],
        ['NY State income tax', m(est.ny), m(ytdEst.ny)],
        ['NYC income tax', m(est.nyc), m(ytdEst.nyc)],
        ['__Set aside', m(est.total), m(ytdEst.total)]
      ] },
      { name: 'PAYMENTS RECEIVED', cols: ['Date', 'Receipt', 'Client', 'Job', 'Amount'], widths: [1.0, 1.1, 1.7, 2.0, 1.2], align: ['l', 'l', 'l', 'l', 'r'],
        rows: n.payments.map(function (d) { return [isoDay_(asDate_(d.date)), d.number, d.client, d.job, m(d.amount)]; }), empty: 'No payments recorded in this period.' },
      { name: 'MATERIALS AND SUPPLIES', cols: ['Date', 'Vendor', 'Job', 'What', 'Amount'], widths: [1.0, 1.6, 1.6, 1.6, 1.2], align: ['l', 'l', 'l', 'l', 'r'],
        rows: n.receipts.map(function (r) { return [isoDay_(asDate_(r.date)), r.vendor, r.job, r.what || r.notes, m(r.amount)]; }), empty: 'No material receipts in this period.' }
    ],
    footer: 'Estimate only, from the Job Clock sheet. Made ' + niceDay_(new Date()) + '.'
  };
  var assets = brandAssets_();
  var name = period.year + ' Q' + period.q + ' tax set-aside (estimate).pdf';
  var blob = pdfBlob_(lc8ReportPdf_(assets.jsPDF, assets, spec), name);
  var file = null;
  if (save) {
    var folder = taxFolder_(period.year);
    var old = folder.getFilesByName(name);
    while (old.hasNext()) old.next().setTrashed(true);
    file = folder.createFile(blob);
  }
  return { file: file, blob: blob, est: est, n: n, spec: spec };
}

function sendTaxReminder_(period, save, test) {
  var x = taxReminderPdf_(period, save);
  MailApp.sendEmail({
    to: reportEmail_(),
    subject: (test ? '(Test) ' : '') + 'Set aside ' + money_(x.est.total) + ' for Q' + period.q + ' taxes, due ' + niceDay_(period.due),
    htmlBody: '<p>Estimated tax for Q' + period.q + ' ' + period.year + ' is due <b>' + niceDay_(period.due) + '</b>.</p>' +
      '<p>Net profit this period: <b>' + money_(x.n.net) + '</b> (income ' + money_(x.n.income) + ', minus materials, mileage and payment fees).<br>' +
      'Rough set-aside: <b>' + money_(x.est.total) + '</b>: federal ' + money_(x.est.se + x.est.fed) + ', New York ' + money_(x.est.state) + '.</p>' +
      '<p>This is an estimate from your Job Clock sheet, not tax advice. Check with your accountant before you pay.</p>' +
      (x.file ? '<p>Saved in <a href="' + folderUrl_(x.file) + '">Lucky Catalog 8 \u203a Taxes \u203a ' + period.year + '</a>.</p>' : '<p>Test only: nothing was saved.</p>'),
    attachments: [x.blob]
  });
  return x;
}

// year-end packet for the accountant: income, invoices, materials, miles and the mileage deduction. no hours.
function yearEndPdf_(year, save) {
  var start = new Date(year, 0, 1), end = new Date(year + 1, 0, 1);
  var now = new Date();
  var partial = now < end;
  var n = taxNumbers_(start, end);
  var m = money_;
  var rate = Number(getSetting_('Mileage rate')) || 0.725;
  var months = [];
  for (var i = 0; i < 12; i++) {
    var a = new Date(year, i, 1), b = new Date(year, i + 1, 1);
    if (a > now) break;
    var x = taxNumbers_(a, b);
    months.push([Utilities.formatDate(a, Session.getScriptTimeZone(), 'MMMM'), m(x.income), m(x.invoiced), m(x.materials), String(Math.round(x.miles * 10) / 10), m(x.mileage)]);
  }
  months.push(['__Total', m(n.income), m(n.invoiced), m(n.materials), String(Math.round(n.miles * 10) / 10), m(n.mileage)]);
  var byJob = {};
  n.receipts.forEach(function (r) { var k = r.job || 'Shop'; byJob[k] = (byJob[k] || 0) + r.amount; });
  var noReceipt = n.receipts.filter(function (r) { return /no receipt/i.test(r.photo + ' ' + r.notes); }).length;
  var jobsDone = 0;
  var business = businessOnly_();
  var jobs = ss_().getSheetByName(TAB.jobs);
  if (jobs && jobs.getLastRow() > 1) jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
    var d = asDate_(r[J.completed - 1]);
    if (d && d >= start && d < end && business({ job: r[J.job - 1] })) jobsDone++;
  });
  var spec = {
    kicker: partial ? 'YEAR TO DATE  \u00b7  ' + niceDay_(now).toUpperCase() : 'FOR YOUR ACCOUNTANT',
    title: year + ' year-end packet',
    subtitle: 'Jan 1 \u2013 Dec 31, ' + year + '  \u00b7  cash basis (income = payments received)',
    tiles: [['INCOME RECEIVED', m(n.income)], ['INVOICED', m(n.invoiced)], ['MATERIALS', m(n.materials)],
      ['BUSINESS MILES', String(Math.round(n.miles * 10) / 10) + ' mi'], ['MILEAGE DEDUCTION', m(n.mileage)], ['NET PROFIT', m(n.net)]],
    notes: [
      'Net profit = income received ' + m(n.income) + ' \u2212 payment fees ' + m(n.fees) + ' \u2212 materials ' + m(n.materials) + ' \u2212 mileage ' + m(n.mileage) + ' (' + (Math.round(n.miles * 10) / 10) + ' mi at the standard rate of $' + rate + '/mi). Jobs completed: ' + jobsDone + '.',
      n.receipts.length + ' material entries' + (noReceipt ? ', ' + noReceipt + ' logged without a receipt (date, vendor, amount and job written down)' : '') + '. Receipt photos and PDFs are in each job\u2019s Drive folder.'
    ],
    sections: [
      { name: 'BY MONTH', cols: ['Month', 'Income', 'Invoiced', 'Materials', 'Miles', 'Mileage $'], widths: [1.4, 1.15, 1.15, 1.15, 0.85, 1.1], align: ['l', 'r', 'r', 'r', 'r', 'r'], rows: months },
      { name: 'PAYMENTS RECEIVED', cols: ['Date', 'Receipt', 'Client', 'Job', 'Amount'], widths: [1.0, 1.1, 1.7, 2.0, 1.2], align: ['l', 'l', 'l', 'l', 'r'],
        rows: n.payments.map(function (d) { return [isoDay_(asDate_(d.date)), d.number, d.client, d.job, m(d.amount)]; }).concat(n.fees ? [['', '', 'Venmo fees paid', '', moneyLess_(n.fees)]] : []) },
      { name: 'INVOICES ISSUED', cols: ['Date', 'Invoice', 'Client', 'Job', 'Amount'], widths: [1.0, 1.1, 1.7, 2.0, 1.2], align: ['l', 'l', 'l', 'l', 'r'],
        rows: n.invoices.map(function (d) { return [isoDay_(asDate_(d.date)), d.number, d.client, d.job, m(d.amount)]; }) },
      { name: 'MATERIALS AND SUPPLIES BY JOB', cols: ['Job', 'Amount'], widths: [5.8, 1.2], align: ['l', 'r'],
        rows: Object.keys(byJob).sort().map(function (k) { return [k, m(byJob[k])]; }) },
      { name: 'MATERIALS AND SUPPLIES', cols: ['Date', 'Vendor', 'Job', 'What', 'Amount'], widths: [1.0, 1.6, 1.6, 1.6, 1.2], align: ['l', 'l', 'l', 'l', 'r'],
        rows: n.receipts.map(function (r) { return [isoDay_(asDate_(r.date)), r.vendor, r.job, r.what || r.notes, m(r.amount)]; }) },
      { name: 'MILEAGE LOG', cols: ['Date', 'Job', 'Notes', 'Miles'], widths: [1.0, 2.4, 2.7, 0.9], align: ['l', 'l', 'l', 'r'],
        rows: n.trips.map(function (t) { return [isoDay_(asDate_(t.date)), t.job, t.notes, String(t.miles)]; }) }
    ],
    footer: 'From the Job Clock sheet (Documents, Receipts and Mileage tabs). Made ' + niceDay_(now) + '.'
  };
  var assets = brandAssets_();
  var name = year + ' year-end packet' + (partial ? ' (so far)' : '') + '.pdf';
  var blob = pdfBlob_(lc8ReportPdf_(assets.jsPDF, assets, spec), name);
  var file = null;
  if (save) {
    var folder = taxFolder_(year);
    var old = folder.getFilesByName(name);
    while (old.hasNext()) old.next().setTrashed(true);
    file = folder.createFile(blob);
  }
  MailApp.sendEmail({
    to: reportEmail_(),
    subject: (save ? '' : '(Test) ') + year + ' year-end packet' + (partial ? ' (so far)' : ''),
    htmlBody: '<p>Income received <b>' + m(n.income) + '</b> · materials ' + m(n.materials) + ' · ' + (Math.round(n.miles * 10) / 10) + ' business miles (' + m(n.mileage) + ') · net profit <b>' + m(n.net) + '</b>.</p>' +
      '<p>One PDF for your accountant is attached.' + (file ? ' Saved in <a href="' + folderUrl_(file) + '">Lucky Catalog 8 \u203a Taxes \u203a ' + year + '</a>.' : ' Test only: nothing was saved.') + '</p>',
    attachments: [blob]
  });
  return { file: file, blob: blob, n: n };
}

// hourly: the quarterly reminder from 14 days before each due date, and the year-end packet from Jan 2. each once.
function taxChecks_() {
  var done = doneSet_('taxDone');
  var now = new Date();
  var y = now.getFullYear();
  taxPeriods_(y - 1).concat(taxPeriods_(y)).forEach(function (p) {
    var key = p.year + '-Q' + p.q;
    if (done[key.toUpperCase()]) return;
    var from = new Date(p.due.getTime() - 14 * 86400000);
    if (now >= from && now < p.due && now >= p.end) {
      sendTaxReminder_(p, true, false);
      markDone_('taxDone', key);
    }
  });
  if (now.getMonth() === 0 && now.getDate() >= 2 && !done[('year-' + (y - 1)).toUpperCase()]) {
    yearEndPdf_(y - 1, true);
    markDone_('taxDone', 'year-' + (y - 1));
  }
}

// run from the editor: the current quarter so far, emailed to you (nothing saved)
function testTaxReminder() {
  var now = new Date();
  var p = taxPeriods_(now.getFullYear()).filter(function (x) { return now >= x.start && now < x.end; })[0];
  sendTaxReminder_(p, false, true);
}

// run from the editor: this year's packet so far, emailed to you (nothing saved)
function testYearEnd() {
  yearEndPdf_(new Date().getFullYear(), false);
}
