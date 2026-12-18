/**
 * Job Clock sheet script for Lucky Catalog 8.
 *
 * What it does:
 *   - receives time logged on the Car Thing (and jobs you add there) into the Log and Jobs tabs
 *   - keeps a receipt form for material receipts, with a yes/no for adding them to the invoice
 *   - Sunday 7pm: weekly report (Monday to Sunday) emailed to you and written to the Weekly tab
 *   - Monday 7am: draft invoices (Google Doc + PDF) for every job marked Done and not invoiced yet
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
 * After changing this code later: Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy.
 * That keeps the same URL, so nothing changes on the Car Thing.
 */

var SYNC_KEY = 'change-me';

var TAB = { jobs: 'Jobs', log: 'Log', receipts: 'Receipts', weekly: 'Weekly', weeks: 'Weeks', settings: 'Settings' };
var SHOP = 'Shop';

// Jobs tab columns (1-based)
var J = { job: 1, client: 2, email: 3, address: 4, price: 5, status: 6, completed: 7, hours: 8, materials: 9, rate: 10, invoice: 11, notes: 12 };
var JOB_HEADERS = ['Job', 'Client', 'Client email', 'Client address', 'Price', 'Status', 'Completed', 'Hours', 'Materials (in price)', 'Effective $/hr', 'Invoice', 'Notes'];

// Receipts tab columns (1-based)
var R = { date: 1, job: 2, vendor: 3, amount: 4, bill: 5, photo: 6, fileId: 7, notes: 8 };
var RECEIPT_HEADERS = ['Date', 'Job', 'Vendor', 'Amount', 'Add to invoice?', 'Photo', 'File ID', 'Notes'];

var Q = { job: 'Job', vendor: 'Vendor', amount: 'Amount', bill: 'Add to invoice?', notes: 'Notes', photo: 'Receipt photo' };

var SETTINGS_DEFAULTS = [
  ['Business name', 'Lucky Catalog 8'],
  ['Address line 1', ''],
  ['Address line 2', ''],
  ['Email', ''],
  ['Phone', ''],
  ['Payment instructions', ''],
  ['Payment terms', 'Due on receipt'],
  ['Invoice prefix', 'LC8-'],
  ['Next invoice number', 1001],
  ['Report email', ''],
  ['Receipt form', ''],
  ['Receipt form id', ''],
];

// ---------- setup ----------

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());

  var jobs = tab_(TAB.jobs, JOB_HEADERS);
  var status = SpreadsheetApp.newDataValidation().requireValueInList(['Active', 'Done'], true).build();
  jobs.getRange(2, J.status, 999, 1).setDataValidation(status);
  jobs.getRange(2, J.price, 999, 1).setNumberFormat('$#,##0.00');
  jobs.getRange(2, J.materials, 999, 2).setNumberFormat('$#,##0.00');
  jobs.getRange(2, J.completed, 999, 1).setNumberFormat('yyyy-mm-dd');

  var log = tab_(TAB.log, ['Date', 'Job', 'Task', 'Hours', 'Seconds', 'Type', 'ID', 'Logged at']);
  log.getRange('A2:A').setNumberFormat('yyyy-mm-dd');

  var receipts = tab_(TAB.receipts, RECEIPT_HEADERS);
  receipts.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  receipts.getRange('D2:D').setNumberFormat('$#,##0.00');

  tab_(TAB.weekly, ['Run the weekly report from the Apps Script, or wait for Sunday evening.']);
  tab_(TAB.weeks, ['Week starting', 'Total hours', 'Job hours', 'Shop hours', 'Materials spent', 'Jobs completed', 'Completed job revenue']);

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

function tab_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('sundayReport').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(19).create();
  ScriptApp.newTrigger('mondayInvoices').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
  ScriptApp.newTrigger('onReceipt').forSpreadsheet(ss).onFormSubmit().create();
}

// ---------- settings ----------

function settingsMap_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.settings);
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
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.settings);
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
  return reply_({ ok: true, jobs: activeJobs_() });
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply_({ ok: false, error: 'bad request' });
  }
  if (body.token !== SYNC_KEY) return reply_({ ok: false, error: 'wrong sync key' });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var log = ss.getSheetByName(TAB.log);
    var jobs = ss.getSheetByName(TAB.jobs);
    if (!log || !jobs) return reply_({ ok: false, error: 'run setup in the Apps Script first' });

    var added = addJobs_(jobs, body.newJobs || []);
    var received = logEntries_(log, body.entries || []);
    var finished = markJobsDone_(jobs, body.doneJobs || []);
    var removed = deleteJobs_(jobs, log, body.deleteJobs || []);
    if (received.length || added || finished || removed) updateJobStats_();
    if (added || finished || removed) refreshJobChoices_();

    return reply_({ ok: true, received: received, jobs: activeJobs_() });
  } finally {
    lock.releaseLock();
  }
}

function addJobs_(jobs, names) {
  var existing = {};
  jobNames_(jobs).forEach(function (n) { existing[n.toLowerCase()] = true; });
  var added = 0;
  names.forEach(function (raw) {
    var name = String(raw || '').trim();
    if (!name || name === SHOP || existing[name.toLowerCase()]) return;
    existing[name.toLowerCase()] = true;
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
  names.forEach(function (n) { want[String(n).trim().toLowerCase()] = true; });
  var n = jobs.getLastRow() - 1;
  var data = jobs.getRange(2, 1, n, JOB_HEADERS.length).getValues();
  var count = 0;
  data.forEach(function (r, i) {
    if (!want[String(r[J.job - 1]).trim().toLowerCase()]) return;
    if (String(r[J.status - 1]).toLowerCase() !== 'done') jobs.getRange(i + 2, J.status).setValue('Done');
    if (!r[J.completed - 1]) jobs.getRange(i + 2, J.completed).setValue(new Date());
    count++;
  });
  return count;
}

// deleted on the Car Thing: the job row and every hour logged against it are removed. receipts stay.
function deleteJobs_(jobs, log, names) {
  if (!names.length) return 0;
  var gone = {};
  names.forEach(function (n) { gone[String(n).trim().toLowerCase()] = true; });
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
      en.job,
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
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var jobs = ss.getSheetByName(TAB.jobs);
  var totals = secondsByJob_();
  var out = [];
  if (jobs && jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues().forEach(function (r) {
      var name = String(r[J.job - 1]).trim();
      if (!name || name === SHOP) return;
      if (String(r[J.status - 1]).trim().toLowerCase() === 'done') return;
      out.push({ name: name, totalSeconds: totals[name] || 0 });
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
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.log);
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
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.receipts);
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
    };
  });
}

// hours, materials kept inside the price, and effective $/hr, written as values so they never break.
function updateJobStats_() {
  var jobs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.jobs);
  if (!jobs || jobs.getLastRow() < 2) return;
  var n = jobs.getLastRow() - 1;
  var data = jobs.getRange(2, 1, n, JOB_HEADERS.length).getValues();
  var secs = secondsByJob_();
  var inPrice = {};
  receiptRows_().forEach(function (r) { if (!r.bill) inPrice[r.job] = (inPrice[r.job] || 0) + r.amount; });

  var out = data.map(function (r) {
    var name = String(r[J.job - 1]).trim();
    if (!name) return ['', '', ''];
    var hours = Math.round(((secs[name] || 0) / 3600) * 100) / 100;
    var mats = inPrice[name] || 0;
    var price = Number(r[J.price - 1]) || 0;
    var rate = hours > 0 && price > 0 ? Math.round(((price - mats) / hours) * 100) / 100 : '';
    return [hours, mats || '', rate];
  });
  jobs.getRange(2, J.hours, n, 3).setValues(out);
}

// marking a job Done stamps its completion date; switching back clears it.
function onEdit(e) {
  var sheet = e.range.getSheet();
  if (sheet.getName() !== TAB.jobs || e.range.getColumn() !== J.status || e.range.getRow() < 2) return;
  var completed = sheet.getRange(e.range.getRow(), J.completed);
  if (String(e.value).toLowerCase() === 'done') {
    if (!completed.getValue()) completed.setValue(new Date());
  } else {
    completed.clearContent();
  }
}

function hourly() {
  updateJobStats_();
  refreshJobChoices_();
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
    form.setDestination(FormApp.DestinationType.SPREADSHEET, SpreadsheetApp.getActiveSpreadsheet().getId());
    setSetting_('Receipt form id', form.getId());
    setSetting_('Receipt form', form.getPublishedUrl());
  }
  refreshJobChoices_();
  return form;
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
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.receipts);
  sheet.appendRow([
    new Date(),
    first(Q.job),
    first(Q.vendor),
    Number(first(Q.amount)) || 0,
    first(Q.bill) || 'No',
    photo,
    match ? match[0] : '',
    first(Q.notes),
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
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.log);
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
  var jobsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.jobs);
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
  var weekly = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.weekly);
  weekly.clear();
  weekly.getRange(1, 1, rows.length, 2).setValues(rows);
  weekly.getRange(1, 1).setFontWeight('bold').setFontSize(14);
  weekly.setColumnWidth(1, 240);
  weekly.setColumnWidth(2, 640);

  var revenue = done.reduce(function (a, d) { return a + d.price; }, 0);
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.weeks)
    .appendRow([week.start, h(jobSecs + shopSecs), h(jobSecs), h(shopSecs), mats, done.length, revenue]);

  var html = '<h2>Week of ' + label + '</h2>' +
    '<p><b>' + h(jobSecs + shopSecs) + 'h</b> total: ' + h(jobSecs) + 'h on jobs, ' + h(shopSecs) + 'h shop. Materials ' + money(mats) + '.</p>' +
    '<table cellpadding="4">' + rows.slice(7).map(function (r) {
      return '<tr><td><b>' + escape_(String(r[0])) + '</b></td><td>' + escape_(String(r[1])) + '</td></tr>';
    }).join('') + '</table>' +
    '<p><a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Open the sheet</a></p>';
  MailApp.sendEmail({ to: reportEmail_(), subject: getSetting_('Business name') + ' · week of ' + label, htmlBody: html });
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

// ---------- monday invoice drafts ----------

function mondayInvoices() {
  updateJobStats_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var jobs = ss.getSheetByName(TAB.jobs);
  if (jobs.getLastRow() < 2) return;
  var data = jobs.getRange(2, 1, jobs.getLastRow() - 1, JOB_HEADERS.length).getValues();
  var settings = settingsMap_();
  var receipts = receiptRows_();
  var tz = Session.getScriptTimeZone();
  var made = [];
  var folder = null;

  data.forEach(function (r, i) {
    var name = String(r[J.job - 1]).trim();
    if (!name || String(r[J.status - 1]).toLowerCase() !== 'done' || r[J.invoice - 1]) return;
    if (!folder) folder = invoiceFolder_(settings);

    var number = String(settings['Invoice prefix'] || '') + String(settings['Next invoice number'] || 1001);
    settings['Next invoice number'] = Number(settings['Next invoice number'] || 1001) + 1;
    setSetting_('Next invoice number', settings['Next invoice number']);

    var billed = receipts.filter(function (x) { return x.job === name && x.bill; });
    var doc = buildInvoice_(settings, number, r, billed, tz);
    var file = DriveApp.getFileById(doc.getId());
    file.moveTo(folder);
    var pdf = folder.createFile(file.getAs('application/pdf')).setName(doc.getName() + '.pdf');

    jobs.getRange(i + 2, J.invoice).setFormula('=HYPERLINK("' + doc.getUrl() + '","' + number + '")');
    made.push({ name: name, number: number, doc: doc.getUrl(), pdf: pdf.getUrl() });
  });

  if (!made.length) return;
  var html = '<h2>Invoice drafts ready to review</h2><ul>' + made.map(function (m) {
    return '<li><b>' + escape_(m.number) + '</b> · ' + escape_(m.name) + ' · <a href="' + m.doc + '">edit doc</a> · <a href="' + m.pdf + '">PDF</a></li>';
  }).join('') + '</ul><p>Nothing has been sent to clients. If you edit a doc, download a fresh PDF with File &gt; Download &gt; PDF.</p>';
  MailApp.sendEmail({ to: reportEmail_(), subject: made.length + ' invoice draft' + (made.length > 1 ? 's' : '') + ' ready', htmlBody: html });
}

function invoiceFolder_(settings) {
  var rootName = String(settings['Business name'] || 'Lucky Catalog 8');
  var root = child_(DriveApp.getRootFolder(), rootName);
  var invoices = child_(root, 'Invoices');
  var week = weekRange_(new Date(Date.now() - 24 * 3600 * 1000));
  return child_(invoices, 'Week of ' + Utilities.formatDate(week.start, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
}

function child_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function buildInvoice_(s, number, job, billed, tz) {
  var name = String(job[J.job - 1]);
  var price = Number(job[J.price - 1]) || 0;
  var doc = DocumentApp.create(number + ' ' + name);
  var body = doc.getBody();
  body.setMarginTop(54).setMarginBottom(54).setMarginLeft(60).setMarginRight(60);
  var money = function (n) { return '$' + (Math.round(n * 100) / 100).toFixed(2); };

  var head = body.getChild(0).asParagraph();
  head.setText(String(s['Business name'] || 'Lucky Catalog 8'));
  head.setHeading(DocumentApp.ParagraphHeading.TITLE);
  [s['Address line 1'], s['Address line 2'], s['Email'], s['Phone']].forEach(function (line) {
    if (line) body.appendParagraph(String(line));
  });

  body.appendParagraph('Invoice').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Invoice ' + number);
  body.appendParagraph('Date ' + Utilities.formatDate(new Date(), tz, 'MMMM d, yyyy'));
  if (s['Payment terms']) body.appendParagraph(String(s['Payment terms']));

  body.appendParagraph('Bill to').setHeading(DocumentApp.ParagraphHeading.HEADING3);
  [job[J.client - 1], job[J.address - 1], job[J.email - 1]].forEach(function (line) {
    if (line) body.appendParagraph(String(line));
  });
  if (!job[J.client - 1]) body.appendParagraph('[Client name]');

  var rows = [['Description', 'Amount'], [name, money(price)]];
  var total = price;
  billed.forEach(function (b) {
    rows.push(['Materials: ' + (b.vendor || 'receipt') + (b.notes ? ' (' + b.notes + ')' : ''), money(b.amount)]);
    total += b.amount;
  });
  rows.push(['Total', money(total)]);
  var table = body.appendTable(rows);
  table.getRow(0).editAsText().setBold(true);
  table.getRow(rows.length - 1).editAsText().setBold(true);
  table.setColumnWidth(1, 120);

  if (s['Payment instructions']) {
    body.appendParagraph('Payment').setHeading(DocumentApp.ParagraphHeading.HEADING3);
    body.appendParagraph(String(s['Payment instructions']));
  }
  body.appendParagraph('Thank you.');

  var photos = billed.filter(function (b) { return b.fileId; });
  if (photos.length) {
    body.appendPageBreak();
    body.appendParagraph('Receipts').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    photos.forEach(function (b) {
      try {
        var img = body.appendImage(DriveApp.getFileById(b.fileId).getBlob());
        var w = img.getWidth();
        if (w > 460) img.setHeight(Math.round(img.getHeight() * (460 / w))).setWidth(460);
        body.appendParagraph((b.vendor || 'Receipt') + ' · ' + money(b.amount));
      } catch (err) {
        body.appendParagraph('Receipt image could not be attached: ' + (b.photo || b.fileId));
      }
    });
  }

  doc.saveAndClose();
  return doc;
}

// ---------- helpers ----------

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

function reportEmail_() {
  return String(getSetting_('Report email') || Session.getEffectiveUser().getEmail());
}

function escape_(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
