/**
 * Job Clock: receives time logged on the Car Thing into this Google Sheet.
 *
 * Setup (once):
 *   1. In the sheet: Extensions > Apps Script. Paste this file over the sample code and save.
 *   2. Change SYNC_KEY below to a secret word of your own. Save.
 *   3. Pick "setup" in the function menu at the top and click Run. Approve the permissions.
 *   4. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone. Deploy.
 *   5. Copy the web app URL (ends in /exec). In the bridgething phone app, open Job Clock's settings
 *      and paste it as "Sheet script URL", and enter the same SYNC_KEY as "Sync key".
 *
 * Tabs:
 *   Jobs    one row per job. Fill in Job, Client, Billing (Fixed or Hourly), Price or Rate.
 *           Set Status to Done to hide a job from the Car Thing; its history stays.
 *   Log     every timed stint, written by the Car Thing. Don't edit the ID column.
 *   Summary hours per job and task, for writing invoices.
 */

var SYNC_KEY = 'change-me';

var JOBS = 'Jobs';
var LOG = 'Log';
var SUMMARY = 'Summary';
var SHOP = 'Shop';

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var jobs = ss.getSheetByName(JOBS) || ss.insertSheet(JOBS);
  if (jobs.getLastRow() === 0) {
    jobs.appendRow(['Job', 'Client', 'Billing', 'Price', 'Rate', 'Status', 'Hours', 'Amount', 'Effective $/hr', 'Notes']);
    jobs.appendRow(['Example railing', 'Example client', 'Fixed', 250, '', 'Active']);
    jobs.setFrozenRows(1);
    jobs.getRange('A1:J1').setFontWeight('bold');
    var billing = SpreadsheetApp.newDataValidation().requireValueInList(['Fixed', 'Hourly'], true).build();
    jobs.getRange('C2:C1000').setDataValidation(billing);
    var status = SpreadsheetApp.newDataValidation().requireValueInList(['Active', 'Done'], true).build();
    jobs.getRange('F2:F1000').setDataValidation(status);
    jobs.getRange('G2').setFormula(
      '=ARRAYFORMULA(IF(A2:A="", "", ROUND(SUMIF(Log!B:B, A2:A, Log!E:E) / 3600, 2)))'
    );
    jobs.getRange('H2').setFormula(
      '=ARRAYFORMULA(IF(A2:A="", "", IF(C2:C="Fixed", D2:D, G2:G * E2:E)))'
    );
    jobs.getRange('I2').setFormula(
      '=ARRAYFORMULA(IF((A2:A="") + (N(G2:G)=0), "", ROUND(H2:H / G2:G, 2)))'
    );
    jobs.getRange('D2:D').setNumberFormat('$#,##0.00');
    jobs.getRange('E2:E').setNumberFormat('$#,##0.00');
    jobs.getRange('H2:I').setNumberFormat('$#,##0.00');
  }

  var log = ss.getSheetByName(LOG) || ss.insertSheet(LOG);
  if (log.getLastRow() === 0) {
    log.appendRow(['Date', 'Job', 'Task', 'Hours', 'Seconds', 'Type', 'ID', 'Logged at']);
    log.setFrozenRows(1);
    log.getRange('A1:H1').setFontWeight('bold');
  }

  var summary = ss.getSheetByName(SUMMARY) || ss.insertSheet(SUMMARY);
  if (summary.getLastRow() === 0) {
    summary.getRange('A1').setValue('Hours per job and task (Shop is not billed)');
    summary.getRange('A1').setFontWeight('bold');
    summary.getRange('A3').setFormula(
      "=IFERROR(QUERY(Log!A:F, \"select B, sum(D) where B is not null group by B pivot C label B 'Job'\", 1), \"No time logged yet\")"
    );
  }

  var first = ss.getSheets()[0];
  if (first.getName() !== JOBS && first.getLastRow() === 0 && ss.getSheets().length > 3) ss.deleteSheet(first);
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.token !== SYNC_KEY) return reply({ ok: false, error: 'wrong sync key' });
  return reply({ ok: true, jobs: activeJobs() });
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply({ ok: false, error: 'bad request' });
  }
  if (body.token !== SYNC_KEY) return reply({ ok: false, error: 'wrong sync key' });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG);
    if (!log) return reply({ ok: false, error: 'run setup in the Apps Script first' });

    // ids already written, so a retried sync never double-logs
    var seen = {};
    var last = log.getLastRow();
    if (last > 1) {
      log.getRange(2, 7, last - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
    }

    var received = [];
    var rows = [];
    (body.entries || []).forEach(function (en) {
      if (!en || !en.id) return;
      received.push(en.id);
      if (seen[en.id]) return;
      seen[en.id] = true;
      rows.push([
        en.date,
        en.job,
        en.task,
        Math.round((en.seconds / 3600) * 100) / 100,
        en.seconds,
        en.kind === 'shop' ? 'Shop (not billed)' : 'Job',
        en.id,
        en.loggedAt,
      ]);
    });
    if (rows.length) log.getRange(log.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    return reply({ ok: true, received: received, jobs: activeJobs() });
  } finally {
    lock.releaseLock();
  }
}

function activeJobs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var jobs = ss.getSheetByName(JOBS);
  var log = ss.getSheetByName(LOG);
  var totals = {};
  if (log && log.getLastRow() > 1) {
    log.getRange(2, 2, log.getLastRow() - 1, 4).getValues().forEach(function (r) {
      var name = String(r[0]);
      totals[name] = (totals[name] || 0) + Number(r[3] || 0);
    });
  }
  var out = [];
  if (jobs && jobs.getLastRow() > 1) {
    jobs.getRange(2, 1, jobs.getLastRow() - 1, 6).getValues().forEach(function (r) {
      var name = String(r[0]).trim();
      if (!name || name === SHOP) return;
      if (String(r[5]).trim().toLowerCase() === 'done') return;
      out.push({ name: name, totalSeconds: totals[name] || 0 });
    });
  }
  return out;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
