/**
 * LEGO Open Parcel Report – daily automation
 *
 * Every Singapore working day (Mon–Fri, not a Singapore public holiday) this script:
 *   1. Pulls LEGO's open parcels from Redash
 *        - SG parcels: saved query 3182 "Commercial shipper health monitor" (Global Shipper ID 9418100)
 *        - MY parcels: a read-only ad-hoc SQL on Core (SG) for LEGO orders going to Malaysia
 *   2. Builds the "LEGO Open Parcels <d Mon yyyy>" workbook (Summary + Open Parcels tabs),
 *      saves it as a Google Sheet in the Drive folder (an Excel copy is made only for the email)
 *   3. Emails "LEGO Open Parcel Update as at <d Mon yyyy>" to the recipients with an Excel copy attached, before 9am
 *   4. Posts a Google Chat message to tell you it's done (or that it failed)
 *
 * With SEND_EMAIL_DIRECTLY on, the email goes straight to the client. Set it to false to get a Gmail draft instead.
 * Nothing is saved or changed in Redash: the script only runs queries.
 *
 * One-time setup: see README.md (set REDASH_API_KEY, optionally GCHAT_WEBHOOK_URL, then run setupDailyTrigger).
 */

// ─────────────────────────────── Settings ───────────────────────────────
var CONFIG = {
  REDASH_BASE_URL: 'https://redash-sg.ninjavan.co',
  REDASH_QUERY_ID: 3182,            // Commercial shipper health monitor
  REDASH_DATA_SOURCE_ID: 1,         // Core (SG)
  LEGO_SHIPPER_ID: '9418100',       // MAERSK LEGO

  // Drive folder the files are saved in.
  FOLDER_ID: '1oYFlgxdDrY0KcI0SrVJTpN3ZiGDrxY_j',
  DAY_SUBFOLDER_FORMAT: '',          // e.g. 'd MMM yyyy' to save into a sub-folder per day

  TIME_ZONE: 'Asia/Singapore',
  RUN_HOUR: 8,                        // starts around 8:00-8:15 SGT so the email is out before 9am
  RUN_MINUTE: 0,

  // Client email recipients (from the work instructions, LEGO row). Edit here when Maersk asks for changes.
  EMAIL_TO: 'jenny.ho@lns.maersk.com',
  EMAIL_CC: [
    'w.w.tan@lns.maersk.com',
    'MCLSG_LEGO_Ecom@lns.maersk.com',
    'sg-commercial-accmgmt@ninjavan.co'
  ].join(','),
  SEND_EMAIL_DIRECTLY: true,          // false = create a Gmail draft for you to check and send
  GREETING_NAME: 'Jenny',

  // SLA in calendar days from pickup
  SLA_DAYS: { 'SG Delivery': 3, 'SG Return': 3, 'West Malaysia': 6, 'East Malaysia': 9 },

  // Last-scan hub codes -> names shown to the client
  HUB_NAMES: { PDS: 'Pandan', YSN: 'Yishun' },

  // Singapore public holidays come from Google's "Holidays in Singapore" calendar.
  SG_HOLIDAY_CALENDAR_ID: 'en.singapore#holiday@group.v.calendar.google.com',
  // Add any extra non-working days here as 'yyyy-MM-dd' (e.g. company off days).
  EXTRA_NON_WORKING_DAYS: [],

  BRAND_RED: '#C8102E'
};

// Malaysia parcels: LEGO orders addressed to Malaysia that are still open in the SG system.
// "Transferred to 3PL" = handed over to Malaysia. Read-only SELECT, never saved in Redash.
var MY_SQL =
  "select o.tracking_id, o.to_postcode, o.granular_status,\n" +
  "  date(min(ibs.created_at) + interval 8 hour) as pickup_date\n" +
  "from orders o\n" +
  "left join inbound_scans ibs on ibs.order_id = o.id and ibs.type in (1,2)\n" +
  "where o.global_shipper_id = {{SHIPPER}}\n" +
  "  and o.to_country = 'MY'\n" +
  "  and o.granular_status in ('Transferred to 3PL','Arrived at Sorting Hub','En-route to Sorting Hub','On Hold','On Vehicle for Delivery')\n" +
  "  and o.created_at > now() - interval 60 day\n" +
  "group by 1,2,3";

// ─────────────────────────────── Entry points ───────────────────────────────

/** Run by the daily trigger. Skips weekends and Singapore public holidays. */
function dailyRun() {
  var now = new Date();
  if (!isSgWorkingDay_(now)) {
    Logger.log('Not a Singapore working day, skipping: ' + fmt_(now, 'EEE d MMM yyyy'));
    return;
  }
  runReport();
}

/** Builds the report right now, whatever the day, and SENDS it to the client. Use for a re-run. */
function runReport() {
  runReport_(false);
}

/**
 * TEST: does everything the 8am run does (Redash, sheet, email, alert), but the email goes
 * only to you, with "[TEST]" in the subject. The sheet is kept in the folder, same as the real run.
 * Nobody at Maersk receives anything.
 */
function testSendToMe() {
  runReport_(true);
  checkSchedule();
}

/** Logs whether tomorrow is a working day and whether the 8am trigger is set up. */
function checkSchedule() {
  var tomorrow = new Date(Date.now() + 864e5);
  var holiday = getSgPublicHolidayName_(tomorrow);
  var triggers = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'dailyRun'; });
  Logger.log('Tomorrow (' + fmt_(tomorrow, 'EEE d MMM yyyy') + '): ' +
    (isSgWorkingDay_(tomorrow) ? 'working day – the report WILL be sent around ' + CONFIG.RUN_HOUR + 'am.'
      : 'NOT a working day' + (holiday ? ' (' + holiday + ')' : '') + ' – nothing will be sent.'));
  Logger.log(triggers.length ? 'Daily trigger: set up.' : 'Daily trigger: MISSING – run setupDailyTrigger.');
}

function runReport_(testOnly) {
  var asAt = new Date();
  try {
    var data = pullFromRedash_();
    var report = buildReport_(data.sg, data.my, asAt);
    var files = writeWorkbook_(report, asAt);
    var draft = createDraft_(report, asAt, files.xlsxBlob, testOnly);
    notifyChat_((testOnly ? '[TEST – sent only to you] ' : '') + successMessage_(report, asAt, files, draft));
  } catch (e) {
    notifyChat_('❌ LEGO open parcel report failed (' + fmt_(asAt, 'd MMM yyyy, h:mm a') + '): ' +
      e.message + '\nRun runReport() in Apps Script to retry.');
    throw e;
  }
}

/** Creates the daily trigger. Run once. */
function setupDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyRun') ScriptApp.deleteTrigger(t);
  });
  // Google runs daily triggers within about 15 minutes of the set time, so this starts around 8:00-8:15.
  ScriptApp.newTrigger('dailyRun').timeBased().everyDays(1).atHour(CONFIG.RUN_HOUR).nearMinute(CONFIG.RUN_MINUTE)
    .inTimezone(CONFIG.TIME_ZONE).create();
  Logger.log('Daily trigger set for about ' + CONFIG.RUN_HOUR + ':' + ('0' + CONFIG.RUN_MINUTE).slice(-2) + ' ' + CONFIG.TIME_ZONE);
}

/** Sends a test message to Google Chat so you can check the webhook. */
function testChatAlert() {
  notifyChat_('👋 Test from the LEGO open parcel report script.');
}

// ─────────────────────────────── Working days ───────────────────────────────

function isSgWorkingDay_(date) {
  var dow = Number(fmt_(date, 'u')); // 1 = Mon … 7 = Sun
  if (dow > 5) return false;
  var key = fmt_(date, 'yyyy-MM-dd');
  if (CONFIG.EXTRA_NON_WORKING_DAYS.indexOf(key) >= 0) return false;
  return getSgPublicHolidayName_(date) === null;
}

/** Returns the holiday name if the date is a Singapore public holiday, otherwise null. */
function getSgPublicHolidayName_(date) {
  var cal = CalendarApp.getCalendarById(CONFIG.SG_HOLIDAY_CALENDAR_ID);
  if (!cal) cal = CalendarApp.subscribeToCalendar(CONFIG.SG_HOLIDAY_CALENDAR_ID, { hidden: true });
  var events = cal.getEventsForDay(date);
  for (var i = 0; i < events.length; i++) {
    var desc = (events[i].getDescription() || '').toLowerCase();
    // Google marks observances (e.g. Christmas Eve) separately; only public holidays count.
    if (desc.indexOf('observance') === -1) return events[i].getTitle();
  }
  return null;
}

// ─────────────────────────────── Redash ───────────────────────────────

function pullFromRedash_() {
  var sgRows = redashRunSavedQuery_(CONFIG.REDASH_QUERY_ID, { 'Global Shipper ID': CONFIG.LEGO_SHIPPER_ID })
    .filter(function (r) { return String(r.global_shipper_id) === CONFIG.LEGO_SHIPPER_ID; });
  var myRows = redashRunAdhoc_(MY_SQL.replace('{{SHIPPER}}', CONFIG.LEGO_SHIPPER_ID), CONFIG.REDASH_DATA_SOURCE_ID);
  return { sg: sgRows, my: myRows };
}

function redashKey_() {
  var key = PropertiesService.getScriptProperties().getProperty('REDASH_API_KEY');
  if (!key) throw new Error('Script property REDASH_API_KEY is not set (see README).');
  return key;
}

function redashFetch_(method, path, body) {
  var opts = {
    method: method,
    headers: { Authorization: 'Key ' + redashKey_() },
    muteHttpExceptions: true
  };
  if (body) { opts.contentType = 'application/json'; opts.payload = JSON.stringify(body); }
  var res = UrlFetchApp.fetch(CONFIG.REDASH_BASE_URL + path, opts);
  if (res.getResponseCode() >= 300) {
    throw new Error('Redash ' + method + ' ' + path + ' returned ' + res.getResponseCode() + ': ' +
      res.getContentText().slice(0, 300));
  }
  return JSON.parse(res.getContentText());
}

function redashRunSavedQuery_(queryId, params) {
  var res = redashFetch_('post', '/api/queries/' + queryId + '/results', { parameters: params, max_age: 0 });
  return redashResultRows_(res);
}

function redashRunAdhoc_(sql, dataSourceId) {
  var res = redashFetch_('post', '/api/query_results', { query: sql, data_source_id: dataSourceId, max_age: 0 });
  return redashResultRows_(res);
}

/** Waits for a Redash job (up to ~5 minutes) and returns the rows. */
function redashResultRows_(res) {
  if (res.query_result) return res.query_result.data.rows;
  var jobId = res.job.id;
  for (var i = 0; i < 100; i++) {
    var job = redashFetch_('get', '/api/jobs/' + jobId).job;
    if (job.status === 3) return redashFetch_('get', '/api/query_results/' + job.query_result_id).query_result.data.rows;
    if (job.status === 4 || job.status === 5) throw new Error('Redash query failed: ' + job.error);
    Utilities.sleep(3000);
  }
  throw new Error('Redash query took longer than 5 minutes.');
}

// ─────────────────────────────── Report logic ───────────────────────────────

var STATUS_MAP = {
  'En-route to Sorting Hub': 'In transit to sorting hub',
  'Arrived at Sorting Hub': 'At sorting hub',
  'On Vehicle for Delivery': 'Out for delivery',
  'On Hold': 'On hold',
  'Pending Pickup': 'Awaiting pickup'
};
var OK_REMARKS = ['On track', 'Delivery attempt in progress',
  'Arrived in Malaysia, scheduled for delivery', 'Scheduled for delivery today'];

/** East Malaysia = postcode starting 87–91 or 93–98 (Labuan, Sabah, Sarawak). */
function myRegion_(postcode) {
  var p = parseInt(String(postcode || '').trim().slice(0, 2), 10);
  if ((p >= 87 && p <= 91) || (p >= 93 && p <= 98)) return 'East Malaysia';
  return 'West Malaysia';
}

/** Query 3182 can return the same parcel more than once (one row per ticket detail). Keep one row each. */
function dedupe_(rows) {
  var seen = {};
  return rows.filter(function (r) {
    if (seen[r.tracking_id]) return false;
    seen[r.tracking_id] = true;
    return true;
  });
}

/** 1139 -> "1,139" */
function num_(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

function parseDay_(s) {
  if (!s) return null;
  var m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}
function addDays_(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function dayDiff_(a, b) { return Math.round((Date.UTC(a.getFullYear(), a.getMonth(), a.getDate()) - Date.UTC(b.getFullYear(), b.getMonth(), b.getDate())) / 864e5); }

/**
 * Turns the raw Redash rows into one row per open parcel with client-friendly status and remarks,
 * plus the SLA status and at-risk flag used in the email. Pure function (no Google services).
 */
function buildReport_(sgRaw, myRaw, asAt) {
  var today = new Date(asAt.getFullYear(), asAt.getMonth(), asAt.getDate());
  var myIds = {};
  myRaw.forEach(function (r) { myIds[r.tracking_id] = true; });
  var parcels = [];

  dedupe_(sgRaw).forEach(function (r) {
    if (myIds[r.tracking_id]) return; // Malaysia parcel still in SG – handled below
    var service = /RETURN/i.test(r.service_type || '') ? 'SG Return' : 'SG Delivery';
    var pickup = parseDay_(r.first_scan_date) || today;
    var p = {
      trackingId: r.tracking_id, service: service, region: '', pickup: pickup,
      status: STATUS_MAP[r.granular_status] || r.granular_status,
      slaDays: CONFIG.SLA_DAYS[service],
      hub: CONFIG.HUB_NAMES[r.last_scan_station] || r.last_scan_station || '',
      rts: Number(r.rts_flag) === 1,
      failReason: r.last_forward_delivery_attempt_failure_reason || ''
    };
    finishParcel_(p, today);
    parcels.push(p);
  });

  myRaw.forEach(function (r) {
    var region = myRegion_(r.to_postcode);
    var pickup = parseDay_(r.pickup_date) || today;
    var transferred = r.granular_status === 'Transferred to 3PL';
    var p = {
      trackingId: r.tracking_id, service: 'MY Delivery', region: region, pickup: pickup,
      status: transferred ? 'In transit to Malaysia' : 'Awaiting dispatch to Malaysia',
      slaDays: CONFIG.SLA_DAYS[region],
      hub: transferred ? '' : (CONFIG.HUB_NAMES[r.last_scan_station] || ''),
      rts: false, failReason: ''
    };
    finishParcel_(p, today);
    parcels.push(p);
  });

  parcels.sort(function (a, b) {
    return (a.pickup - b.pickup) || (a.service < b.service ? -1 : a.service > b.service ? 1 : 0) ||
      (a.trackingId < b.trackingId ? -1 : 1);
  });
  return { parcels: parcels, today: today };
}

function finishParcel_(p, today) {
  p.slaDue = addDays_(p.pickup, p.slaDays);
  p.daysToDue = dayDiff_(p.slaDue, today);
  p.slaStatus = p.daysToDue < 0 ? 'Past SLA' : (p.daysToDue === 0 ? 'Due today' : 'Within SLA');
  p.addressIssue = /address/i.test(p.failReason);

  // Client-facing remark: never mention PETS, 3PL, status codes or scan types.
  if (p.rts) p.remarks = 'Being returned to your warehouse';
  else if (p.addressIssue) p.remarks = 'Address issue, please review';
  else if (p.status === 'On hold') p.remarks = 'Being traced at our hub';
  else if (p.status === 'Out for delivery') p.remarks = 'Delivery attempt in progress';
  else if (p.service === 'MY Delivery' && p.slaStatus === 'Past SLA') p.remarks = 'Status under review with our cross-border team';
  else if (p.failReason) p.remarks = 'Delivery rescheduled, prioritised';
  else if (p.status === 'At sorting hub' && p.slaStatus === 'Past SLA') p.remarks = 'Delayed by backlog, prioritised for delivery';
  else if (p.status === 'At sorting hub' && p.slaStatus === 'Due today') p.remarks = 'Scheduled for delivery today';
  else p.remarks = 'On track';

  // Same rule as the "Breach Risk" column formula.
  var d = p.daysToDue, s = p.status;
  p.atRisk = p.slaStatus !== 'Past SLA' && (
    (d === 0 && s !== 'Out for delivery') ||
    (d <= 1 && ['In transit to sorting hub', 'On hold', 'Awaiting pickup'].indexOf(s) >= 0) ||
    (p.service === 'MY Delivery' && d <= 2 && ['In transit to Malaysia', 'Awaiting dispatch to Malaysia'].indexOf(s) >= 0) ||
    OK_REMARKS.indexOf(p.remarks) === -1);
}

// ─────────────────────────────── Workbook ───────────────────────────────

var BREACH_FORMULA =
  '=IF(J{r}="Past SLA","",IF(OR(AND(H{r}-INT(AsAt)=0,E{r}<>"Out for delivery"),' +
  'AND(H{r}-INT(AsAt)<=1,OR(E{r}="In transit to sorting hub",E{r}="On hold",E{r}="Awaiting pickup")),' +
  'AND(B{r}="MY Delivery",H{r}-INT(AsAt)<=2,OR(E{r}="In transit to Malaysia",E{r}="Awaiting dispatch to Malaysia")),' +
  'AND(F{r}<>"On track",F{r}<>"Delivery attempt in progress",F{r}<>"Arrived in Malaysia, scheduled for delivery",' +
  'F{r}<>"Scheduled for delivery today")),"At risk",""))';
var DAYS_FORMAT = '"In "0" day(s)";0" day(s) overdue";"Due today"';

function writeWorkbook_(report, asAt) {
  var name = 'LEGO Open Parcels ' + fmt_(asAt, 'd MMM yyyy');
  var ss = SpreadsheetApp.create(name);
  ss.setSpreadsheetTimeZone(CONFIG.TIME_ZONE);
  var summary = ss.getSheets()[0].setName('Summary');
  var list = ss.insertSheet('Open Parcels');

  writeOpenParcels_(list, report.parcels);
  var layout = writeSummary_(ss, summary, report, asAt);
  ss.setActiveSheet(summary);
  SpreadsheetApp.flush();

  // Widen every column to fit its longest value, so nothing shows as ##### or gets cut off.
  fitColumns_(list, 1, list.getLastRow(), [], [20, 15, 15, 14, 28, 42, 11, 14, 14, 13, 13]);
  fitColumns_(summary, 4, layout.lastTableRow, layout.titleRows, [2, 22, 18, 16, 16, 16, 22, 44]);
  SpreadsheetApp.flush();

  var folder = targetFolder_(asAt);
  var sheetFile = DriveApp.getFileById(ss.getId());
  sheetFile.moveTo(folder);

  var xlsxBlob = UrlFetchApp.fetch(
    'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }
  ).getBlob().setName(name + '.xlsx');

  // Only the Google Sheet is kept in Drive. The .xlsx exists only as the email attachment.
  return { name: name, sheetId: ss.getId(), sheetUrl: ss.getUrl(), xlsxBlob: xlsxBlob, folderUrl: folder.getUrl() };
}

function targetFolder_(asAt) {
  var root = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  if (!CONFIG.DAY_SUBFOLDER_FORMAT) return root;
  var sub = fmt_(asAt, CONFIG.DAY_SUBFOLDER_FORMAT);
  var it = root.getFoldersByName(sub);
  return it.hasNext() ? it.next() : root.createFolder(sub);
}

function styleHeader_(range) {
  range.setBackground(CONFIG.BRAND_RED).setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
    .setBorder(true, true, true, true, true, true, '#BFBFBF', SpreadsheetApp.BorderStyle.SOLID);
}
function styleBody_(range) {
  range.setFontSize(10).setBorder(true, true, true, true, true, true, '#BFBFBF', SpreadsheetApp.BorderStyle.SOLID);
}

function writeOpenParcels_(sh, parcels) {
  var headers = ['Tracking ID', 'Service', 'MY Region', 'Pickup Date', 'Current Status', 'Remarks',
    'SLA (Days)', 'SLA Due Date', 'Last Scanned Hub', 'SLA Status', 'Breach Risk'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh.getRange(1, 1, 1, headers.length));
  sh.setFrozenRows(1);

  if (!parcels.length) { sh.getRange(2, 1).setValue('No open parcels'); return; }
  var rows = parcels.map(function (p, i) {
    var r = i + 2;
    return [p.trackingId, p.service, p.region, p.pickup, p.status, p.remarks, p.slaDays,
      '=D' + r + '+G' + r, p.hub,
      '=IF(H' + r + '<INT(AsAt),"Past SLA",IF(H' + r + '=INT(AsAt),"Due today","Within SLA"))',
      BREACH_FORMULA.replace(/\{r\}/g, r)];
  });
  var n = rows.length;
  sh.getRange(2, 1, n, headers.length).setValues(rows);
  styleBody_(sh.getRange(2, 1, n, headers.length));
  sh.getRange(2, 4, n, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(2, 8, n, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(1, 1, n + 1, headers.length).createFilter();

  var all = sh.getRange(2, 1, n, headers.length);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$J2="Past SLA"')
      .setBackground('#FDE2E4').setRanges([all]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$K2="At risk"')
      .setBackground('#FFF4D6').setRanges([all]).build()
  ]);
}

function writeSummary_(ss, sh, report, asAt) {
  var P = report.parcels;
  sh.setHiddenGridlines(true);
  sh.getRange('A:H').setFontSize(10);

  sh.getRange('B2').setValue('LEGO x Ninja Van: Open Parcel Status').setFontSize(14).setFontWeight('bold').setFontColor(CONFIG.BRAND_RED);
  sh.getRange('B4').setValue('Status as at').setFontWeight('bold');
  sh.getRange('C4').setValue(asAt).setNumberFormat('dd mmm yyyy, h:mm AM/PM').setHorizontalAlignment('left');
  ss.setNamedRange('AsAt', sh.getRange('C4'));

  var OP = "'Open Parcels'!";
  var row = 7;
  var titleRows = [row];

  // 1. Open parcels by service
  sh.getRange(row, 2).setValue('1. Open parcels by service').setFontSize(11).setFontWeight('bold');
  row++;
  var h1 = ['Service', 'SLA', 'Open Parcels', 'Within SLA', 'Due Today', 'Past SLA', 'At Risk'];
  sh.getRange(row, 2, 1, 7).setValues([h1]); styleHeader_(sh.getRange(row, 2, 1, 7));
  var services = [
    ['SG Delivery', '3 days', '"SG Delivery"'],
    ['MY Delivery (West Malaysia)', '6 days', '"MY Delivery",' + OP + '$C:$C,"West Malaysia"'],
    ['MY Delivery (East Malaysia)', '9 days', '"MY Delivery",' + OP + '$C:$C,"East Malaysia"'],
    ['SG Return', '3 days', '"SG Return"']
  ];
  var first = row + 1;
  services.forEach(function (s) {
    row++;
    var base = 'COUNTIFS(' + OP + '$B:$B,' + s[2];
    sh.getRange(row, 2, 1, 7).setValues([[s[0], s[1], '=' + base + ')',
      '=' + base + ',' + OP + '$J:$J,"Within SLA")', '=' + base + ',' + OP + '$J:$J,"Due today")',
      '=' + base + ',' + OP + '$J:$J,"Past SLA")', '=' + base + ',' + OP + '$K:$K,"At risk")']]);
  });
  styleBody_(sh.getRange(first, 2, services.length, 7));
  row++;
  totalRow_(sh, row, 2, 7, first, row - 1, 1);

  // 2. Open parcels by SLA due date
  row += 2;
  titleRows.push(row);
  sh.getRange(row, 2).setValue('2. Open parcels by SLA due date').setFontSize(11).setFontWeight('bold');
  row++;
  sh.getRange(row, 2, 1, 6).setValues([['SLA Due Date', 'SG Delivery', 'MY (West)', 'MY (East)', 'SG Return', 'Total']]);
  styleHeader_(sh.getRange(row, 2, 1, 6));
  var dueDates = uniqueDates_(P.map(function (p) { return p.slaDue; }));
  var dFirst = row + 1;
  dueDates.forEach(function (d) {
    row++;
    var b = '$B' + row;
    sh.getRange(row, 2, 1, 6).setValues([[d,
      '=COUNTIFS(' + OP + '$B:$B,"SG Delivery",' + OP + '$H:$H,' + b + ')',
      '=COUNTIFS(' + OP + '$B:$B,"MY Delivery",' + OP + '$C:$C,"West Malaysia",' + OP + '$H:$H,' + b + ')',
      '=COUNTIFS(' + OP + '$B:$B,"MY Delivery",' + OP + '$C:$C,"East Malaysia",' + OP + '$H:$H,' + b + ')',
      '=COUNTIFS(' + OP + '$B:$B,"SG Return",' + OP + '$H:$H,' + b + ')',
      '=SUM(C' + row + ':F' + row + ')']]);
  });
  if (dueDates.length) {
    var dRange = sh.getRange(dFirst, 2, dueDates.length, 6);
    styleBody_(dRange);
    sh.getRange(dFirst, 2, dueDates.length, 1).setNumberFormat('ddd dd mmm yyyy');
    sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=INT($B' + dFirst + ')=INT($C$4)').setBackground('#FFE699').setBold(true)
      .setRanges([dRange]).build()]);
  }
  row++;
  totalRow_(sh, row, 2, 6, dFirst, row - 1, 0);

  // 3. Parcels past SLA
  row += 2;
  var past = P.filter(function (p) { return p.slaStatus === 'Past SLA'; });
  titleRows.push(row);
  row = parcelTable_(sh, row, '3. Parcels past SLA',
    ['Tracking ID', 'Pickup Date', 'SLA Due Date', 'Days to SLA Due', 'Last Scanned Hub', 'Current Status', 'Remarks'],
    past.map(function (p) { return [p.trackingId, p.pickup, p.slaDue, null, p.hub, p.status, p.remarks]; }), 3);

  // 4. Parcels at risk
  row += 2;
  var risk = P.filter(function (p) { return p.atRisk; })
    .sort(function (a, b) { return (a.slaDue - b.slaDue) || (a.trackingId < b.trackingId ? -1 : 1); });
  titleRows.push(row);
  row = parcelTable_(sh, row, '4. Parcels at risk of breaching SLA',
    ['Tracking ID', 'Service', 'SLA Due Date', 'Days to SLA Due', 'Last Scanned Hub', 'Current Status', 'Remarks'],
    risk.map(function (p) {
      var svc = p.service === 'MY Delivery' ? 'MY Delivery (' + p.region.split(' ')[0] + ')' : p.service;
      return [p.trackingId, svc, p.slaDue, null, p.hub, p.status, p.remarks];
    }), 4);

  var lastTableRow = row;

  // Notes
  row += 2;
  sh.getRange(row, 2).setValue('Notes').setFontWeight('bold');
  var notes = [
    'SLA is counted in calendar days from pickup: SG 3 days, West Malaysia 6 days, East Malaysia 9 days.',
    'At risk: due today and not yet out for delivery, due tomorrow and not yet at our hub or on hold, ' +
      'MY parcels not yet in Malaysia within 2 days of SLA, or any parcel with a delivery issue.',
    'Highlighted row in section 2: parcels due today.'
  ];
  notes.forEach(function (t, i) { sh.getRange(row + 1 + i, 2).setValue(t).setFontSize(9).setFontColor('#555555'); });
  return { titleRows: titleRows, lastTableRow: lastTableRow };
}

/** Grey "Total" row. The first `blanks` columns after the label stay empty (e.g. the SLA column). */
function totalRow_(sh, row, col, width, firstData, lastData, blanks) {
  var vals = ['Total'];
  for (var c = 1; c < width; c++) {
    var letter = String.fromCharCode(64 + col + c);
    if (c <= blanks) vals.push('');
    else vals.push(lastData >= firstData ? '=SUM(' + letter + firstData + ':' + letter + lastData + ')' : 0);
  }
  var rg = sh.getRange(row, col, 1, width);
  rg.setValues([vals]);
  styleBody_(rg);
  rg.setBackground('#F2F2F2').setFontWeight('bold');
}

/** Writes a titled list table (columns B–H). Column E (Days to SLA Due) gets a live formula; date columns run from firstDateCol to D. */
function parcelTable_(sh, row, title, headers, rows, firstDateCol) {
  sh.getRange(row, 2).setValue(title).setFontSize(11).setFontWeight('bold');
  row++;
  sh.getRange(row, 2, 1, 7).setValues([headers]); styleHeader_(sh.getRange(row, 2, 1, 7));
  if (!rows.length) {
    row++;
    sh.getRange(row, 2).setValue('None');
    styleBody_(sh.getRange(row, 2, 1, 7));
    return row;
  }
  var start = row + 1;
  rows.forEach(function (r, i) { r[3] = '=D' + (start + i) + '-INT(AsAt)'; });
  sh.getRange(start, 2, rows.length, 7).setValues(rows);
  styleBody_(sh.getRange(start, 2, rows.length, 7));
  for (var c = firstDateCol; c <= 4; c++) sh.getRange(start, c, rows.length, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(start, 5, rows.length, 1).setNumberFormat(DAYS_FORMAT).setHorizontalAlignment('center');
  return start + rows.length - 1;
}

/**
 * Sets each column wide enough for the longest value shown in rows firstRow..lastRow
 * (skipping skipRows, e.g. section titles that may run across columns).
 * minChars gives a minimum width per column, in characters.
 */
function fitColumns_(sh, firstRow, lastRow, skipRows, minChars) {
  var lastCol = Math.max(sh.getLastColumn(), minChars.length);
  if (lastRow < firstRow) lastRow = firstRow;
  var shown = sh.getRange(firstRow, 1, lastRow - firstRow + 1, lastCol).getDisplayValues();
  for (var c = 0; c < lastCol; c++) {
    var longest = minChars[c] || 0;
    for (var r = 0; r < shown.length; r++) {
      if (skipRows.indexOf(firstRow + r) >= 0) continue;
      longest = Math.max(longest, String(shown[r][c]).length);
    }
    // ~8px per character at 10pt plus padding; bold headers and Excel's own rounding are covered by the padding.
    var px = longest <= 2 ? 16 : Math.min(longest, 70) * 8 + 24;
    sh.setColumnWidth(c + 1, px);
  }
}

function uniqueDates_(dates) {
  var seen = {}, out = [];
  dates.forEach(function (d) { var k = d.getTime(); if (!seen[k]) { seen[k] = true; out.push(d); } });
  return out.sort(function (a, b) { return a - b; });
}

// ─────────────────────────────── Email ───────────────────────────────

function emailTime_(asAt) {
  var t = fmt_(asAt, 'h:mma').toLowerCase();
  return t.replace(':00', '');
}

function createDraft_(report, asAt, xlsxBlob, testOnly) {
  var subject = 'LEGO Open Parcel Update as at ' + fmt_(asAt, 'd MMM yyyy');
  var html = buildEmailHtml_(report, asAt);
  var options = { cc: CONFIG.EMAIL_CC, htmlBody: html, attachments: [xlsxBlob] };
  if (testOnly) {
    // Test: only to you, no CC.
    subject = '[TEST] ' + subject;
    GmailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, htmlToText_(html),
      { htmlBody: html, attachments: [xlsxBlob] });
    showInInbox_(subject);
    return { sent: true, subject: subject };
  }
  if (CONFIG.SEND_EMAIL_DIRECTLY) {
    GmailApp.sendEmail(CONFIG.EMAIL_TO, subject, htmlToText_(html), options);
    return { sent: true, subject: subject };
  }
  GmailApp.createDraft(CONFIG.EMAIL_TO, subject, htmlToText_(html), options);
  return { sent: false, subject: subject };
}

/** Your Gmail filters may file the test email under a label and skip the inbox. Put it back in the inbox. */
function showInInbox_(subject) {
  for (var i = 0; i < 6; i++) {
    Utilities.sleep(5000);
    var threads = GmailApp.search('subject:"' + subject.replace(/"/g, '') + '" newer_than:1d', 0, 1);
    if (threads.length) { threads[0].moveToInbox(); return; }
  }
}

function plural_(n, one, many) { return n === 1 ? one : many; }
function isAre_(n) { return n === 1 ? 'is' : 'are'; }
function shortDate_(d) { return fmt_(d, 'd MMM'); }

function joinList_(items) {
  if (items.length <= 1) return items.join('');
  return items.slice(0, -1).join(', ') + ' and ' + items[items.length - 1];
}

/** "13 are out for delivery, 9 are at our hub and prioritised for delivery, and 1 is in transit to our hub" */
function statusBreakdown_(list, pastSla) {
  var phrases = {
    'Out for delivery': 'out for delivery',
    'At sorting hub': pastSla ? 'at our hub and prioritised for delivery' : 'at our hub',
    'In transit to sorting hub': 'in transit to our hub',
    'On hold': 'on hold at our hub',
    'Awaiting pickup': 'awaiting pickup',
    'In transit to Malaysia': 'in transit to Malaysia',
    'Awaiting dispatch to Malaysia': 'awaiting dispatch to Malaysia'
  };
  var order = Object.keys(phrases), counts = {};
  list.forEach(function (p) { counts[p.status] = (counts[p.status] || 0) + 1; });
  var parts = order.filter(function (s) { return counts[s]; })
    .map(function (s) { return counts[s] + ' ' + isAre_(counts[s]) + ' ' + phrases[s]; });
  Object.keys(counts).forEach(function (s) { if (order.indexOf(s) < 0) parts.push(counts[s] + ' ' + isAre_(counts[s]) + ' ' + s.toLowerCase()); });
  if (parts.length > 2) return parts.slice(0, -1).join(', ') + ', and ' + parts[parts.length - 1];
  return joinList_(parts);
}

function serviceLabel_(p) { return p.service === 'MY Delivery' ? p.region : (p.service === 'SG Return' ? 'SG return' : 'SG'); }

/** "All 23 are SG parcels, 21 of them from the 23 Nov pickup: …" */
function groupSentence_(list, pastSla) {
  var n = list.length;
  var bySvc = {}, svcOrder = [];
  list.forEach(function (p) { var k = serviceLabel_(p); if (!bySvc[k]) { bySvc[k] = 0; svcOrder.push(k); } bySvc[k]++; });
  var byPickup = {};
  list.forEach(function (p) { var k = shortDate_(p.pickup); byPickup[k] = (byPickup[k] || 0) + 1; });
  var pickups = Object.keys(byPickup).sort(function (a, b) { return byPickup[b] - byPickup[a]; });
  var top = pickups[0], topN = byPickup[top];

  var lead;
  if (svcOrder.length === 1) {
    lead = pastSla ? (n === 1 ? 'It is a ' + svcOrder[0] + ' parcel' : 'All ' + n + ' are ' + svcOrder[0] + ' parcels')
                   : n + ' ' + svcOrder[0] + ' ' + plural_(n, 'parcel', 'parcels');
  } else {
    lead = joinList_(svcOrder.map(function (k) { return bySvc[k] + ' ' + k; })) + ' ' + plural_(n, 'parcel', 'parcels');
  }
  var pick;
  if (pickups.length === 1) pick = (svcOrder.length === 1 && !pastSla) ? ' from the ' + top + ' pickup'
                                   : (n === 1 ? ', from the ' : ', all from the ') + top + ' pickup';
  else pick = ', ' + topN + ' of them from the ' + top + ' pickup';
  return lead + pick + ': ' + statusBreakdown_(list, pastSla) + '.';
}

function buildEmailHtml_(report, asAt) {
  var P = report.parcels;
  var sg = P.filter(function (p) { return p.service !== 'MY Delivery'; }).length;
  var west = P.filter(function (p) { return p.region === 'West Malaysia'; }).length;
  var east = P.filter(function (p) { return p.region === 'East Malaysia'; }).length;
  var past = P.filter(function (p) { return p.slaStatus === 'Past SLA'; });
  var due = P.filter(function (p) { return p.slaStatus === 'Due today'; });

  var summary = [];
  summary.push(num_(P.length) + ' ' + plural_(P.length, 'parcel is', 'parcels are') + ' open (' +
    sg + ' SG, ' + west + ' West Malaysia and ' + east + ' East Malaysia).');

  // Malaysia parcels on their way, grouped by latest pickup
  var myTransit = P.filter(function (p) { return p.service === 'MY Delivery' && p.slaStatus !== 'Past SLA'; });
  if (myTransit.length) {
    var latest = new Date(Math.max.apply(null, myTransit.map(function (p) { return p.pickup.getTime(); })));
    var fromLatest = myTransit.filter(function (p) { return p.pickup.getTime() === latest.getTime(); }).length;
    summary.push(fromLatest + ' Malaysia ' + plural_(fromLatest, 'parcel', 'parcels') + ' from the ' + shortDate_(latest) +
      ' pickup ' + isAre_(fromLatest) + ' in transit to Malaysia and on track.');
  }
  var rts = P.filter(function (p) { return p.rts; }).map(function (p) { return p.trackingId; });
  if (rts.length) summary.push(joinList_(rts) + ' ' + isAre_(rts.length) + ' being returned to your warehouse.');
  var addr = P.filter(function (p) { return p.addressIssue; }).length;
  if (addr) summary.push(addr + ' ' + plural_(addr, 'has an address issue. Please review it', 'have address issues. Please review them') +
    ' in the attached file.');

  var li = function (items) {
    return '<ul>' + items.map(function (t) { return '<li>' + escapeHtml_(t) + '</li>'; }).join('') + '</ul>';
  };
  var hl = function (t) { return '<p><b>' + t + '</b></p>'; };

  return '<div style="font-family:Arial,sans-serif;font-size:13px">' +
    '<p>Hi ' + CONFIG.GREETING_NAME + ',</p>' +
    '<p>Please find attached the latest status of open LEGO parcels as at ' + emailTime_(asAt) + ' today.</p>' +
    hl('Summary') + li(summary) +
    hl('Parcels past SLA (' + past.length + ')') + li([past.length ? groupSentence_(past, true) : 'None.']) +
    hl('Parcels due today (' + due.length + ')') + li([due.length ? groupSentence_(due, false) : 'None.']) +
    '<p>The full list with each parcel\'s status is in the attached file.</p>' +
    '<p>Thank you.</p>' +
    '<p>Regards,<br>Ninja Van</p></div>';
}

function escapeHtml_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function htmlToText_(html) {
  return html.replace(/<br>/g, '\n').replace(/<li>/g, '\n• ').replace(/<\/(p|ul)>/g, '\n\n').replace(/<[^>]+>/g, '')
    .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/\n{3,}/g, '\n\n').trim();
}

// ─────────────────────────────── Google Chat ───────────────────────────────

function successMessage_(report, asAt, files, draft) {
  var P = report.parcels;
  var count = function (f) { return P.filter(f).length; };
  return '✅ *LEGO open parcel report is ready* (as at ' + fmt_(asAt, 'd MMM yyyy, h:mm a') + ')\n' +
    '• Open: ' + P.length + '\n' +
    '• Past SLA: ' + count(function (p) { return p.slaStatus === 'Past SLA'; }) + '\n' +
    '• Due today: ' + count(function (p) { return p.slaStatus === 'Due today'; }) + '\n' +
    '• At risk: ' + count(function (p) { return p.atRisk; }) + '\n' +
    (draft.sent ? 'Email sent: "' + draft.subject + '"\n'
                : 'Draft in Gmail: "' + draft.subject + '" – please check and send.\n') +
    'Sheet: ' + files.sheetUrl + '\n' +
    'Folder: ' + files.folderUrl;
}

/** Sends the alert to Google Chat. With no GCHAT_WEBHOOK_URL set, emails it to you instead. */
function notifyChat_(text) {
  var url = PropertiesService.getScriptProperties().getProperty('GCHAT_WEBHOOK_URL');
  if (url) {
    var res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json; charset=UTF-8',
      payload: JSON.stringify({ text: text }), muteHttpExceptions: true
    });
    if (res.getResponseCode() < 300) return;
    Logger.log('Google Chat alert failed (' + res.getResponseCode() + '), emailing instead.');
  }
  var me = Session.getEffectiveUser().getEmail();
  var subject = text.split('\n')[0].replace(/\*/g, '');
  MailApp.sendEmail(me, subject, text.replace(/\*/g, ''));
}

// ─────────────────────────────── Helpers ───────────────────────────────

function fmt_(d, pattern) { return Utilities.formatDate(d, CONFIG.TIME_ZONE, pattern); }
