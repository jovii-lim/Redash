/**
 * Daily Lazada SLA extension
 * --------------------------
 * Runs at 10pm (Singapore time) Monday to Saturday. Skips Sundays and
 * Singapore public holidays. Each run pulls parcels handed over on the
 * PREVIOUS WORKING DAY (Monday's run pulls Saturday).
 *
 * What it does:
 *  1. Runs Redash query 3477 with handover_date1 = handover_date2 = previous working day.
 *  2. Opens (or creates) the monthly sheet "yyyy_MM_Laz SLA Extension" in the Drive folder.
 *  3. Appends tracking number + handover date to the "Raw Data" tab.
 *  4. Adds a row (handover date, day, count) to the table in the "Tracker" tab.
 *  5. Saves a CSV with one column, "Tracking Number", in the same folder.
 *
 * One-time setup:
 *  - Project Settings > Script properties: add REDASH_API_KEY = your Redash user API key
 *    (Redash > your profile > API Key).
 *  - Run setupTrigger() once and approve the permissions.
 */

const CONFIG = {
  REDASH_URL: 'https://redash-sg.ninjavan.co',
  QUERY_ID: 3477,
  SHIPPER_IDS: '291101,283987',
  GRANULAR_STATUSES: [
    'On Vehicle for Delivery',
    'Pending Reschedule',
    'Pending Pickup at Distribution Point',
    'Arrived at Sorting Hub',
    'En-route to Sorting Hub',
    'On Hold',
  ],
  FOLDER_ID: '1J8h7c-GB_OfgMp1c6j4x4Ee05sPaC-p2',
  FILE_SUFFIX: '_Laz SLA Extension',     // file name = yyyy_MM + suffix
  DATA_TAB: 'Raw Data',
  TRACKER_TAB: 'Tracker',
  CSV_SUFFIX: '_Laz SLA Ext',            // file name = yyyy_MM_dd + suffix + .csv
  TZ: 'Asia/Singapore',
  // Google's public Singapore holiday calendar.
  HOLIDAY_CALENDAR_ID: 'en.singapore#holiday@group.v.calendar.google.com',
  // Extra non-working dates not in Google's calendar (yyyy-MM-dd), e.g. polling day.
  EXTRA_HOLIDAYS: [],
  RUN_HOUR: 22,
};

/** Main entry point, called by the trigger every day at ~10pm. */
function runDailyLazadaSlaExtension() {
  const today = startOfDay_(new Date());
  if (!isWorkingDay_(today)) {
    console.log('Today (' + fmt_(today) + ') is a Sunday or public holiday. Nothing to do.');
    return;
  }
  processHandoverDate_(previousWorkingDay_(today));
}

/** Manual re-run for a specific handover date, e.g. runForDate('2026-12-12'). */
function runForDate(yyyyMmDd) {
  const p = yyyyMmDd.split('-').map(Number);
  processHandoverDate_(new Date(p[0], p[1] - 1, p[2]));
}

function processHandoverDate_(handoverDate) {
  const dateStr = fmt_(handoverDate);
  console.log('Pulling handover date ' + dateStr);

  const rows = fetchRedashRows_(dateStr);
  // Unique tracking numbers only.
  const seen = new Set();
  const tids = [];
  rows.forEach(r => {
    const t = r.tracking_id;
    if (t && !seen.has(t)) { seen.add(t); tids.push(t); }
  });
  console.log(tids.length + ' tracking numbers');

  const folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  const ss = getOrCreateMonthlySheet_(folder, handoverDate);
  const dataSh = ss.getSheetByName(CONFIG.DATA_TAB);
  const trackerSh = ss.getSheetByName(CONFIG.TRACKER_TAB);

  // If this date was already loaded (e.g. manual re-run), replace it instead of double counting.
  removeExistingDate_(dataSh, 2, dateStr);
  removeExistingDate_(trackerSh, 1, dateStr);

  // Raw Data tab: Tracking Number | Handover Date
  if (tids.length) {
    const start = dataSh.getLastRow() + 1;
    const values = tids.map(t => [t, handoverDate]);
    dataSh.getRange(start, 1, values.length, 1).setNumberFormat('@');
    dataSh.getRange(start, 1, values.length, 2).setValues(values);
    dataSh.getRange(start, 2, values.length, 1).setNumberFormat('yyyy-mm-dd');
  }

  // Tracker tab table (columns A:C): Handover date | Handover Day | No. of TIDs
  const tRow = lastRowInColumn_(trackerSh, 1) + 1;
  trackerSh.getRange(tRow, 1, 1, 3).setValues([[
    handoverDate,
    Utilities.formatDate(handoverDate, CONFIG.TZ, 'EEEE'),
    tids.length,
  ]]);
  trackerSh.getRange(tRow, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();

  // CSV: one column, header "Tracking Number". Replace an old CSV for the same date.
  const csvName = Utilities.formatDate(handoverDate, CONFIG.TZ, 'yyyy_MM_dd') + CONFIG.CSV_SUFFIX + '.csv';
  const old = folder.getFilesByName(csvName);
  while (old.hasNext()) old.next().setTrashed(true);
  const csv = ['Tracking Number'].concat(tids).join('\r\n') + '\r\n';
  folder.createFile(csvName, csv, MimeType.CSV);

  console.log('Done: ' + ss.getName() + ' updated, ' + csvName + ' saved.');
}

/* ---------------- Redash ---------------- */

function fetchRedashRows_(dateStr) {
  const key = PropertiesService.getScriptProperties().getProperty('REDASH_API_KEY');
  if (!key) throw new Error('Add REDASH_API_KEY in Project Settings > Script properties.');
  const headers = { Authorization: 'Key ' + key };
  const base = CONFIG.REDASH_URL + '/api';

  let res = jsonFetch_(base + '/queries/' + CONFIG.QUERY_ID + '/results', {
    method: 'post',
    contentType: 'application/json',
    headers: headers,
    payload: JSON.stringify({
      max_age: 0,
      parameters: {
        handover_date1: dateStr,
        handover_date2: dateStr,
        shipper_id: CONFIG.SHIPPER_IDS,
        granular_status: CONFIG.GRANULAR_STATUSES,
      },
    }),
  });

  // Redash returns a job; poll until finished (max ~5 min).
  const deadline = Date.now() + 5 * 60 * 1000;
  while (res.job) {
    const job = res.job;
    if (job.status === 3) {
      res = jsonFetch_(base + '/query_results/' + job.query_result_id, { headers: headers });
      break;
    }
    if (job.status === 4 || job.status === 5) throw new Error('Redash query failed: ' + job.error);
    if (Date.now() > deadline) throw new Error('Redash query timed out.');
    Utilities.sleep(5000);
    res = jsonFetch_(base + '/jobs/' + job.id, { headers: headers });
  }
  return res.query_result.data.rows;
}

function jsonFetch_(url, opts) {
  opts.muteHttpExceptions = true;
  const r = UrlFetchApp.fetch(url, opts);
  if (r.getResponseCode() >= 300) {
    throw new Error('Redash ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 500));
  }
  return JSON.parse(r.getContentText());
}

/* ---------------- Working days ---------------- */

function isWorkingDay_(d) {
  if (d.getDay() === 0) return false;           // Sunday
  return !isPublicHoliday_(d);
}

function previousWorkingDay_(d) {
  const x = new Date(d);
  do { x.setDate(x.getDate() - 1); } while (!isWorkingDay_(x));
  return x;
}

function isPublicHoliday_(d) {
  if (CONFIG.EXTRA_HOLIDAYS.indexOf(fmt_(d)) !== -1) return true;
  const cal = CalendarApp.getCalendarById(CONFIG.HOLIDAY_CALENDAR_ID) ||
              CalendarApp.subscribeToCalendar(CONFIG.HOLIDAY_CALENDAR_ID, { hidden: true });
  // Ignore observances (e.g. "Children's Day") that are not public holidays.
  return cal.getEventsForDay(d).some(e => {
    const desc = (e.getDescription() || '').toLowerCase();
    return desc.indexOf('observance') === -1;
  });
}

/* ---------------- Sheets helpers ---------------- */

function getOrCreateMonthlySheet_(folder, d) {
  const name = Utilities.formatDate(d, CONFIG.TZ, 'yyyy_MM') + CONFIG.FILE_SUFFIX;
  const files = folder.getFilesByName(name);
  while (files.hasNext()) {
    const f = files.next();
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS) return SpreadsheetApp.open(f);
  }
  // New month: build the same layout as the existing file.
  const ss = SpreadsheetApp.create(name);
  DriveApp.getFileById(ss.getId()).moveTo(folder);
  const tracker = ss.getSheets()[0].setName(CONFIG.TRACKER_TAB);
  tracker.getRange('A1:C1').setValues([['Handover date', 'Handover Day', 'No. of TIDs']]);
  tracker.getRange('F1:G2').setValues([
    ['Total tracking numbers', '=sum(C:C)'],
    ['Amount saved (LM N+1)', '=G1*0.3'],
  ]);
  const data = ss.insertSheet(CONFIG.DATA_TAB);
  data.getRange('A1:B1').setValues([['Tracking Number', 'Handover Date']]);
  return ss;
}

/** Deletes rows (below the header) whose date in `col` equals dateStr. */
function removeExistingDate_(sh, col, dateStr) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, col, last - 1, 1).getValues();
  const found = vals.some(v => (v[0] instanceof Date ? fmt_(v[0]) : String(v[0])) === dateStr);
  if (!found) return;
  // Delete from the bottom up in contiguous blocks.
  for (let i = vals.length - 1; i >= 0; ) {
    const s = vals[i][0] instanceof Date ? fmt_(vals[i][0]) : String(vals[i][0]);
    if (s !== dateStr) { i--; continue; }
    let j = i;
    while (j - 1 >= 0) {
      const p = vals[j - 1][0] instanceof Date ? fmt_(vals[j - 1][0]) : String(vals[j - 1][0]);
      if (p !== dateStr) break;
      j--;
    }
    sh.deleteRows(j + 2, i - j + 1);
    i = j - 1;
  }
}

function lastRowInColumn_(sh, col) {
  const vals = sh.getRange(1, col, sh.getMaxRows(), 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (vals[i][0] !== '') return i + 1;
  return 0;
}

function startOfDay_(d) {
  const s = fmt_(d).split('-').map(Number);
  return new Date(s[0], s[1] - 1, s[2]);
}

function fmt_(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd');
}

/* ---------------- Trigger ---------------- */

/** Run once. Creates a daily 10pm trigger (the script itself skips Sundays/holidays). */
function setupTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'runDailyLazadaSlaExtension')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runDailyLazadaSlaExtension')
    .timeBased()
    .everyDays(1)
    .atHour(CONFIG.RUN_HOUR)
    .nearMinute(0)
    .inTimezone(CONFIG.TZ)
    .create();
}
