/**
 * Crocs MBR – monthly automation (Google Apps Script)
 * ---------------------------------------------------
 * At 9am on the 3rd working day of every month (Mon–Fri, excluding Singapore
 * public holidays) this script:
 *   1. Pulls last month's Crocs parcel data from Metabase (SG, shipper 11523390).
 *   2. Creates  <Crocs folder>/<YYYY>/<YYYY_MM>/Crocs_MBR_Summary_<Mon>_<YYYY>
 *      with a "Data" tab and a summary tab named MM-YYYY (e.g. "11-2026").
 *      (The December run builds November's report in folder 2026_11.)
 *   3. Saves an .xlsx copy next to it.
 *   4. Adds / refreshes that month's row in the consolidated
 *      "Crocs Monthly Performance Tracker" spreadsheet.
 *   5. Creates a Gmail draft to the customer with the .xlsx attached and your
 *      Gmail signature.
 *   6. Posts an alert to Google Chat with the file and an "Approve & send" button.
 *      The email is only sent after you click Approve and confirm.
 *
 * One-time setup (see README.md):
 *   - Script properties: METABASE_API_KEY, CHAT_WEBHOOK_URL
 *   - Fill in CONFIG.METABASE_URL below.
 *   - Services (+) > add "Gmail API" (used to read your signature).
 *   - Deploy > New deployment > Web app (Execute as: Me, Who has access: Only myself).
 *   - Run setupMonthlyTrigger() once and approve the permissions.
 */

// =========================== CONFIG ===========================
const CONFIG = {
  METABASE_URL: 'https://metabase.ninjavan.co',  // no trailing slash
  METABASE_DATABASE_ID: 6,                      // "Presto Pro" (has the failure-reason lookup)
  SHIPPER_ID: 11523390,                         // Crocs (SG)
  ROOT_FOLDER_ID: '1xtSWa9aT2-0SotzNEsV603y1mmZ5NnjS', // "1. Crocs"
  TRACKER_SPREADSHEET_ID: '17rVaTbxCtK23-5lu_46TcptpnpOkE3sVpd3UPHdmRp0', // "Crocs Monthly Performance Tracker" in 1. Crocs
  TRACKER_NAME: 'Crocs Monthly Performance Tracker',
  TRACKER_TAB: 'Monthly Performance',
  FILE_PREFIX: 'Crocs_MBR_Summary_',            // + "Nov_2026"
  SUMMARY_TAB_FORMAT: 'MM-yyyy',                // "11-2026". Use 'MMM-yyyy' for "Nov-2026"
  SAVE_XLSX_COPY: true,                         // must stay true: the .xlsx is the email attachment

  // ---- Schedule: Nth working day of the month (Mon–Fri, excluding SG public holidays) ----
  RUN_ON_WORKING_DAY: 3,
  RUN_HOUR: 9,                                  // 9:00am Asia/Singapore
  HOLIDAY_CALENDAR_ID: 'en.singapore#holiday@group.v.calendar.google.com',
  EXTRA_HOLIDAYS: [],                           // e.g. ['2027-01-02'] for company-only days off

  // ---- Customer email ----
  EMAIL_TO: 'muhammad.bin.mazlan@lns.maersk.com',
  EMAIL_CC: ['sg-commercial-accmgmt@ninjavan.co', 'wencheinsam@lns.maersk.com', 'brandon.chew@lns.maersk.com'],
  EMAIL_SUBJECT: 'Maersk Crocs - Raw Data ({{MONTH_LONG}})',   // e.g. "Maersk Crocs - Raw Data (November 2026)"
  EMAIL_GREETING: "Hi A'rash,",
  EMAIL_BODY: 'Please find {{MONTH_NAME}} data as attached.',  // e.g. "Please find November data as attached."
  EMAIL_CLOSING: 'Thank you.',
  SIGNATURE_FALLBACK_HTML: '',                  // used only if your Gmail signature can't be read

  // ---- Approval web app ----
  WEB_APP_URL: '',                              // blank = this project's deployed web app URL
};
// ==============================================================

const DATA_HEADERS = [
  'tracking_id', 'shipper_id', 'delivery_type', 'rts_flag', 'dest_station', 'granular_status',
  'pickup_date', 'inbound_date', 'inbound_datetime', 'delivery_success_date',
  'days_to_first_valid_delivery_attempt', 'days_to_delivery_success', 'SLA', 'delivery_attempts',
  'delivery_attempt_1', 'delivery_attempt_1_status', 'delivery_attempt_1_date', 'delivery_attempt_1_failure_reason',
  'delivery_attempt_2', 'delivery_attempt_2_status', 'delivery_attempt_2_date', 'delivery_attempt_2_failure_reason',
  'delivery_attempt_3', 'delivery_attempt_3_status', 'delivery_attempt_3_date', 'delivery_attempt_3_failure_reason',
  'last_pets_type', 'last_pets_subtype', 'last_pets_resolution_date', 'last_pets_outcome',
  'Month', 'Category',
];
const NUMBER_COLS = ['shipper_id', 'rts_flag', 'days_to_first_valid_delivery_attempt', 'days_to_delivery_success',
  'delivery_attempts', 'delivery_attempt_1', 'delivery_attempt_2', 'delivery_attempt_3'];
const DATE_COLS = ['pickup_date', 'inbound_date', 'delivery_success_date', 'delivery_attempt_1_date',
  'delivery_attempt_2_date', 'delivery_attempt_3_date', 'last_pets_resolution_date'];
const DATETIME_COLS = ['inbound_datetime'];

const PE_CATS = ['Inaccurate Address', 'Disputed Order Info', 'Customer Request', 'Poor Packaging/Label',
  'Duplicate AWB', 'Other Parcel Exception'];
const LOST_CATS = ['Search In Progress', 'Found and Completed', 'Declared Lost'];
const DMG_CATS = ['Damaged - Pending NV Outcome', 'Damaged and Repacked', 'Damaged - NV Not Liable', 'Damaged and NV Liable'];

const TRACKER_HEADERS = ['Month', 'Data Start', 'Data End', 'Total Parcels']
  .concat(PE_CATS, ['Total Parcel Exception'], LOST_CATS, ['Total Lost'], DMG_CATS, ['Total Damaged'],
    ['Total RTS', 'Met', 'Unmet', 'SLA %', 'Total (Completed)', 'Damage Rate', 'Lost Rate', 'Report Link', 'Last Refreshed']);

// ------------------------------------------------------------------
// Entry points
// ------------------------------------------------------------------

/**
 * Runs at exactly 9:00 on the 3rd working day (scheduled by dailyScheduleCheck).
 * Builds last month's report, drafts the customer email and sends the Chat alert.
 */
function runMonthly() {
  deleteTriggers_('runMonthly'); // the 9am trigger is one-off; tomorrow's check makes next month's
  const now = new Date();
  const prev = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const ym = Utilities.formatDate(prev, tz_(), 'yyyy-MM');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('LAST_RUN_MONTH') === ym) { Logger.log('Already ran for %s', ym); return; }
  try {
    const out = buildMonth_(prev.getFullYear(), prev.getMonth() + 1, { makeFile: true });
    const draft = createCustomerDraft_(out);
    sendChatApproval_(out, draft);
    props.setProperty('LAST_RUN_MONTH', ym);
  } catch (e) {
    // Failures go to Google Chat, not email. Only if Chat can't be reached is the error re-thrown
    // (Apps Script then records it as a failed run).
    if (!notifyFailure_(e, prev)) throw e;
    Logger.log('Failed, alert sent to Google Chat: %s', e);
  }
}

/** Manual run for any month, e.g. runForMonth('2026-11'). Builds the file, drafts the email, sends the Chat alert. */
function runForMonth(ym) {
  ym = ym || '2026-11';
  const [y, m] = ym.split('-').map(Number);
  const out = buildMonth_(y, m, { makeFile: true });
  const draft = createCustomerDraft_(out);
  sendChatApproval_(out, draft);
}

/**
 * Runs every day around 7am. If today is the Nth working day of the month,
 * it books a one-off trigger for exactly RUN_HOUR:00 today.
 */
function dailyScheduleCheck() {
  try {
    dailyScheduleCheck_();
  } catch (e) {
    const now = new Date();
    if (!notifyFailure_(e, new Date(now.getFullYear(), now.getMonth() - 1, 1))) throw e;
  }
}

function dailyScheduleCheck_() {
  const today = new Date();
  const target = nthWorkingDay_(today.getFullYear(), today.getMonth(), CONFIG.RUN_ON_WORKING_DAY);
  if (!sameDay_(today, target)) return;
  const runAt = new Date(today.getFullYear(), today.getMonth(), today.getDate(), CONFIG.RUN_HOUR, 0, 0);
  if (runAt <= new Date()) { runMonthly(); return; } // check ran late: run now
  deleteTriggers_('runMonthly');
  ScriptApp.newTrigger('runMonthly').timeBased().at(runAt).create();
  Logger.log('Today is working day %s: report scheduled for %s', CONFIG.RUN_ON_WORKING_DAY, runAt);
}

/** Shows the run date for the next 12 months (check in the Execution log). */
function previewSchedule() {
  const now = new Date();
  for (let i = 0; i < 12; i++) {
    const d = nthWorkingDay_(now.getFullYear(), now.getMonth() + i, CONFIG.RUN_ON_WORKING_DAY);
    Logger.log(Utilities.formatDate(d, tz_(), 'EEE dd MMM yyyy') + ' ' + CONFIG.RUN_HOUR + ':00');
  }
}

/** Fill the tracker for a range of months without creating monthly files. */
function backfillTracker(fromYm, toYm) {
  fromYm = fromYm || '2026-04';
  const now = new Date();
  const last = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  toYm = toYm || Utilities.formatDate(last, tz_(), 'yyyy-MM');
  let [y, m] = fromYm.split('-').map(Number);
  const [ty, tm] = toYm.split('-').map(Number);
  while (y < ty || (y === ty && m <= tm)) {
    buildMonth_(y, m, { makeFile: false });
    m++; if (m > 12) { m = 1; y++; }
  }
}

/**
 * Troubleshooting: lists the Metabase databases your API key can see and whether it may run SQL on them.
 * The script needs "SQL: yes" on database 6 (Presto Pro). Check the Execution log after running.
 */
function checkMetabaseAccess() {
  const key = PropertiesService.getScriptProperties().getProperty('METABASE_API_KEY');
  if (!key) throw new Error('Script property METABASE_API_KEY is not set.');
  const resp = UrlFetchApp.fetch(CONFIG.METABASE_URL + '/api/database', { headers: { 'x-api-key': key }, muteHttpExceptions: true });
  if (resp.getResponseCode() >= 300) throw new Error('Metabase HTTP ' + resp.getResponseCode() + ': ' + resp.getContentText().slice(0, 300));
  const body = JSON.parse(resp.getContentText());
  const dbs = Array.isArray(body) ? body : (body.data || []);
  if (!dbs.length) Logger.log('This API key cannot see any databases.');
  dbs.forEach(d => Logger.log('Database %s "%s" - SQL: %s', d.id, d.name, d.native_permissions === 'write' ? 'yes' : 'NO'));
}

/** Run once: sets up the daily check that books the 9am run on the 3rd working day. */
function setupMonthlyTrigger() {
  deleteTriggers_('runMonthly');
  deleteTriggers_('dailyScheduleCheck');
  ScriptApp.newTrigger('dailyScheduleCheck').timeBased().everyDays(1).atHour(7).create();
  previewSchedule();
}

// ------------------------------------------------------------------
// Core
// ------------------------------------------------------------------

function buildMonth_(year, month, opts) {
  const start = new Date(year, month - 1, 1);
  const end = new Date(year, month, 0);
  const createdFrom = new Date(year, month - 3, 1); // orders may be created up to 2 months before pickup
  const fmt = (d, p) => Utilities.formatDate(d, tz_(), p);

  const sql = DETAIL_SQL
    .split('{{SHIPPER_ID}}').join(String(CONFIG.SHIPPER_ID))
    .split('{{CREATED_FROM}}').join(fmt(createdFrom, 'yyyy-MM'))
    .split('{{START}}').join(fmt(start, 'yyyy-MM-dd'))
    .split('{{END}}').join(fmt(end, 'yyyy-MM-dd'));

  const rows = queryMetabase_(sql, 'pickup_date, tracking_id');
  Logger.log('%s: %s parcels from Metabase', fmt(start, 'yyyy-MM'), rows.length);

  const metrics = computeMetrics_(rows);
  let fileUrl = '', ss = null, xlsx = null;

  if (opts.makeFile) {
    const yearFolder = getOrCreateFolder_(DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID), fmt(start, 'yyyy'));
    const monthFolder = getOrCreateFolder_(yearFolder, fmt(start, 'yyyy_MM'));
    const fileName = CONFIG.FILE_PREFIX + fmt(start, 'MMM_yyyy');
    ss = getOrCreateSpreadsheet_(monthFolder, fileName);
    writeDataTab_(ss, rows);
    writeSummaryTab_(ss, start, end, rows.length);
    SpreadsheetApp.flush();
    fileUrl = ss.getUrl();
    if (CONFIG.SAVE_XLSX_COPY) xlsx = saveXlsxCopy_(ss, monthFolder, fileName);
    Logger.log('Monthly report: %s', fileUrl);
  }

  upsertTrackerRow_(start, end, metrics, fileUrl);
  return { start: start, end: end, metrics: metrics, ss: ss, xlsx: xlsx };
}

// ------------------------------------------------------------------
// Working days (Mon–Fri, excluding Singapore public holidays)
// ------------------------------------------------------------------

function nthWorkingDay_(year, monthIndex, n) {
  const first = new Date(year, monthIndex, 1);
  const last = new Date(year, monthIndex + 1, 0);
  const hol = holidaySet_(first, last);
  let count = 0;
  for (let d = new Date(first); d <= last; d.setDate(d.getDate() + 1)) {
    const dow = d.getDay();
    if (dow === 0 || dow === 6) continue;
    if (hol[Utilities.formatDate(d, tz_(), 'yyyy-MM-dd')]) continue;
    if (++count === n) return new Date(d);
  }
  throw new Error('Month has fewer than ' + n + ' working days');
}

function holidaySet_(from, to) {
  const set = {};
  CONFIG.EXTRA_HOLIDAYS.forEach(s => { set[s] = true; });
  let cal = CalendarApp.getCalendarById(CONFIG.HOLIDAY_CALENDAR_ID);
  if (!cal) cal = CalendarApp.subscribeToCalendar(CONFIG.HOLIDAY_CALENDAR_ID, { hidden: true, selected: false });
  const toEnd = new Date(to.getFullYear(), to.getMonth(), to.getDate() + 1);
  cal.getEvents(from, toEnd).forEach(ev => {
    // the calendar also lists observances (e.g. "Children's Day"); keep public holidays only
    const desc = (ev.getDescription() || '').toLowerCase();
    if (desc && desc.indexOf('public holiday') < 0) return;
    for (let d = new Date(ev.getAllDayStartDate()); d < ev.getAllDayEndDate(); d.setDate(d.getDate() + 1)) {
      set[Utilities.formatDate(d, tz_(), 'yyyy-MM-dd')] = true;
    }
  });
  return set;
}

function sameDay_(a, b) {
  return Utilities.formatDate(a, tz_(), 'yyyy-MM-dd') === Utilities.formatDate(b, tz_(), 'yyyy-MM-dd');
}

function deleteTriggers_(fn) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === fn).forEach(t => ScriptApp.deleteTrigger(t));
}

// ------------------------------------------------------------------
// Customer email (draft) + Google Chat approval
// ------------------------------------------------------------------

function createCustomerDraft_(out) {
  if (!out.xlsx) throw new Error('No .xlsx file to attach.');
  const monthName = Utilities.formatDate(out.start, tz_(), 'MMMM');
  const monthLong = Utilities.formatDate(out.start, tz_(), 'MMMM yyyy');
  const fill = s => s.split('{{MONTH_NAME}}').join(monthName).split('{{MONTH_LONG}}').join(monthLong);
  const subject = fill(CONFIG.EMAIL_SUBJECT);
  const lines = [CONFIG.EMAIL_GREETING, fill(CONFIG.EMAIL_BODY), CONFIG.EMAIL_CLOSING];
  const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const sig = getGmailSignature_();
  const html = '<div style="font-family:Arial,sans-serif;font-size:13px">' +
    lines.map(l => '<p>' + esc(l) + '</p>').join('') + '<br>' + sig + '</div>';
  const plain = lines.join('\n\n');

  const draft = GmailApp.createDraft(CONFIG.EMAIL_TO, subject, plain, {
    cc: CONFIG.EMAIL_CC.join(','),
    htmlBody: html,
    attachments: [out.xlsx.getBlob()],
  });
  const token = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('APPROVAL_' + token, JSON.stringify({
    draftId: draft.getId(), subject: subject, file: out.xlsx.getName(),
    fileUrl: out.xlsx.getUrl(), month: monthLong, status: 'pending',
  }));
  Logger.log('Draft created: %s', subject);
  return { id: draft.getId(), token: token, subject: subject };
}

/** Your default Gmail signature (needs the Gmail API advanced service). */
function getGmailSignature_() {
  try {
    const me = Session.getEffectiveUser().getEmail().toLowerCase();
    const list = Gmail.Users.Settings.SendAs.list('me').sendAs || [];
    const sa = list.find(s => s.sendAsEmail.toLowerCase() === me) || list.find(s => s.isDefault);
    if (sa && sa.signature) return sa.signature;
  } catch (e) {
    Logger.log('Could not read Gmail signature: %s', e);
  }
  return CONFIG.SIGNATURE_FALLBACK_HTML;
}

function sendChatApproval_(out, draft) {
  const webhook = PropertiesService.getScriptProperties().getProperty('CHAT_WEBHOOK_URL');
  if (!webhook) throw new Error('Script property CHAT_WEBHOOK_URL is not set.');
  const appUrl = CONFIG.WEB_APP_URL || ScriptApp.getService().getUrl();
  if (!appUrl) throw new Error('Deploy the script as a web app (Deploy > New deployment > Web app) first.');
  const m = out.metrics;
  const pct = x => (x * 100).toFixed(2) + '%';
  const card = {
    cardsV2: [{
      cardId: 'crocs-' + draft.token,
      card: {
        header: { title: 'Crocs MBR ready: ' + Utilities.formatDate(out.start, tz_(), 'MMM yyyy'),
                  subtitle: 'Email drafted, waiting for your approval' },
        sections: [{
          widgets: [
            { decoratedText: { topLabel: 'Attachment', text: out.xlsx.getName(),
                               button: { text: 'Open', onClick: { openLink: { url: out.xlsx.getUrl() } } } } },
            { decoratedText: { topLabel: 'Summary', wrapText: true,
                               text: m.parcels + ' parcels · SLA ' + pct(m.slaPct) + ' · RTS ' + m.rts +
                                     ' · Damaged ' + m.totalDmg + ' · Declared lost ' + (m.cat['Declared Lost'] || 0) } },
            { decoratedText: { topLabel: 'To', wrapText: true, text: CONFIG.EMAIL_TO } },
            { decoratedText: { topLabel: 'Cc', wrapText: true, text: CONFIG.EMAIL_CC.join(', ') } },
            { decoratedText: { topLabel: 'Subject', wrapText: true, text: draft.subject } },
            { buttonList: { buttons: [
              { text: 'Approve & send', onClick: { openLink: { url: appUrl + '?token=' + encodeURIComponent(draft.token) } } },
              { text: 'Open Google Sheet', onClick: { openLink: { url: out.ss.getUrl() } } },
            ] } },
          ],
        }],
      },
    }],
  };
  const resp = UrlFetchApp.fetch(webhook, {
    method: 'post', contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify(card), muteHttpExceptions: true,
  });
  if (resp.getResponseCode() >= 300) throw new Error('Chat webhook ' + resp.getResponseCode() + ': ' + resp.getContentText());
}

function postChatText_(text) {
  const webhook = PropertiesService.getScriptProperties().getProperty('CHAT_WEBHOOK_URL');
  if (!webhook) return;
  UrlFetchApp.fetch(webhook, { method: 'post', contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify({ text: text }), muteHttpExceptions: true });
}

/** Web app: the Chat "Approve & send" button opens this page. Nothing is sent until you click Send. */
function doGet(e) {
  const token = (e && e.parameter && e.parameter.token) || '';
  const rec = readApproval_(token);
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  let body;
  if (!rec) {
    body = '<p>This approval link is not valid.</p>';
  } else if (rec.status === 'sent') {
    body = '<p>Already sent on ' + esc(rec.sentAt) + '.</p>';
  } else {
    body =
      '<h3>Send Crocs data for ' + esc(rec.month) + '?</h3>' +
      '<p><b>To:</b> ' + esc(CONFIG.EMAIL_TO) + '<br><b>Cc:</b> ' + esc(CONFIG.EMAIL_CC.join(', ')) +
      '<br><b>Subject:</b> ' + esc(rec.subject) +
      '<br><b>Attachment:</b> <a target="_blank" href="' + esc(rec.fileUrl) + '">' + esc(rec.file) + '</a></p>' +
      '<button id="b" onclick="this.disabled=true;this.innerText=\'Sending...\';' +
      'google.script.run.withSuccessHandler(function(m){document.getElementById(\'r\').innerText=m;})' +
      '.withFailureHandler(function(err){document.getElementById(\'r\').innerText=\'Failed: \'+err.message;})' +
      '.approveSend(\'' + esc(token) + '\')">Approve &amp; send</button><p id="r"></p>';
  }
  return HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;max-width:640px">' + body + '</div>')
    .setTitle('Crocs MBR approval');
}

/** Called from the approval page. Sends the existing draft exactly as drafted. */
function approveSend(token) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rec = readApproval_(token);
    if (!rec) throw new Error('Invalid approval link.');
    if (rec.status === 'sent') return 'Already sent on ' + rec.sentAt + '.';
    const draft = GmailApp.getDraft(rec.draftId);
    if (!draft) throw new Error('The draft no longer exists in Gmail.');
    draft.send();
    rec.status = 'sent';
    rec.sentAt = Utilities.formatDate(new Date(), tz_(), 'dd MMM yyyy HH:mm');
    PropertiesService.getScriptProperties().setProperty('APPROVAL_' + token, JSON.stringify(rec));
    postChatText_('✅ Sent: ' + rec.subject + ' (' + rec.file + ') to ' + CONFIG.EMAIL_TO);
    return 'Sent to ' + CONFIG.EMAIL_TO + '.';
  } finally {
    lock.releaseLock();
  }
}

function readApproval_(token) {
  if (!token || !/^[0-9a-f-]{36}$/i.test(token)) return null;
  const raw = PropertiesService.getScriptProperties().getProperty('APPROVAL_' + token);
  return raw ? JSON.parse(raw) : null;
}

// ------------------------------------------------------------------
// Metabase
// ------------------------------------------------------------------

/**
 * Runs a SQL query in Metabase and returns every row as {column: value}.
 * Uses the normal query endpoint (/api/dataset), which only needs "create queries" access,
 * not "download results". That endpoint returns at most 2,000 rows per call, so the
 * query is fetched in pages of 2,000 using orderBy for a stable order.
 */
function queryMetabase_(sql, orderBy) {
  const key = PropertiesService.getScriptProperties().getProperty('METABASE_API_KEY');
  if (!key) throw new Error('Script property METABASE_API_KEY is not set.');
  if (CONFIG.METABASE_URL.indexOf('YOUR-METABASE-HOST') >= 0) throw new Error('Set CONFIG.METABASE_URL first.');

  const PAGE = 2000;
  const out = [];
  for (let offset = 0; ; offset += PAGE) {
    const pageSql = 'SELECT * FROM (\n' + sql + '\n) q ORDER BY ' + orderBy + ' OFFSET ' + offset + ' LIMIT ' + PAGE;
    const page = metabaseDataset_(key, pageSql);
    out.push.apply(out, page);
    if (page.length < PAGE) break;
  }
  return out;
}

function metabaseDataset_(key, sql) {
  const resp = UrlFetchApp.fetch(CONFIG.METABASE_URL + '/api/dataset', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': key },
    payload: JSON.stringify({ database: CONFIG.METABASE_DATABASE_ID, type: 'native', native: { query: sql } }),
    muteHttpExceptions: true,
  });
  const code = resp.getResponseCode();
  const text = resp.getContentText('UTF-8');
  let body = null;
  try { body = JSON.parse(text); } catch (e) { /* not JSON */ }
  const errMsg = body && (body.error || body.message) ? String(body.error || body.message).split('\n')[0] : text.slice(0, 500);
  if (code === 403 || (body && body.error_type === 'missing-required-permissions')) {
    throw new Error('Metabase refused the query (no permission) on database ' + CONFIG.METABASE_DATABASE_ID + ': ' + errMsg.slice(0, 300) +
      ' Run checkMetabaseAccess() to see what the API key can use.');
  }
  if (code >= 300 || !body) throw new Error('Metabase HTTP ' + code + ': ' + errMsg.slice(0, 500));
  if (body.status === 'failed' || body.error) throw new Error('Metabase query error: ' + errMsg.slice(0, 500));

  const cols = body.data.cols.map(c => c.name);
  return body.data.rows.map(r => {
    const o = {};
    cols.forEach((h, i) => { o[h] = r[i] === null || r[i] === undefined ? '' : r[i]; });
    return o;
  });
}

// ------------------------------------------------------------------
// Sheets output
// ------------------------------------------------------------------

function writeDataTab_(ss, rows) {
  const sh = getOrCreateSheet_(ss, 'Data');
  sh.clear();
  const n = rows.length;
  const values = rows.map(r => DATA_HEADERS.map(h => {
    if (h === 'SLA' || h === 'Month' || h === 'Category') return '';
    return convert_(h, r[h]);
  }));
  ensureSize_(sh, n + 1, DATA_HEADERS.length);
  sh.getRange(1, 1, 1, DATA_HEADERS.length).setValues([DATA_HEADERS]).setFontWeight('bold');
  if (n === 0) return;
  sh.getRange(2, 1, n, DATA_HEADERS.length).setValues(values);

  // Same row formulas as the original workbook (column M = SLA, AE = Month, AF = Category)
  const sla = '=IF(F{r}<>"Completed","Not Counted",IF(K{r}<=1,"Met","Not Met"))';
  const mon = '=IF(G{r}="","",TEXT(G{r},"mmm-yyyy"))';
  const cat = '=IF(AA{r}="DAMAGED",IF(AD{r}="NV TO REPACK AND SHIP","Damaged and Repacked",IF(AD{r}="","Damaged - Pending NV Outcome",IF(LEFT(AD{r},9)="NV LIABLE","Damaged and NV Liable","Damaged - NV Not Liable"))),IF(AA{r}="MISSING",IF(AD{r}="LOST - DECLARED","Declared Lost",IF(OR(AD{r}="FOUND - INBOUND",AD{r}="CUSTOMER RECEIVED"),"Found and Completed","Search In Progress")),IF(AA{r}="PARCEL EXCEPTION",IF(OR(AB{r}="INACCURATE ADDRESS",AB{r}="RESTRICTED ZONES"),"Inaccurate Address",IF(AB{r}="DISPUTED ORDER INFO","Disputed Order Info",IF(AB{r}="COMPLETED ORDER","Customer Request","Other Parcel Exception"))),"")))';
  const fM = [], fAE = [];
  for (let r = 2; r <= n + 1; r++) {
    fM.push([sla.split('{r}').join(r)]);
    fAE.push([mon.split('{r}').join(r), cat.split('{r}').join(r)]);
  }
  sh.getRange(2, 13, n, 1).setFormulas(fM);
  sh.getRange(2, 31, n, 2).setFormulas(fAE);

  ['G', 'H', 'J', 'Q', 'U', 'Y', 'AC'].forEach(c => sh.getRange(c + '2:' + c).setNumberFormat('dd/mm/yyyy'));
  sh.getRange('I2:I').setNumberFormat('dd/mm/yyyy hh:mm:ss');
  sh.getRange('B2:B').setNumberFormat('0');
  sh.setFrozenRows(1);
}

function writeSummaryTab_(ss, start, end, n) {
  const tab = Utilities.formatDate(start, tz_(), CONFIG.SUMMARY_TAB_FORMAT);
  const key = Utilities.formatDate(start, tz_(), 'MMM-yyyy'); // matches Data!AE text, e.g. "Nov-2026"
  const sh = getOrCreateSheet_(ss, tab);
  sh.clear();
  const last = Math.max(n + 1, 2);
  const AE = 'Data!$AE$2:$AE$' + last, AF = 'Data!$AF$2:$AF$' + last;
  const cnt = c => '=COUNTIFS(' + AE + ',"' + key + '",' + AF + ',"' + c + '")';

  const put = (a1, v) => sh.getRange(a1).setValue(v);
  put('A1', 'Data Date Start Range'); put('B1', Utilities.formatDate(start, tz_(), 'dd/MM/yyyy'));
  put('A2', 'Data Date End Range');   put('B2', Utilities.formatDate(end, tz_(), 'dd/MM/yyyy'));
  sh.getRange('B1:B2').setNumberFormat('@');

  put('A4', 'Parcel Exceptions'); put('B4', 'Count');
  PE_CATS.forEach((c, i) => { put('A' + (5 + i), c); put('B' + (5 + i), cnt(c)); });
  put('A11', 'Total Parcel Exception'); put('B11', '=SUM(B5:B10)');

  put('A13', 'Lost'); put('B13', 'Count');
  LOST_CATS.forEach((c, i) => { put('A' + (14 + i), c); put('B' + (14 + i), cnt(c)); });
  put('A17', 'Total Lost'); put('B17', '=SUM(B14:B16)');

  put('E4', 'Damaged'); put('F4', 'Count');
  DMG_CATS.forEach((c, i) => { put('E' + (5 + i), c); put('F' + (5 + i), cnt(c)); });
  put('E9', 'Total'); put('F9', '=SUM(F5:F8)');

  put('E11', 'Returned to Sender'); put('F11', 'Count');
  put('E12', 'Total RTS'); put('F12', '=COUNTIFS(' + AE + ',"' + key + '",Data!$D$2:$D$' + last + ',1)');

  sh.getRange('A20:G20').setValues([['Monthly Summary', 'Met', 'Unmet', 'SLA %', 'Total', 'Damage Rate', 'Lost Rate']]);
  put('A21', 'Grand Total');
  put('B21', '=COUNTIFS(' + AE + ',"' + key + '",Data!$F$2:$F$' + last + ',"Completed",Data!$M$2:$M$' + last + ',"Met")');
  put('C21', '=COUNTIFS(' + AE + ',"' + key + '",Data!$F$2:$F$' + last + ',"Completed",Data!$M$2:$M$' + last + ',"Not Met")');
  put('D21', '=IFERROR(B21/E21,0)');
  put('E21', '=B21+C21');
  put('F21', '=IFERROR(F9/E21,0)');
  put('G21', '=IFERROR(B16/E21,0)');
  sh.getRange('D21:G21').setNumberFormat('0.00%');
  sh.getRange('E21').setNumberFormat('0');

  ['A4:B4', 'A13:B13', 'E4:F4', 'E11:F11', 'A20:G20'].forEach(a => sh.getRange(a).setFontWeight('bold').setBackground('#d9e1f2'));
  ['A11:B11', 'A17:B17', 'E9:F9', 'A21:G21'].forEach(a => sh.getRange(a).setFontWeight('bold'));
  sh.autoResizeColumns(1, 7);

  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
}

function upsertTrackerRow_(start, end, m, fileUrl) {
  const ss = getTracker_();
  const sh = getOrCreateSheet_(ss, CONFIG.TRACKER_TAB);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, TRACKER_HEADERS.length).setValues([TRACKER_HEADERS]).setFontWeight('bold').setBackground('#d9e1f2');
    sh.setFrozenRows(1);
    sh.setFrozenColumns(1);
  }
  const label = Utilities.formatDate(start, tz_(), 'MMM-yyyy');

  // find existing row for this month (column A holds "Nov-2026" as text)
  const lastRow = sh.getLastRow();
  let target = -1;
  if (lastRow > 1) {
    target = sh.getRange(2, 1, lastRow - 1, 1).getDisplayValues().map(r => r[0]).indexOf(label);
    if (target >= 0) target += 2;
  }
  const isNew = target < 0;
  if (isNew) target = lastRow + 1;

  // Counts come from Metabase; totals and rates are formulas on the same row.
  // Columns: E:J parcel exceptions, K total, L:N lost, O total, P:S damaged, T total,
  //          U RTS, V Met, W Unmet, X SLA %, Y Total completed, Z Damage rate, AA Lost rate
  const r = target;
  const row = [label, start, end, m.parcels]
    .concat(PE_CATS.map(c => m.cat[c] || 0), ['=SUM(E' + r + ':J' + r + ')'],
      LOST_CATS.map(c => m.cat[c] || 0), ['=SUM(L' + r + ':N' + r + ')'],
      DMG_CATS.map(c => m.cat[c] || 0), ['=SUM(P' + r + ':S' + r + ')'],
      [m.rts, m.met, m.unmet,
       '=IF(Y' + r + '=0,0,V' + r + '/Y' + r + ')',
       '=V' + r + '+W' + r,
       '=IF(Y' + r + '=0,0,T' + r + '/Y' + r + ')',
       '=IF(Y' + r + '=0,0,N' + r + '/Y' + r + ')',
       fileUrl ? '=HYPERLINK("' + fileUrl + '","Open")' : '', new Date()]);
  if (!isNew && !fileUrl) {
    // keep an existing report link when this run didn't create a file (e.g. backfill)
    row[row.length - 2] = sh.getRange(target, row.length - 1).getFormula() || sh.getRange(target, row.length - 1).getValue();
  }
  sh.getRange(target, 1).setNumberFormat('@');
  sh.getRange(target, 1, 1, row.length).setValues([row]);

  // keep months in date order (Sheets adjusts the same-row formulas when rows move)
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, TRACKER_HEADERS.length).sort({ column: 2, ascending: true });

  const c = h => TRACKER_HEADERS.indexOf(h) + 1;
  sh.getRange(2, c('Data Start'), sh.getMaxRows() - 1, 2).setNumberFormat('dd/mm/yyyy');
  ['SLA %', 'Damage Rate', 'Lost Rate'].forEach(h => sh.getRange(2, c(h), sh.getMaxRows() - 1, 1).setNumberFormat('0.00%'));
  sh.getRange(2, c('Last Refreshed'), sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
}

// ------------------------------------------------------------------
// Metrics (same rules as the workbook formulas)
// ------------------------------------------------------------------

function categorize_(r) {
  const t = r.last_pets_type || '', st = r.last_pets_subtype || '', oc = r.last_pets_outcome || '';
  if (t === 'DAMAGED') {
    if (oc === 'NV TO REPACK AND SHIP') return 'Damaged and Repacked';
    if (oc === '') return 'Damaged - Pending NV Outcome';
    if (oc.slice(0, 9) === 'NV LIABLE') return 'Damaged and NV Liable';
    return 'Damaged - NV Not Liable';
  }
  if (t === 'MISSING') {
    if (oc === 'LOST - DECLARED') return 'Declared Lost';
    if (oc === 'FOUND - INBOUND' || oc === 'CUSTOMER RECEIVED') return 'Found and Completed';
    return 'Search In Progress';
  }
  if (t === 'PARCEL EXCEPTION') {
    if (st === 'INACCURATE ADDRESS' || st === 'RESTRICTED ZONES') return 'Inaccurate Address';
    if (st === 'DISPUTED ORDER INFO') return 'Disputed Order Info';
    if (st === 'COMPLETED ORDER') return 'Customer Request';
    return 'Other Parcel Exception';
  }
  return '';
}

function computeMetrics_(rows) {
  const m = { parcels: rows.length, cat: {}, rts: 0, met: 0, unmet: 0 };
  rows.forEach(r => {
    const c = categorize_(r);
    if (c) m.cat[c] = (m.cat[c] || 0) + 1;
    if (Number(r.rts_flag) === 1) m.rts++;
    if (r.granular_status === 'Completed') {
      // Excel: IF(K<=1,"Met","Not Met") – a blank K counts as 0, i.e. Met
      const k = r.days_to_first_valid_delivery_attempt === '' ? 0 : Number(r.days_to_first_valid_delivery_attempt);
      if (k <= 1) m.met++; else m.unmet++;
    }
  });
  const sum = cats => cats.reduce((a, c) => a + (m.cat[c] || 0), 0);
  m.totalPE = sum(PE_CATS);
  m.totalLost = sum(LOST_CATS);
  m.totalDmg = sum(DMG_CATS);
  m.completed = m.met + m.unmet;
  m.slaPct = m.completed ? m.met / m.completed : 0;
  m.dmgRate = m.completed ? m.totalDmg / m.completed : 0;
  m.lostRate = m.completed ? (m.cat['Declared Lost'] || 0) / m.completed : 0;
  return m;
}

// ------------------------------------------------------------------
// Helpers
// ------------------------------------------------------------------

function tz_() { return Session.getScriptTimeZone() || 'Asia/Singapore'; }

function convert_(h, v) {
  if (v === undefined || v === null || v === '') return '';
  if (NUMBER_COLS.indexOf(h) >= 0) { const x = Number(v); return isNaN(x) ? v : x; }
  if (DATE_COLS.indexOf(h) >= 0 || DATETIME_COLS.indexOf(h) >= 0) {
    const mt = String(v).match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}):(\d{2}))?/);
    if (!mt) return v;
    return new Date(+mt[1], +mt[2] - 1, +mt[3], +(mt[4] || 0), +(mt[5] || 0), +(mt[6] || 0));
  }
  return v;
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function getOrCreateSpreadsheet_(folder, name) {
  const it = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName() === name && !f.isTrashed()) return SpreadsheetApp.openById(f.getId());
  }
  const ss = SpreadsheetApp.create(name);
  DriveApp.getFileById(ss.getId()).moveTo(folder);
  return ss;
}

function getOrCreateSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const def = ss.getSheetByName('Sheet1');
    if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  }
  return sh;
}

function ensureSize_(sh, rows, cols) {
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
}

function getTracker_() {
  const props = PropertiesService.getScriptProperties();
  const id = CONFIG.TRACKER_SPREADSHEET_ID || props.getProperty('TRACKER_SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const root = DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
  const ss = getOrCreateSpreadsheet_(root, CONFIG.TRACKER_NAME);
  props.setProperty('TRACKER_SPREADSHEET_ID', ss.getId());
  return ss;
}

function saveXlsxCopy_(ss, folder, name) {
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName(name + '.xlsx');
  const old = folder.getFilesByName(name + '.xlsx');
  while (old.hasNext()) old.next().setTrashed(true);
  return folder.createFile(blob);
}

/** Posts a failure alert to Google Chat. Returns true if the message was delivered. */
function notifyFailure_(e, month) {
  const webhook = PropertiesService.getScriptProperties().getProperty('CHAT_WEBHOOK_URL');
  if (!webhook) return false;
  const msg = (e && e.message) || String(e);
  const text = '⚠️ *Crocs MBR automation failed* (' + Utilities.formatDate(month, tz_(), 'MMM yyyy') + ')\n' +
    msg.slice(0, 1500) + '\n\nNo email was drafted or sent. Fix the issue, then run runForMonth(\'' +
    Utilities.formatDate(month, tz_(), 'yyyy-MM') + '\') from the Apps Script editor.';
  try {
    const resp = UrlFetchApp.fetch(webhook, { method: 'post', contentType: 'application/json; charset=UTF-8',
      payload: JSON.stringify({ text: text }), muteHttpExceptions: true });
    return resp.getResponseCode() < 300;
  } catch (err) {
    Logger.log('Could not post failure to Chat: %s', err);
    return false;
  }
}

// ------------------------------------------------------------------
// SQL (verified against the Nov-2026 workbook: 6,586 parcels, 60 RTS, 3,418/3,419 SLA met)
//   - month = pickup date (falls back to inbound date when there is no pickup scan)
//   - SLA days = working days Mon–Sat from pickup date to first valid delivery attempt
// ------------------------------------------------------------------
const DETAIL_SQL = `
WITH o AS (
  SELECT
    om.order_id, om.tracking_id, om.shipper_id, om.delivery_type, om.rts_flag,
    h.name AS dest_station, om.granular_status,
    DATE(COALESCE(om.pickup_datetime, om.inbound_datetime)) AS pickup_date,
    DATE(om.inbound_datetime) AS inbound_date,
    om.inbound_datetime,
    DATE(COALESCE(om.delivery_success_datetime,
         CASE WHEN om.last_valid_rts_attempt_status = 'Success' THEN om.last_valid_rts_attempt_datetime END)) AS delivery_success_date,
    om.delivery_attempts,
    DATE(om.first_valid_delivery_attempt_datetime)  AS a1_date, om.first_valid_delivery_attempt_status  AS a1_status, om.first_valid_delivery_failure_reason_id  AS a1_fr,
    DATE(om.second_valid_delivery_attempt_datetime) AS a2_date, om.second_valid_delivery_attempt_status AS a2_status, om.second_valid_delivery_failure_reason_id AS a2_fr,
    DATE(om.third_valid_delivery_attempt_datetime)  AS a3_date, om.third_valid_delivery_attempt_status  AS a3_status, om.third_valid_delivery_failure_reason_id  AS a3_fr
  FROM sg_views.order_milestones om
  LEFT JOIN sg_views.hubs_enriched h ON h.id = om.dest_hub_id
  WHERE om.shipper_id = {{SHIPPER_ID}}
    AND om.created_month >= '{{CREATED_FROM}}'
),
m AS (
  SELECT * FROM o
  WHERE pickup_date BETWEEN DATE '{{START}}' AND DATE '{{END}}'
),
p AS (
  SELECT order_id, type, sub_type, outcome, resolution_datetime,
         ROW_NUMBER() OVER (PARTITION BY order_id ORDER BY creation_datetime DESC, id DESC) AS rn
  FROM sg_views.pets_tickets_enriched
  WHERE shipper_id = {{SHIPPER_ID}}
    AND created_month >= '{{CREATED_FROM}}'
)
SELECT
  m.tracking_id,
  m.shipper_id,
  m.delivery_type,
  m.rts_flag,
  m.dest_station,
  m.granular_status,
  CAST(m.pickup_date AS VARCHAR) AS pickup_date,
  CAST(m.inbound_date AS VARCHAR) AS inbound_date,
  DATE_FORMAT(m.inbound_datetime, '%Y-%m-%d %H:%i:%s') AS inbound_datetime,
  CAST(m.delivery_success_date AS VARCHAR) AS delivery_success_date,
  CASE WHEN m.a1_date IS NULL THEN NULL WHEN m.a1_date <= m.pickup_date THEN 0
       ELSE CARDINALITY(FILTER(SEQUENCE(DATE_ADD('day', 1, m.pickup_date), m.a1_date), x -> DAY_OF_WEEK(x) <> 7)) END
    AS days_to_first_valid_delivery_attempt,
  CASE WHEN m.delivery_success_date IS NULL THEN NULL WHEN m.delivery_success_date <= m.pickup_date THEN 0
       ELSE CARDINALITY(FILTER(SEQUENCE(DATE_ADD('day', 1, m.pickup_date), m.delivery_success_date), x -> DAY_OF_WEEK(x) <> 7)) END
    AS days_to_delivery_success,
  m.delivery_attempts,
  CASE WHEN m.a1_date IS NOT NULL THEN 1 END AS delivery_attempt_1,
  m.a1_status AS delivery_attempt_1_status,
  CAST(m.a1_date AS VARCHAR) AS delivery_attempt_1_date,
  f1.description AS delivery_attempt_1_failure_reason,
  CASE WHEN m.a2_date IS NOT NULL THEN 2 END AS delivery_attempt_2,
  m.a2_status AS delivery_attempt_2_status,
  CAST(m.a2_date AS VARCHAR) AS delivery_attempt_2_date,
  f2.description AS delivery_attempt_2_failure_reason,
  CASE WHEN m.a3_date IS NOT NULL THEN 3 END AS delivery_attempt_3,
  m.a3_status AS delivery_attempt_3_status,
  CAST(m.a3_date AS VARCHAR) AS delivery_attempt_3_date,
  f3.description AS delivery_attempt_3_failure_reason,
  p.type AS last_pets_type,
  p.sub_type AS last_pets_subtype,
  CAST(DATE(p.resolution_datetime) AS VARCHAR) AS last_pets_resolution_date,
  p.outcome AS last_pets_outcome
FROM m
LEFT JOIN p ON p.order_id = m.order_id AND p.rn = 1
LEFT JOIN datalake_driver_prod_gl.failure_reasons f1 ON f1.id = m.a1_fr
LEFT JOIN datalake_driver_prod_gl.failure_reasons f2 ON f2.id = m.a2_fr
LEFT JOIN datalake_driver_prod_gl.failure_reasons f3 ON f3.id = m.a3_fr
`;  // sorted and paged by queryMetabase_

