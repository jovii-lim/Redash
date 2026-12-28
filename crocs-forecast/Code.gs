/**
 * Maersk Crocs Monthly Forecast
 *
 * Two separate schedules, Singapore time:
 *
 *   checkForecastEmail – every hour from 9am to 7pm, in the last two weeks of the month (and on the 1st)
 *     Looks in Gmail for "Maersk Crocs forecast <MMM yyyy>" emails, puts the daily forecast in that month's tab,
 *     replies to the email ("Noted with thanks") and posts in Google Chat.
 *
 *   nightlyRun – every night at about 12:30am
 *     Fills in orders created per day (up to yesterday) and delivery completed from Redash.
 *
 * Either one emails you if something needs your attention.
 * Redash is read-only here: the script runs one SELECT and never saves or changes anything.
 *
 * One-time setup: add the script properties REDASH_API_KEY and GCHAT_WEBHOOK_URL, add the
 * "Gmail API" service (the + next to Services), then run "setup" once.
 */

// ─────────────────────────────── Settings ───────────────────────────────
var CONFIG = {
  SPREADSHEET_ID: '1fwAkNiuS4sydYeUSD9QMU7i5LuyUVJJtWzc5rIsGMCo',   // Maersk Crocs Monthly Forecast
  START_MONTH: '2027-01',             // first month to track

  // Forecast emails are checked, and replied to, only in the last this-many days of each month (and on the 1st,
  // for an email that came late on the last day), from FORECAST_FROM_HOUR up to FORECAST_TO_HOUR (24-hour clock)
  FORECAST_CHECK_LAST_DAYS: 14,
  FORECAST_FROM_HOUR: 9,
  FORECAST_TO_HOUR: 19,

  // Forecast emails: subject must contain these words, sender must be from one of these domains
  GMAIL_QUERY: 'subject:(crocs forecast) newer_than:60d',
  ALLOWED_SENDER_DOMAINS: ['maersk.com', 'ninjavan.co'],

  // After a forecast is filled in, reply-all to the email with your Gmail signature
  REPLY_TO_FORECAST: true,
  REPLY_DOMAINS: ['maersk.com'],      // only ever reply to senders from here
  REPLY_TEXT: 'Noted with thanks.',

  REDASH_BASE_URL: 'https://redash-sg.ninjavan.co',
  REDASH_DATA_SOURCE_ID: 1,           // Core (SG)
  SHIPPER_ID: 11523390,               // MAERSK CROCS

  TIME_ZONE: 'Asia/Singapore',
  RUN_HOUR: 0,                        // nightly orders run: Google starts within 15 min either side of 00:30
  RUN_MINUTE: 30
};

var MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
var FIRST_ROW = 6;                    // row of the 1st of the month in every month tab
var NUM = '#,##0';
var PCT = '0.0%;[Red]-0.0%';

// ─────────────────────────────── Entry points ───────────────────────────────

/** Run once: checks the connections, sets both schedules, then does a first run. Run again after changing the schedule. */
function setup() {
  if (CONFIG.REPLY_TO_FORECAST) signature_();   // stops here with instructions if the Gmail API service is missing
  var last7 = fetchDailyOrders_(addDays_(today_(), -7), today_());
  var total = Object.keys(last7).reduce(function (sum, d) { return sum + last7[d].created; }, 0);
  Logger.log('Redash OK: ' + total + ' Maersk Crocs orders created in the last 7 days.');

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['nightlyRun', 'checkForecastEmail'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('nightlyRun').timeBased().everyDays(1).atHour(CONFIG.RUN_HOUR).nearMinute(CONFIG.RUN_MINUTE)
    .inTimezone(CONFIG.TIME_ZONE).create();
  ScriptApp.newTrigger('checkForecastEmail').timeBased().everyHours(1).create();

  runNow();
  Logger.log('Done. Both schedules are set. Sheet: https://docs.google.com/spreadsheets/d/' + CONFIG.SPREADSHEET_ID);
}

/** Schedule 1, hourly: forecast emails. Does nothing outside the allowed days and hours. */
function checkForecastEmail() {
  if (inForecastDays_(today_()) && inForecastHours_()) forecastStep_();
}

/** Schedule 2, nightly: orders created and delivery completed from Redash. */
function nightlyRun() {
  withAlerts_('Pulling orders from Redash', function (ss) { fillActuals_(ss); return []; });
}

/** Run by hand to do both right away, on any date. Emails are still only checked and replied to from 9am to 7pm. */
function runNow() {
  nightlyRun();
  if (inForecastHours_()) forecastStep_();
  else Logger.log('Forecast emails not checked: it is outside ' + CONFIG.FORECAST_FROM_HOUR + ':00-' + CONFIG.FORECAST_TO_HOUR + ':00.');
}

function forecastStep_() {
  // Never let two runs overlap, so the same email can't be replied to twice.
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    withAlerts_('Reading the forecast email', importForecasts_);
  } finally {
    lock.releaseLock();
  }
}

/** Runs one step and emails you about anything it could not do. */
function withAlerts_(what, step) {
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID), problems;
  try { problems = step(ss); } catch (e) { problems = [what + ' failed: ' + e.message]; }
  if (!problems.length) return;
  Logger.log(problems.join('\n'));
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Maersk Crocs forecast sheet needs attention',
    problems.join('\n\n') + '\n\nSheet: ' + ss.getUrl());
}

function inForecastDays_(today) {
  var day = Number(today.slice(8));
  return day === 1 || day > daysInMonth_(monthKey_(today)) - CONFIG.FORECAST_CHECK_LAST_DAYS;
}

function inForecastHours_() {
  var hour = Number(Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, 'H'));
  return hour >= CONFIG.FORECAST_FROM_HOUR && hour < CONFIG.FORECAST_TO_HOUR;
}

// ─────────────────────────────── Forecast emails ───────────────────────────────

/** Applies each new forecast email once, oldest first, so a revised forecast replaces the earlier one. */
function importForecasts_(ss) {
  var props = PropertiesService.getScriptProperties();
  var done = JSON.parse(props.getProperty('PROCESSED_EMAILS') || '[]');
  var problems = [], messages = [], filled = {};

  GmailApp.search(CONFIG.GMAIL_QUERY, 0, 50).forEach(function (thread) {
    thread.getMessages().forEach(function (m) {
      if (done.indexOf(m.getId()) < 0 && isAllowedSender_(m.getFrom())) messages.push(m);
    });
  });
  messages.sort(function (a, b) { return a.getDate() - b.getDate(); });

  messages.forEach(function (m) {
    var isReply = /^\s*re\s*:/i.test(m.getSubject());
    var result = parseForecast_(m.getSubject(), m.getBody(), m.getDate());
    if (result.values) {
      if (result.month >= CONFIG.START_MONTH) {
        var tab = monthTab_(ss, result.month);
        filled[result.month] = { values: result.values, tab: tab, message: m };
        writeForecast_(tab, result.values);
        Logger.log('Forecast loaded for ' + result.month + ' from "' + m.getSubject() + '"');
      }
    } else if (!isReply || result.found) {
      // A reply with no table is just conversation. Anything else is worth a look.
      problems.push('Could not read the forecast in the email "' + m.getSubject() + '" (' +
        Utilities.formatDate(m.getDate(), CONFIG.TIME_ZONE, 'd MMM yyyy') + '): ' + result.error +
        ' Please type that forecast into the sheet by hand.');
    }
    done.push(m.getId());
    props.setProperty('PROCESSED_EMAILS', JSON.stringify(done.slice(-200)));
  });

  if (Object.keys(filled).length) writeSummary_(ss);

  // One reply and one chat message per month filled in this run, for the latest forecast.
  Object.keys(filled).sort().forEach(function (month) {
    var f = filled[month], repliedTo = '';
    try {
      if (CONFIG.REPLY_TO_FORECAST) repliedTo = replyToForecast_(f.message);
    } catch (e) {
      problems.push('The ' + monthLabel_(month) + ' forecast is filled in, but the reply email was not sent: ' + e.message +
        ' Please reply by hand.');
    }
    notifyChat_(forecastMessage_(month, f.values, ss.getUrl() + '#gid=' + f.tab.getSheetId(), repliedTo));
  });

  // Say so once if a month has started without a forecast.
  var month = monthKey_(today_());
  if (month >= CONFIG.START_MONTH && props.getProperty('NO_FORECAST_ALERT') !== month) {
    var values = monthTab_(ss, month).getRange(FIRST_ROW, 3, daysInMonth_(month), 1).getValues();
    if (values.every(function (r) { return r[0] === ''; })) {
      problems.push('No forecast email found yet for ' + monthLabel_(month) + '. If it arrives by 7pm today it will load by itself. ' +
        'After that, open the script and run "runNow" between 9am and 7pm to load it.');
      props.setProperty('NO_FORECAST_ALERT', month);
    }
  }
  return problems;
}

function isAllowedSender_(from) {
  return domainIn_(addresses_(from).pop() || '', CONFIG.ALLOWED_SENDER_DOMAINS);
}

function domainIn_(address, domains) {
  var domain = address.split('@').pop();
  return domains.some(function (d) { return domain === d || domain.slice(-d.length - 1) === '.' + d; });
}

/**
 * Finds the daily forecast table in an email. Works with dates across (as Maersk sends it) or down.
 * Returns {month: 'yyyy-MM', values: [one per day]} or {error, found: how many days were read}.
 */
function parseForecast_(subject, html, sentDate) {
  if (!/^\s*fwd?\s*:/i.test(subject)) html = stripQuoted_(html);
  var byMonth = {};
  function add(date, text) {
    if (!/^\d[\d,]*(\.\d+)?$/.test(text)) return;
    (byMonth[date.month] = byMonth[date.month] || {})[date.day] = Math.round(Number(text.replace(/,/g, '')));
  }

  (html.match(/<table[\s\S]*?<\/table>/gi) || []).forEach(function (table) {
    var rows = (table.match(/<tr[\s\S]*?<\/tr>/gi) || []).map(function (tr) {
      return (tr.match(/<t[dh][\s\S]*?<\/t[dh]>/gi) || []).map(cellText_);
    });
    rows.forEach(function (row, r) {
      var dates = row.map(parseDayMonth_);
      var count = dates.filter(Boolean).length;
      if (count > 1 && rows[r + 1]) {
        dates.forEach(function (d, c) { if (d) add(d, rows[r + 1][c] || ''); });
      } else if (count === 1) {
        var at = dates.findIndex(Boolean);
        var value = row.slice(at + 1).filter(function (t) { return /^\d[\d,]*(\.\d+)?$/.test(t); })[0];
        if (value) add(dates[at], value);
      }
    });
  });

  var best = Object.keys(byMonth).sort(function (a, b) {
    return Object.keys(byMonth[b]).length - Object.keys(byMonth[a]).length;
  })[0];
  if (!best) return { error: 'no table with dates and numbers was found (it may be a picture or an attachment).', found: 0 };

  var month = yearFor_(Number(best), subject, sentDate) + '-' + pad_(Number(best));
  var values = [];
  for (var d = 1; d <= daysInMonth_(month); d++) {
    if (byMonth[best][d] === undefined) {
      return { error: 'the ' + d + ' ' + monthLabel_(month) + ' figure is missing.', found: Object.keys(byMonth[best]).length };
    }
    values.push(byMonth[best][d]);
  }
  return { month: month, values: values };
}

/** Year from the subject ("Jan 2027"); without one, the year that puts the month closest to the email date. */
function yearFor_(monthNo, subject, sentDate) {
  var m = /\b(20\d\d)\b/.exec(subject);
  if (m) return Number(m[1]);
  var sent = Utilities.formatDate(sentDate, CONFIG.TIME_ZONE, 'yyyy-MM').split('-').map(Number);
  var gap = monthNo - sent[1];
  return sent[0] + (gap < -6 ? 1 : gap > 6 ? -1 : 0);
}

/** "1-Jan", "01 Jan 2027", "1 January" -> {day, month} */
function parseDayMonth_(text) {
  var m = /^(\d{1,2})[\s\-\/]*([a-z]{3,9})\.?([\s\-\/,]*\d{2,4})?$/i.exec(text);
  var month = m ? MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()) + 1 : 0;
  return month ? { day: Number(m[1]), month: month } : null;
}

function cellText_(html) {
  return html.replace(/<[^>]+>/g, ' ').replace(/&nbsp;|&#160;|\u00a0/gi, ' ').replace(/\s+/g, ' ').trim();
}

/** Drops the older email quoted under a reply, so an old table can't overwrite a newer one. */
function stripQuoted_(html) {
  var at = html.search(/<blockquote|class="?gmail_quote|id="?(x_)*(divRplyFwdMsg|appendonsend)/i);
  return at < 0 ? html : html.slice(0, at);
}

// ─────────────────────────────── Reply to the forecast email ───────────────────────────────

/**
 * Replies to all on the forecast email. Returns the name greeted, or '' if no reply was needed
 * (you already replied, or the forecast came from a colleague).
 */
function replyToForecast_(m) {
  var me = Session.getEffectiveUser().getEmail().toLowerCase();
  var alreadyReplied = m.getThread().getMessages().some(function (other) {
    return other.getDate() > m.getDate() && !other.isDraft() && addresses_(other.getFrom())[0] === me;
  });
  if (alreadyReplied) return '';

  // Emails through a Google Group show the group as the sender; the real one is in these headers.
  var candidates = addresses_([m.getHeader('X-Original-Sender'), m.getReplyTo(), m.getFrom()].join(','));
  var sender = candidates.filter(function (a) { return domainIn_(a, CONFIG.REPLY_DOMAINS); })[0];
  if (!sender) {
    if (domainIn_(addresses_(m.getFrom())[0] || '', ['ninjavan.co']) && !/ via /i.test(m.getFrom())) return '';
    throw new Error('could not tell who sent it.');
  }

  var cc = addresses_(m.getTo() + ',' + m.getCc()).filter(function (a, i, all) {
    return a !== me && a !== sender && all.indexOf(a) === i;
  });
  var name = greetingName_(m.getFrom(), m.getBody());
  var html = '<div>Hi ' + escapeHtml_(name) + ',</div><div>' + escapeHtml_(CONFIG.REPLY_TEXT) + '</div><br>' + signature_();
  var subject = /^\s*re\s*:/i.test(m.getSubject()) ? m.getSubject() : 'Re: ' + m.getSubject();
  var id = m.getHeader('Message-ID') || m.getHeader('Message-Id');

  var mime = ['From: ' + me, 'To: ' + sender]
    .concat(cc.length ? ['Cc: ' + cc.join(', ')] : [])
    .concat(['Subject: =?UTF-8?B?' + Utilities.base64Encode(subject, Utilities.Charset.UTF_8) + '?='])
    .concat(id ? ['In-Reply-To: ' + id, 'References: ' + id] : [])
    .concat(['MIME-Version: 1.0', 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '',
      Utilities.base64Encode(html, Utilities.Charset.UTF_8).replace(/(.{76})/g, '$1\r\n')]).join('\r\n');
  Gmail.Users.Messages.send({ raw: Utilities.base64EncodeWebSafe(mime, Utilities.Charset.UTF_8), threadId: m.getThread().getId() }, 'me');
  Logger.log('Replied to ' + name);
  return name;
}

/** Your default Gmail signature, exactly as set in Gmail. */
function signature_() {
  if (typeof Gmail === 'undefined') {
    throw new Error('the Gmail API service is not added. In the script editor click + next to Services, choose Gmail API, then Add.');
  }
  var signature = (Gmail.Users.Settings.SendAs.list('me').sendAs.filter(function (s) { return s.isDefault; })[0] || {}).signature;
  if (!signature) throw new Error('no signature is set in Gmail (Settings > General > Signature).');
  return signature;
}

/** The first name they sign off with (the line after "Regards,") if it is part of their name, else their full name. */
function greetingName_(from, html) {
  function plain(t) { return t.replace(/[\u2018\u2019]|&rsquo;|&#821[67];|&#39;/g, "'"); }
  var full = plain(from.replace(/<[^>]*>\s*$/, '')).replace(/\s+via\s.*$/i, '').replace(/^[\s"']+|[\s"']+$/g, '');
  var lines = plain(stripQuoted_(html)).replace(/<br[^>]*>|<\/(p|div|td|li)>/gi, '\u0001').split('\u0001')
    .map(cellText_).filter(Boolean);
  var at = lines.findIndex(function (l) { return /^((best|kind|warm|thanks and|thanks &amp;) )?regards\s*,?$/i.test(l); });
  var first = at >= 0 && lines[at + 1] ? lines[at + 1].split(' ')[0].replace(/,$/, '') : '';
  return first && full.toLowerCase().split(/\s+/).indexOf(first.toLowerCase()) >= 0 ? first : full;
}

function addresses_(text) { return (String(text).match(/[^\s<>,;:"]+@[^\s<>,;:"]+/g) || []).map(function (a) { return a.toLowerCase(); }); }
function escapeHtml_(t) { return t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

// ─────────────────────────────── Google Chat ───────────────────────────────

function forecastMessage_(month, values, link, repliedTo) {
  var total = values.reduce(function (sum, v) { return sum + v; }, 0);
  var peak = Math.max.apply(null, values);
  return '✅ Maersk Crocs forecast for ' + monthLabel_(month) + ' is filled in.\n' +
    'Total: ' + comma_(total) + ' parcels (about ' + comma_(Math.round(total / values.length)) + ' a day)\n' +
    'Busiest day: ' + (values.indexOf(peak) + 1) + ' ' + monthLabel_(month).slice(0, 3) + ', ' + comma_(peak) + ' parcels\n' +
    (repliedTo ? 'Reply sent to ' + repliedTo + '.\n' : '') +
    '<' + link + '|Open the sheet>';
}

function comma_(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

/** Posts to Google Chat. If there is no webhook or the post fails, emails you the message instead. */
function notifyChat_(text) {
  var url = PropertiesService.getScriptProperties().getProperty('GCHAT_WEBHOOK_URL');
  var error = 'the script property GCHAT_WEBHOOK_URL is not set';
  if (url) {
    try {
      var res = UrlFetchApp.fetch(url, {
        method: 'post', contentType: 'application/json; charset=UTF-8',
        payload: JSON.stringify({ text: text }), muteHttpExceptions: true
      });
      if (res.getResponseCode() === 200) return;
      error = 'Google Chat returned ' + res.getResponseCode();
    } catch (e) {
      error = 'Google Chat could not be reached';
    }
  }
  Logger.log('Sent by email instead of Google Chat: ' + error);
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Maersk Crocs forecast filled in',
    text + '\n\n(Sent by email because ' + error + '.)');
}

// ─────────────────────────────── Actual orders from Redash ───────────────────────────────

/** Refreshes every tracked day up to yesterday, because completed numbers keep rising after the month ends. */
function fillActuals_(ss) {
  var today = today_(), start = CONFIG.START_MONTH + '-01';
  var orders = today > start ? fetchDailyOrders_(start, today) : {};
  if (today > start) {
    if (!Object.keys(orders).length) throw new Error('Redash returned no Maersk Crocs orders, so nothing was updated.');
    monthTab_(ss, monthKey_(today));
  }

  var completed = {};
  trackedMonths_(ss).forEach(function (month) {
    var rows = [], done = 0;
    for (var d = 1; d <= daysInMonth_(month); d++) {
      var date = month + '-' + pad_(d);
      if (date >= today) break;
      var o = orders[date] || { created: 0, completed: 0 };
      rows.push([o.created]);
      done += o.completed;
    }
    if (rows.length) {
      monthTab_(ss, month).getRange(FIRST_ROW, 4, rows.length, 1).setValues(rows);
      completed[month] = done;
    }
  });
  writeSummary_(ss, completed);
}

/** Orders by Singapore creation date, from startDate up to but not including endDate. */
function fetchDailyOrders_(startDate, endDate) {
  var sql =
    'select date(created_at + interval 8 hour) as created_date,\n' +
    '       count(*) as orders_created,\n' +
    "       sum(granular_status in ('Completed', 'Returned to Sender')) as delivery_completed\n" +
    'from orders\n' +
    'where global_shipper_id = ' + CONFIG.SHIPPER_ID + '\n' +
    "  and created_at >= timestamp('" + startDate + "') - interval 8 hour\n" +
    "  and created_at <  timestamp('" + endDate + "') - interval 8 hour\n" +
    'group by 1 order by 1';
  var out = {};
  redashQuery_(sql).forEach(function (r) {
    out[String(r.created_date).slice(0, 10)] = { created: Number(r.orders_created), completed: Number(r.delivery_completed) };
  });
  return out;
}

function redashFetch_(method, path, body) {
  var key = PropertiesService.getScriptProperties().getProperty('REDASH_API_KEY');
  if (!key) throw new Error('Script property REDASH_API_KEY is not set (Project Settings > Script Properties).');
  var opts = { method: method, headers: { Authorization: 'Key ' + key }, muteHttpExceptions: true };
  if (body) { opts.contentType = 'application/json'; opts.payload = JSON.stringify(body); }
  var res = UrlFetchApp.fetch(CONFIG.REDASH_BASE_URL + path, opts);
  if (res.getResponseCode() !== 200) {
    throw new Error('Redash returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  }
  return JSON.parse(res.getContentText());
}

/** Runs a one-off query (nothing is saved in Redash) and waits up to about 5 minutes for the rows. */
function redashQuery_(sql) {
  var res = redashFetch_('post', '/api/query_results', {
    data_source_id: CONFIG.REDASH_DATA_SOURCE_ID, query: sql, max_age: 0, parameters: {}
  });
  for (var i = 0; !res.query_result && i < 100; i++) {
    var job = res.job;
    if (job.status === 3) return redashFetch_('get', '/api/query_results/' + job.query_result_id).query_result.data.rows;
    if (job.status > 3) throw new Error('Redash query failed: ' + job.error);
    Utilities.sleep(3000);
    res = redashFetch_('get', '/api/jobs/' + job.id);
  }
  if (!res.query_result) throw new Error('Redash took longer than 5 minutes.');
  return res.query_result.data.rows;
}

// ─────────────────────────────── Sheet ───────────────────────────────

/** Returns the tab for a month ('2027-01' -> tab "2027_01"), building it if it isn't there yet. */
function monthTab_(ss, month) {
  var name = month.replace('-', '_');
  var sh = ss.getSheetByName(name);
  if (sh) return sh;

  sh = ss.insertSheet(name, ss.getNumSheets());
  var days = daysInMonth_(month), last = FIRST_ROW + days - 1, total = last + 1;
  var ym = month.split('-').map(Number);

  sh.getRange('A1').setValue('Maersk Crocs Monthly Forecast').setFontWeight('bold').setFontSize(11);
  sh.getRange('B3').setNumberFormat('@');
  sh.getRange('A3:B3').setValues([['Month', monthLabel_(month)]]).setFontWeight('bold');
  sh.getRange('A5:E5').setValues([['Date', 'Day', 'Forecast', 'Actual Order Created', 'Difference %']])
    .setFontWeight('bold').setBackground('#d9e1f2').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);

  var labels = [], formulas = [];
  for (var d = 1; d <= days; d++) {
    var r = FIRST_ROW + d - 1;
    labels.push([new Date(ym[0], ym[1] - 1, d), ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][new Date(ym[0], ym[1] - 1, d).getDay()]]);
    formulas.push(['=IF(OR(C' + r + '="",D' + r + '="",C' + r + '=0),"",(D' + r + '-C' + r + ')/C' + r + ')']);
  }
  sh.getRange(FIRST_ROW, 1, days, 2).setValues(labels).setHorizontalAlignment('center');
  sh.getRange(FIRST_ROW, 1, days, 1).setNumberFormat('d-mmm');
  sh.getRange(FIRST_ROW, 5, days, 1).setFormulas(formulas);

  // Total row: Difference % compares only the days that already have actual orders.
  var c = 'C' + FIRST_ROW + ':C' + last, a = 'D' + FIRST_ROW + ':D' + last;
  var toDate = 'SUMIF(' + a + ',">=0",' + c + ')';
  sh.getRange(total, 1).setValue('Grand Total');
  sh.getRange(total, 3, 1, 3).setFormulas([[
    '=IF(COUNT(' + c + ')=0,"",SUM(' + c + '))',
    '=IF(COUNT(' + a + ')=0,"",SUM(' + a + '))',
    '=IF(' + toDate + '=0,"",(SUM(' + a + ')-' + toDate + ')/' + toDate + ')'
  ]]);
  sh.getRange(total, 1, 1, 5).setFontWeight('bold').setBackground('#ffff00');

  sh.getRange(FIRST_ROW, 3, days + 1, 2).setNumberFormat(NUM).setHorizontalAlignment('right');
  sh.getRange(FIRST_ROW, 5, days + 1, 1).setNumberFormat(PCT).setHorizontalAlignment('right');
  sh.getRange(5, 1, days + 2, 5).setBorder(true, true, true, true, true, true);
  [90, 70, 90, 110, 100].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenRows(5);
  return sh;
}

function writeForecast_(sh, values) {
  sh.getRange(FIRST_ROW, 3, values.length, 1).setValues(values.map(function (v) { return [v]; }));
}

/** Months that have a tab, oldest first. */
function trackedMonths_(ss) {
  return ss.getSheets().map(function (s) { return s.getName(); })
    .filter(function (n) { return /^\d{4}_\d{2}$/.test(n); })
    .map(function (n) { return n.replace('_', '-'); })
    .filter(function (m) { return m >= CONFIG.START_MONTH; }).sort();
}

/** Refreshes the Summary tab. Without "completed" (forecast run), the Delivery Completed column is left as it is. */
function writeSummary_(ss, completed) {
  var months = trackedMonths_(ss);
  if (!months.length) return;
  var sh = ss.getSheetByName('Summary') || ss.insertSheet('Summary', 0);
  sh.getRange('A1').setValue('Summary').setFontWeight('bold');
  sh.getRange('A3:D3').setValues([['Month', 'Forecast', 'Orders Created', 'Delivery Completed']])
    .setFontWeight('bold').setBackground('#efefef');
  sh.getRange(4, 1, months.length, 1).setNumberFormat('@');
  sh.getRange(4, 2, months.length, 3).setNumberFormat(NUM);
  sh.getRange(4, 1, months.length, 3).setValues(months.map(function (month) {
    var tab = "'" + month.replace('-', '_') + "'!", total = FIRST_ROW + daysInMonth_(month);
    return [monthLabel_(month), '=' + tab + 'C' + total, '=' + tab + 'D' + total];
  }));
  if (completed) {
    sh.getRange(4, 4, months.length, 1).setValues(months.map(function (month) {
      return [completed[month] === undefined ? '' : completed[month]];
    }));
  }
}

// ─────────────────────────────── Dates (all as 'yyyy-MM-dd' / 'yyyy-MM' text) ───────────────────────────────

function today_() { return Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, 'yyyy-MM-dd'); }
function monthKey_(date) { return date.slice(0, 7); }
function pad_(n) { return ('0' + n).slice(-2); }
function daysInMonth_(month) { var p = month.split('-').map(Number); return new Date(Date.UTC(p[0], p[1], 0)).getUTCDate(); }
function addDays_(date, n) { return new Date(Date.parse(date + 'T00:00:00Z') + n * 864e5).toISOString().slice(0, 10); }
function monthLabel_(month) {
  var p = month.split('-'), m = MONTHS[Number(p[1]) - 1];
  return m.charAt(0).toUpperCase() + m.slice(1) + ' ' + p[0];
}
