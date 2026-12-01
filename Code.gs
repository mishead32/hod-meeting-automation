/**
 * HOD MEETING – AUTOMATIC ABSENCE EMAIL
 * ------------------------------------------------------------
 * Every working day, after the 10:45 AM HOD meeting on Google Meet,
 * this script:
 *   1. Asks Google Meet who joined today's meeting.
 *   2. Compares that with the "HOD List" tab.
 *   3. Emails every active HOD who did NOT join (absence notice).
 *   4. Writes everything to the "Absence Log" tab.
 *   5. Sends a short summary to the Admin email.
 *
 * Safety rules built in:
 *   - If no meeting is found for today (cancelled / not held / wrong code),
 *     NOBODY is emailed. Only the Admin gets an alert.
 *   - Sundays, holidays (Holidays tab) and people on approved leave
 *     (Approved Leave tab) are skipped.
 *   - A person is never emailed twice for the same day.
 *   - "Test Mode = YES" sends every notice to the Admin only.
 *
 * IMPORTANT: Run this from the SAME Google account that creates /
 * owns the HOD Google Meet meeting.
 */

// ---------- Tab names ----------
var TAB = {
  SETTINGS: 'Settings',
  HODS: 'HOD List',
  LEAVE: 'Approved Leave',
  HOLIDAYS: 'Holidays',
  LOG: 'Absence Log',
  RUNS: 'Run Log'
};

var DEFAULT_SUBJECT = 'Notice: Absence from Mandatory HOD Meeting';
var DEFAULT_BODY =
  'Dear [Name],\n\n' +
  "You were absent from today's mandatory HOD meeting - [Date]. Because attendance is compulsory for all " +
  'employees to review performance, productivity, and work-related challenges, a 10-point deduction has been ' +
  'applied to your performance score per management policy.\n\n' +
  'Please ensure you attend all scheduled meetings moving forward. If you had an approved absence, kindly share ' +
  'the details for our records.\n\n' +
  'Regards,\n' +
  'HR department';

// ============================================================
// MENU
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('HOD Meeting')
    .addItem('1. Set up sheets (first time only)', 'setupSheets')
    .addItem('2. Test connection to Google Meet', 'testMeetConnection')
    .addItem("3. Run today's check now", 'runTodayCheckManual')
    .addSeparator()
    .addItem('4. Turn ON daily automatic check', 'installDailyTrigger')
    .addItem('Turn OFF daily automatic check', 'removeDailyTrigger')
    .addToUi();
}

// ============================================================
// 1. SETUP – creates all tabs with headings and default values
// ============================================================
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Kolkata');

  // ---- Settings ----
  var s = getOrCreateTab_(ss, TAB.SETTINGS);
  if (s.getLastRow() === 0) {
    var rows = [
      ['Setting', 'Value', 'What to enter'],
      ['Meeting Link or Code', '', 'Paste the HOD meeting link, e.g. https://meet.google.com/abc-defg-hij (use the SAME link every day)'],
      ['Meeting Start Time', '10:45', 'For your reference only'],
      ['Run Check At', '11:45', '24-hour time (HH:MM). The check runs within about 15 minutes of this time. Keep it AFTER the meeting ends.'],
      ['Working Days', 'Mon,Tue,Wed,Thu,Fri,Sat', 'Days the meeting happens. Sunday is skipped by default.'],
      ['Admin Email', Session.getEffectiveUser().getEmail(), 'Gets the daily summary, alerts, and ALL emails while Test Mode = YES'],
      ['CC Emails', '', 'Optional. Comma-separated emails copied on every absence notice (e.g. HR head)'],
      ['Reply-To Email', '', 'Optional. If HODs reply, the reply goes here (e.g. hr@yourcompany.com)'],
      ['Sender Name', 'HR Department', 'Name shown as the sender of the email'],
      ['Test Mode', 'YES', 'YES = all notices go to Admin only (for testing). Change to NO to go live.'],
      ['Email Subject', DEFAULT_SUBJECT, 'Subject line of the absence notice'],
      ['Email Body', DEFAULT_BODY, 'Use [Name] and [Date] – they are filled in automatically']
    ];
    s.getRange(1, 1, rows.length, 3).setValues(rows);
    s.getRange('A1:C1').setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
    s.getRange('A2:A' + rows.length).setFontWeight('bold');
    s.getRange('B2:B' + rows.length).setBackground('#fff2cc');
    s.getRange('B3:B4').setNumberFormat('@'); // keep times as plain text
    s.getRange('B3').setValue('10:45');
    s.getRange('B4').setValue('11:45');
    s.getRange('B12').setWrap(true);
    s.setColumnWidth(1, 190);
    s.setColumnWidth(2, 420);
    s.setColumnWidth(3, 520);
    s.setFrozenRows(1);
  }

  // ---- HOD List ----
  var h = getOrCreateTab_(ss, TAB.HODS);
  if (h.getLastRow() === 0) {
    h.getRange(1, 1, 1, 4).setValues([['Name', 'Email', 'Name shown in Google Meet', 'Active (YES/NO)']]);
    h.getRange(2, 1, 1, 4).setValues([['Example Person', 'example@yourcompany.com', 'Example Person', 'NO']]);
    styleHeader_(h, 4);
    h.setColumnWidth(1, 200); h.setColumnWidth(2, 260); h.setColumnWidth(3, 240); h.setColumnWidth(4, 130);
  }

  // ---- Approved Leave ----
  var l = getOrCreateTab_(ss, TAB.LEAVE);
  if (l.getLastRow() === 0) {
    l.getRange(1, 1, 1, 3).setValues([['Date (DD/MM/YYYY)', 'Email', 'Reason']]);
    styleHeader_(l, 3);
    l.getRange('A2:A1000').setNumberFormat('dd/mm/yyyy');
    l.setColumnWidth(1, 150); l.setColumnWidth(2, 260); l.setColumnWidth(3, 300);
  }

  // ---- Holidays ----
  var ho = getOrCreateTab_(ss, TAB.HOLIDAYS);
  if (ho.getLastRow() === 0) {
    ho.getRange(1, 1, 1, 2).setValues([['Date (DD/MM/YYYY)', 'Holiday / reason no meeting']]);
    styleHeader_(ho, 2);
    ho.getRange('A2:A1000').setNumberFormat('dd/mm/yyyy');
    ho.setColumnWidth(1, 150); ho.setColumnWidth(2, 300);
  }

  // ---- Absence Log ----
  var lg = getOrCreateTab_(ss, TAB.LOG);
  if (lg.getLastRow() === 0) {
    lg.getRange(1, 1, 1, 6).setValues([['Meeting Date', 'Name', 'Email', 'Status', 'Logged At', 'Note']]);
    styleHeader_(lg, 6);
    lg.setColumnWidth(1, 120); lg.setColumnWidth(2, 200); lg.setColumnWidth(3, 260);
    lg.setColumnWidth(4, 170); lg.setColumnWidth(5, 160); lg.setColumnWidth(6, 320);
  }

  // ---- Run Log ----
  var r = getOrCreateTab_(ss, TAB.RUNS);
  if (r.getLastRow() === 0) {
    r.getRange(1, 1, 1, 3).setValues([['Run At', 'Meeting Date', 'Result']]);
    styleHeader_(r, 3);
    r.setColumnWidth(1, 160); r.setColumnWidth(2, 120); r.setColumnWidth(3, 600);
  }

  // Remove the blank default "Sheet1" if it is still empty
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  ss.setActiveSheet(s);
  SpreadsheetApp.getUi().alert(
    'Setup done!\n\nNext:\n' +
    '1) Settings tab: paste the meeting link in "Meeting Link or Code".\n' +
    '2) HOD List tab: add every HOD (Active = YES).\n' +
    '3) Menu HOD Meeting > 2. Test connection to Google Meet.'
  );
}

// ============================================================
// 2. TEST CONNECTION – shows recent meetings found for the code
// ============================================================
function testMeetConnection() {
  var ui = SpreadsheetApp.getUi();
  try {
    var st = getSettings_();
    var code = extractMeetingCode_(st['Meeting Link or Code']);
    var to = new Date();
    var from = new Date(to.getTime() - 7 * 24 * 3600 * 1000);
    var records = listConferenceRecords_(code, from, to);
    if (records.length === 0) {
      ui.alert('Connected to Google Meet, but no meetings were found for code "' + code +
        '" in the last 7 days.\n\nCheck that:\n- the link in Settings is the HOD meeting link\n' +
        '- this Google account is the one that created / owns that meeting\n- the meeting actually happened in the last 7 days');
      return;
    }
    var tz = Session.getScriptTimeZone();
    var lines = records.slice(0, 10).map(function (rec) {
      var n = listParticipants_(rec.name).length;
      return '• ' + Utilities.formatDate(new Date(rec.startTime), tz, 'dd MMM yyyy, hh:mm a') + '  –  ' + n + ' participant(s)';
    });
    ui.alert('Connection works!\n\nMeetings found for "' + code + '" in the last 7 days:\n\n' + lines.join('\n'));
  } catch (e) {
    ui.alert('Problem:\n\n' + e.message);
  }
}

// ============================================================
// 3. RUN NOW (manual) and the DAILY TRIGGER entry point
// ============================================================
function runTodayCheckManual() {
  var ui = SpreadsheetApp.getUi();
  var st = getSettings_();
  var testMode = isYes_(st['Test Mode']);
  var resp = ui.alert('Run today\'s check now?',
    testMode ? 'Test Mode is ON – notices will go to the Admin email only.'
             : 'Test Mode is OFF – absence emails WILL be sent to the HODs who did not join.',
    ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  try {
    var result = runCheck_(new Date());
    ui.alert('Done.\n\n' + result);
  } catch (e) {
    ui.alert('Problem:\n\n' + e.message);
  }
}

/** Called automatically every day by the time trigger. */
function dailyCheck() {
  try {
    runCheck_(new Date());
  } catch (e) {
    var dateKey = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    logRun_(dateKey, 'ERROR: ' + e.message);
    try {
      var st = getSettings_();
      if (st['Admin Email']) {
        MailApp.sendEmail(st['Admin Email'], 'HOD Meeting automation – ERROR',
          'The daily HOD meeting absence check failed. No absence emails were sent today.\n\nError:\n' + e.message);
      }
    } catch (ignore) {}
  }
}

// ============================================================
// CORE LOGIC
// ============================================================
function runCheck_(when) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'Another check is already running. Try again in a minute.';
  try {
    var tz = Session.getScriptTimeZone();
    var st = getSettings_();
    var dateKey = Utilities.formatDate(when, tz, 'yyyy-MM-dd');
    var niceDate = Utilities.formatDate(when, tz, 'dd MMM yyyy (EEEE)');
    var dayShort = Utilities.formatDate(when, tz, 'EEE'); // Mon, Tue, ...
    var testMode = isYes_(st['Test Mode']);
    var admin = String(st['Admin Email'] || '').trim();
    if (!admin) throw new Error('Please fill "Admin Email" in the Settings tab.');

    // --- Working day? ---
    var workDays = String(st['Working Days'] || 'Mon,Tue,Wed,Thu,Fri,Sat')
      .split(',').map(function (d) { return d.trim().slice(0, 3).toLowerCase(); });
    if (workDays.indexOf(dayShort.toLowerCase()) === -1) {
      return logRun_(dateKey, 'Skipped – ' + dayShort + ' is not a working day.');
    }

    // --- Holiday? ---
    var holidays = readDateList_(TAB.HOLIDAYS);
    if (holidays[dateKey]) {
      return logRun_(dateKey, 'Skipped – holiday: ' + (holidays[dateKey].join(', ') || 'listed in Holidays tab'));
    }

    // --- Find today's meeting ---
    var code = extractMeetingCode_(st['Meeting Link or Code']);
    var dayStart = startOfDay_(when, tz);
    var dayEnd = new Date(dayStart.getTime() + 24 * 3600 * 1000 - 1000);
    var records = listConferenceRecords_(code, dayStart, dayEnd);

    if (records.length === 0) {
      var msg = 'No HOD meeting found today on Google Meet (code ' + code + '). NO absence emails were sent.';
      MailApp.sendEmail(admin, 'HOD Meeting – no meeting found for ' + niceDate,
        msg + '\n\nIf the meeting did happen, check that the link in the Settings tab is correct and that ' +
        'the meeting was created by the account that runs this automation (' + Session.getEffectiveUser().getEmail() + ').',
        { name: st['Sender Name'] || 'HR Department' });
      return logRun_(dateKey, msg);
    }

    // --- Who joined? ---
    var presentEmails = {};
    var presentNames = {};
    var joinTime = {}; // key -> earliest join
    records.forEach(function (rec) {
      listParticipants_(rec.name).forEach(function (p) {
        var name = '', email = '';
        if (p.signedinUser) {
          name = p.signedinUser.displayName || '';
          email = lookupEmail_(p.signedinUser.user);
        } else if (p.anonymousUser) {
          name = p.anonymousUser.displayName || '';
        }
        var t = p.earliestStartTime ? new Date(p.earliestStartTime) : null;
        if (email) { presentEmails[email.toLowerCase()] = true; keepEarliest_(joinTime, 'e:' + email.toLowerCase(), t); }
        if (name) { presentNames[normName_(name)] = true; keepEarliest_(joinTime, 'n:' + normName_(name), t); }
      });
    });

    // --- Compare with HOD list ---
    var hods = readHods_();
    if (hods.length === 0) throw new Error('No active HODs in the "HOD List" tab (Active must be YES).');
    var leave = readLeaveForDate_(dateKey);
    var alreadySent = readAlreadySent_(dateKey);

    var present = [], absentSent = [], onLeave = [], skipped = [];
    hods.forEach(function (hod) {
      var e = hod.email.toLowerCase();
      var isPresent = presentEmails[e] ||
        (hod.meetName && presentNames[normName_(hod.meetName)]) ||
        presentNames[normName_(hod.name)];
      if (isPresent) {
        var jt = joinTime['e:' + e] || joinTime['n:' + normName_(hod.meetName || '')] || joinTime['n:' + normName_(hod.name)];
        present.push(hod.name + (jt ? ' (joined ' + Utilities.formatDate(jt, tz, 'hh:mm a') + ')' : ''));
        return;
      }
      if (leave[e]) {
        onLeave.push(hod.name);
        appendLog_(dateKey, hod, 'On approved leave', leave[e]);
        return;
      }
      if (alreadySent[e]) {
        skipped.push(hod.name);
        return;
      }
      sendAbsenceEmail_(st, hod, niceDate, testMode);
      absentSent.push(hod.name);
      appendLog_(dateKey, hod, testMode ? 'TEST – sent to Admin' : 'Absent – email sent', '');
    });

    // --- Summary to Admin ---
    var summary =
      'HOD Meeting attendance – ' + niceDate + (testMode ? '   [TEST MODE]' : '') + '\n\n' +
      'Present (' + present.length + '):\n' + listOrNone_(present) + '\n\n' +
      'Absent – notice sent (' + absentSent.length + '):\n' + listOrNone_(absentSent) + '\n\n' +
      'Absent – on approved leave (' + onLeave.length + '):\n' + listOrNone_(onLeave) + '\n\n' +
      (skipped.length ? 'Already emailed earlier today (not sent again):\n' + listOrNone_(skipped) + '\n\n' : '') +
      'Full details: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl();
    MailApp.sendEmail(admin, 'HOD Meeting attendance summary – ' + niceDate, summary,
      { name: st['Sender Name'] || 'HR Department' });

    return logRun_(dateKey,
      'Present ' + present.length + ', absent emailed ' + absentSent.length +
      ', on leave ' + onLeave.length + (testMode ? ' (TEST MODE – sent to Admin only)' : ''));
  } finally {
    lock.releaseLock();
  }
}

function sendAbsenceEmail_(st, hod, niceDate, testMode) {
  var subject = String(st['Email Subject'] || DEFAULT_SUBJECT);
  var body = String(st['Email Body'] || DEFAULT_BODY)
    .replace(/\[Name\]/g, hod.name)
    .replace(/\[Date\]/g, niceDate);

  var to = hod.email;
  var opts = { name: String(st['Sender Name'] || 'HR Department') };
  if (st['Reply-To Email']) opts.replyTo = String(st['Reply-To Email']).trim();

  if (testMode) {
    to = String(st['Admin Email']).trim();
    subject = '[TEST] ' + subject;
    body = '--- TEST MODE: in live mode this would go to ' + hod.email + ' ---\n\n' + body;
  } else if (st['CC Emails']) {
    opts.cc = String(st['CC Emails']).trim();
  }
  opts.htmlBody = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5">' +
    escapeHtml_(body).replace(/\n/g, '<br>') + '</div>';
  MailApp.sendEmail(to, subject, body, opts);
}

// ============================================================
// 4. DAILY TRIGGER ON / OFF
// ============================================================
function installDailyTrigger() {
  var ui = SpreadsheetApp.getUi();
  var st = getSettings_();
  var t = String(st['Run Check At'] || '11:45').trim();
  var m = t.match(/^(\d{1,2}):(\d{2})$/);
  if (!m) { ui.alert('"Run Check At" in Settings must look like 11:45'); return; }
  var hour = parseInt(m[1], 10), minute = parseInt(m[2], 10);

  removeTriggers_();
  ScriptApp.newTrigger('dailyCheck')
    .timeBased()
    .atHour(hour)
    .nearMinute(minute)
    .everyDays(1)
    .inTimezone(Session.getScriptTimeZone())
    .create();
  ui.alert('Daily check is ON.\n\nIt will run every day at about ' + t +
    ' (India time). Days not listed in "Working Days" and dates in the Holidays tab are skipped automatically.\n\n' +
    'Test Mode is currently: ' + (isYes_(st['Test Mode']) ? 'YES (emails go to Admin only)' : 'NO (live)'));
}

function removeDailyTrigger() {
  var n = removeTriggers_();
  SpreadsheetApp.getUi().alert(n ? 'Daily check is OFF.' : 'Daily check was already off.');
}

function removeTriggers_() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === 'dailyCheck') { ScriptApp.deleteTrigger(tr); n++; }
  });
  return n;
}

// ============================================================
// GOOGLE MEET + PEOPLE API HELPERS
// ============================================================
function apiGet_(url) {
  var res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var text = res.getContentText();
  if (code !== 200) {
    var hint = '';
    if (code === 403 && (text.indexOf('SERVICE_DISABLED') !== -1 || text.indexOf('has not been used') !== -1)) {
      hint = '\n\nFix: the Google Meet API (or People API) is not enabled in your Google Cloud project. See Part B of the setup guide.';
    } else if (code === 403) {
      hint = '\n\nFix: permission problem. Make sure this script is linked to your Google Cloud project (Part C of the guide) and that you approved all permissions.';
    }
    throw new Error('Google API error ' + code + ':\n' + text.slice(0, 600) + hint);
  }
  return JSON.parse(text || '{}');
}

function listConferenceRecords_(code, from, to) {
  var filter = 'space.meeting_code = "' + code + '" AND start_time >= "' + toIsoUtc_(from) +
    '" AND start_time <= "' + toIsoUtc_(to) + '"';
  var out = [], token = '';
  do {
    var url = 'https://meet.googleapis.com/v2/conferenceRecords?pageSize=100&filter=' + encodeURIComponent(filter) +
      (token ? '&pageToken=' + encodeURIComponent(token) : '');
    var data = apiGet_(url);
    (data.conferenceRecords || []).forEach(function (r) { out.push(r); });
    token = data.nextPageToken || '';
  } while (token);
  out.sort(function (a, b) { return new Date(b.startTime) - new Date(a.startTime); });
  return out;
}

function listParticipants_(recordName) {
  var out = [], token = '';
  do {
    var url = 'https://meet.googleapis.com/v2/' + recordName + '/participants?pageSize=250' +
      (token ? '&pageToken=' + encodeURIComponent(token) : '');
    var data = apiGet_(url);
    (data.participants || []).forEach(function (p) { out.push(p); });
    token = data.nextPageToken || '';
  } while (token);
  return out;
}

/** "users/1234567890" -> email address (or '' if it can't be found). */
function lookupEmail_(userResource) {
  if (!userResource) return '';
  var id = String(userResource).split('/').pop();
  var cache = CacheService.getScriptCache();
  var cached = cache.get('em_' + id);
  if (cached !== null) return cached;
  var email = '';
  try {
    var res = UrlFetchApp.fetch('https://people.googleapis.com/v1/people/' + encodeURIComponent(id) +
      '?personFields=emailAddresses', {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) {
      var p = JSON.parse(res.getContentText());
      if (p.emailAddresses && p.emailAddresses.length) email = p.emailAddresses[0].value || '';
    }
  } catch (e) { /* fall back to name matching */ }
  cache.put('em_' + id, email, 21600);
  return email;
}

// ============================================================
// SHEET HELPERS
// ============================================================
function getSettings_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.SETTINGS);
  if (!sh) throw new Error('Settings tab not found. Run menu HOD Meeting > 1. Set up sheets.');
  var vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getDisplayValues();
  var out = {};
  vals.forEach(function (r) { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function readHods_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.HODS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .filter(function (r) { return r[1] && isYes_(r[3]); })
    .map(function (r) {
      return { name: String(r[0]).trim() || String(r[1]).trim(), email: String(r[1]).trim(), meetName: String(r[2]).trim() };
    });
}

function readDateList_(tabName) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var k = toDateKey_(r[0]);
    if (k) { (out[k] = out[k] || []).push(String(r[1] || '').trim()); }
  });
  return out;
}

function readLeaveForDate_(dateKey) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.LEAVE);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    if (toDateKey_(r[0]) === dateKey && r[1]) out[String(r[1]).trim().toLowerCase()] = String(r[2] || 'Approved leave');
  });
  return out;
}

function readAlreadySent_(dateKey) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.LOG);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
    if (toDateKey_(r[0]) === dateKey && String(r[3]).indexOf('Absent – email sent') === 0) {
      out[String(r[2]).trim().toLowerCase()] = true;
    }
  });
  return out;
}

function appendLog_(dateKey, hod, status, note) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.LOG);
  var p = dateKey.split('-');
  sh.appendRow([new Date(+p[0], +p[1] - 1, +p[2]), hod.name, hod.email, status, new Date(), note || '']);
  sh.getRange(sh.getLastRow(), 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(sh.getLastRow(), 5).setNumberFormat('dd/mm/yyyy hh:mm am/pm');
}

function logRun_(dateKey, text) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.RUNS);
  if (sh) {
    sh.appendRow([new Date(), dateKey, text]);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('dd/mm/yyyy hh:mm am/pm');
  }
  return text;
}

function getOrCreateTab_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleHeader_(sh, cols) {
  sh.getRange(1, 1, 1, cols).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}

// ============================================================
// SMALL UTILITIES
// ============================================================
function extractMeetingCode_(v) {
  var s = String(v || '').trim().toLowerCase();
  if (!s) throw new Error('Please paste the meeting link in Settings > "Meeting Link or Code".');
  var m = s.match(/([a-z]{3}-[a-z]{4}-[a-z]{3})/);
  if (!m) throw new Error('Could not read a meeting code from "' + v + '". It should look like abc-defg-hij.');
  return m[1];
}

function startOfDay_(d, tz) {
  var key = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  // Build midnight in the script time zone (India has no daylight saving, offset is fixed).
  var offset = Utilities.formatDate(d, tz, 'XXX'); // e.g. +05:30
  return new Date(key + 'T00:00:00' + offset);
}

function toIsoUtc_(d) {
  return Utilities.formatDate(d, 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");
}

function toDateKey_(v) {
  if (!v) return '';
  var tz = Session.getScriptTimeZone();
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/); // DD/MM/YYYY
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  return '';
}

function normName_(s) {
  return String(s || '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
}

function keepEarliest_(map, key, t) {
  if (!t) return;
  if (!map[key] || t < map[key]) map[key] = t;
}

function isYes_(v) {
  return /^(yes|y|true|1)$/i.test(String(v || '').trim());
}

function listOrNone_(arr) {
  return arr.length ? arr.map(function (x) { return '  • ' + x; }).join('\n') : '  (none)';
}

function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
