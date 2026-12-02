// Core logic: who missed today's HOD meeting, and email them.
import {
  listConferenceRecords, listParticipants, readRange, appendRows, sendEmail, getMyEmail, searchPeople, batchWrite
} from './google.js';

export const TAB = {
  SETTINGS: 'Settings',
  HODS: 'HOD List',
  LEAVE: 'Approved Leave',
  HOLIDAYS: 'Holidays',
  LOG: 'Absence Log',
  RUNS: 'Run Log'
};

export const DEFAULT_SUBJECT = 'Notice: Absence from Mandatory HOD Meeting';
export const DEFAULT_BODY =
  'Dear [Name],\n\n' +
  "You were absent from today's mandatory HOD meeting - [Date]. Because attendance is compulsory for all " +
  'employees to review performance, productivity, and work-related challenges, a 10-point deduction has been ' +
  'applied to your performance score per management policy.\n\n' +
  'Please ensure you attend all scheduled meetings moving forward. If you had an approved absence, kindly share ' +
  'the details for our records.\n\n' +
  'Regards,\n' +
  'HR department';

// ---------------- India-time date helpers (IST = UTC+5:30, no daylight saving) ----------------
const IST_MS = 330 * 60 * 1000;
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const pad = n => String(n).padStart(2, '0');

export function istInfo(date = new Date()) {
  const d = new Date(date.getTime() + IST_MS);
  const y = d.getUTCFullYear(), m = d.getUTCMonth(), day = d.getUTCDate(), wd = d.getUTCDay();
  return {
    key: `${y}-${pad(m + 1)}-${pad(day)}`,
    sheetDate: `${pad(day)}/${pad(m + 1)}/${y}`,
    nice: `${pad(day)} ${MONTHS[m]} ${y} (${DAYS[wd]})`,
    dayShort: DAYS[wd].slice(0, 3).toLowerCase(),
    stamp: `${pad(day)}/${pad(m + 1)}/${y} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`
  };
}

export function istTime(iso) {
  if (!iso) return '';
  const d = new Date(new Date(iso).getTime() + IST_MS);
  let h = d.getUTCHours();
  const ap = h >= 12 ? 'PM' : 'AM';
  h = h % 12 || 12;
  return `${pad(h)}:${pad(d.getUTCMinutes())} ${ap}`;
}

/** Accepts 01/12/2026, 1-12-2026, 2026-12-01 → "2026-12-01" */
export function toDateKey(v) {
  const s = String(v || '').trim();
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  return '';
}

export function extractMeetingCode(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!s) throw new Error('Fill "Meeting Link or Code" in the Settings tab of the Google Sheet.');
  const m = s.match(/([a-z]{3}-[a-z]{4}-[a-z]{3})/);
  if (!m) throw new Error(`Could not read a meeting code from "${v}". It should look like abc-defg-hij.`);
  return m[1];
}

export const normName = s => String(s || '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
export const isYes = v => /^(yes|y|true|1)$/i.test(String(v || '').trim());

// People / bots who must never be emailed, imported or flagged (editable in Settings → "Never Email").
export const DEFAULT_NEVER_EMAIL = "Gurmeet Singh, Boney's AI Notebook";
// Meeting note-taker bots are ignored automatically.
const BOT_WORDS = /\b(notetaker|note taker|notebook|read ai|otter|fireflies|fathom|tl ?dv|meetgeek|bot)\b/i;

export function makeExcluder(settingValue) {
  const list = String(settingValue ?? DEFAULT_NEVER_EMAIL).split(',').map(normName).filter(Boolean);
  return name => {
    const n = normName(name);
    if (!n) return false;
    return list.some(e => n === e || n.startsWith(e + ' ')) || BOT_WORDS.test(String(name)) || BOT_WORDS.test(n);
  };
}

// ---------------- Sheet readers ----------------
export async function getSettings() {
  const rows = await readRange(`${TAB.SETTINGS}!A2:B40`);
  const out = {};
  rows.forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1] ?? ''; });
  return out;
}

async function readHods(isExcluded = () => false) {
  const rows = await readRange(`${TAB.HODS}!A2:D`);
  return rows
    .filter(r => r[1] && isYes(r[3]) && !isExcluded(r[0]) && !isExcluded(r[2]))
    .map(r => ({ name: String(r[0] || r[1]).trim(), email: String(r[1]).trim(), meetName: String(r[2] || '').trim() }));
}

/**
 * Pure matching step (exported so it can be tested without Google).
 * participants: Meet API participant objects. Returns present / absent lists etc.
 */
export function matchAttendance(hods, participants, leaveMap, alreadySent, isExcluded = () => false) {
  const present = new Map();     // normName -> earliest join ISO
  const seenNames = new Map();   // normName -> display name
  for (const p of participants) {
    const name = p.signedinUser?.displayName || p.anonymousUser?.displayName || '';
    if (!name || isExcluded(name)) continue;
    const k = normName(name);
    seenNames.set(k, name);
    const t = p.earliestStartTime || '';
    if (!present.has(k) || (t && t < present.get(k))) present.set(k, t);
  }
  const result = { present: [], absentToEmail: [], onLeave: [], alreadyEmailed: [], notOnList: [] };
  const matchedKeys = new Set();
  for (const hod of hods) {
    const keys = [normName(hod.meetName), normName(hod.name)].filter(Boolean);
    const hit = keys.find(k => present.has(k));
    if (hit) {
      matchedKeys.add(hit);
      result.present.push({ ...hod, joined: istTime(present.get(hit)) });
    } else if (leaveMap[hod.email.toLowerCase()] !== undefined) {
      result.onLeave.push({ ...hod, reason: leaveMap[hod.email.toLowerCase()] });
    } else if (alreadySent.has(hod.email.toLowerCase())) {
      result.alreadyEmailed.push(hod);
    } else {
      result.absentToEmail.push(hod);
    }
  }
  for (const [k, name] of seenNames) if (!matchedKeys.has(k)) result.notOnList.push(name);
  return result;
}

// ---------------- Main check ----------------
export async function runCheck({ dryRun = false, when = new Date() } = {}) {
  const day = istInfo(when);
  const st = await getSettings();
  const testMode = isYes(st['Test Mode']);
  const admin = String(st['Admin Email'] || '').trim() || await getMyEmail();
  const fromName = String(st['Sender Name'] || 'HR Department');
  const log = async text => {
    if (!dryRun) await appendRows(`${TAB.RUNS}!A:C`, [[day.stamp, day.sheetDate, text]]);
    return text;
  };

  // Working day?
  const workDays = String(st['Working Days'] || 'Mon,Tue,Wed,Thu,Fri,Sat')
    .split(',').map(d => d.trim().slice(0, 3).toLowerCase());
  if (!workDays.includes(day.dayShort)) {
    return { date: day.nice, status: 'skipped', message: await log(`Skipped – ${day.nice} is not a working day.`) };
  }

  // Holiday?
  const holidays = await readRange(`${TAB.HOLIDAYS}!A2:B`);
  const hol = holidays.find(r => toDateKey(r[0]) === day.key);
  if (hol) {
    return { date: day.nice, status: 'skipped', message: await log(`Skipped – holiday: ${hol[1] || 'listed in Holidays tab'}`) };
  }

  // Today's meeting
  const code = extractMeetingCode(st['Meeting Link or Code']);
  const from = new Date(`${day.key}T00:00:00+05:30`);
  const to = new Date(from.getTime() + 24 * 3600 * 1000 - 1000);
  const records = await listConferenceRecords(code, from, to);
  if (!records.length) {
    const msg = `No HOD meeting found today on Google Meet (code ${code}). NO absence emails were sent.`;
    if (!dryRun) {
      await sendEmail({
        to: admin, fromName, subject: `HOD Meeting – no meeting found for ${day.nice}`,
        text: msg + '\n\nIf the meeting did happen, check the meeting link in the Settings tab and make sure the meeting ' +
          'was created by the Google account connected to this tool.'
      });
    }
    return { date: day.nice, status: 'no-meeting', message: await log(msg) };
  }

  const participants = [];
  for (const r of records) participants.push(...await listParticipants(r.name));

  const isExcluded = makeExcluder(st['Never Email']);
  const hods = await readHods(isExcluded);
  if (!hods.length) throw new Error('No active HODs with an email in the "HOD List" tab (Email filled and Active = YES).');

  const leaveRows = await readRange(`${TAB.LEAVE}!A2:C`);
  const leaveMap = {};
  leaveRows.forEach(r => { if (toDateKey(r[0]) === day.key && r[1]) leaveMap[String(r[1]).trim().toLowerCase()] = r[2] || 'Approved leave'; });

  const logRows = await readRange(`${TAB.LOG}!A2:D`);
  const alreadySent = new Set(logRows
    .filter(r => toDateKey(r[0]) === day.key && String(r[3] || '').startsWith('Absent – email sent'))
    .map(r => String(r[2]).trim().toLowerCase()));

  const res = matchAttendance(hods, participants, leaveMap, alreadySent, isExcluded);

  if (!dryRun) {
    const subjectBase = String(st['Email Subject'] || DEFAULT_SUBJECT);
    const bodyBase = String(st['Email Body'] || DEFAULT_BODY);
    const newLog = [];
    for (const hod of res.absentToEmail) {
      let to = hod.email, subject = subjectBase;
      let text = bodyBase.replace(/\[Name\]/g, hod.name).replace(/\[Date\]/g, day.nice);
      let cc = String(st['CC Emails'] || '').trim() || undefined;
      if (testMode) {
        to = admin; cc = undefined;
        subject = '[TEST] ' + subject;
        text = `--- TEST MODE: in live mode this would go to ${hod.email} ---\n\n` + text;
      }
      await sendEmail({ to, cc, replyTo: String(st['Reply-To Email'] || '').trim() || undefined, fromName, subject, text });
      newLog.push([day.sheetDate, hod.name, hod.email, testMode ? 'TEST – sent to Admin' : 'Absent – email sent', day.stamp, '']);
    }
    for (const hod of res.onLeave) {
      newLog.push([day.sheetDate, hod.name, hod.email, 'On approved leave', day.stamp, hod.reason]);
    }
    await appendRows(`${TAB.LOG}!A:F`, newLog);

    const list = a => a.length ? a.map(x => '  • ' + x).join('\n') : '  (none)';
    const summary =
      `HOD Meeting attendance – ${day.nice}${testMode ? '   [TEST MODE]' : ''}\n\n` +
      `Present (${res.present.length}):\n${list(res.present.map(h => `${h.name}${h.joined ? ` (joined ${h.joined})` : ''}`))}\n\n` +
      `Absent – notice sent (${res.absentToEmail.length}):\n${list(res.absentToEmail.map(h => h.name))}\n\n` +
      `Absent – on approved leave (${res.onLeave.length}):\n${list(res.onLeave.map(h => h.name))}\n\n` +
      (res.alreadyEmailed.length ? `Already emailed earlier today (not sent again):\n${list(res.alreadyEmailed.map(h => h.name))}\n\n` : '') +
      (res.notOnList.length ? `Joined the meeting but NOT matched to the HOD List (check "Name shown in Google Meet"):\n${list(res.notOnList)}\n\n` : '') +
      `Sheet: https://docs.google.com/spreadsheets/d/${process.env.SHEET_ID}`;
    await sendEmail({ to: admin, fromName, subject: `HOD Meeting attendance summary – ${day.nice}`, text: summary });
  }

  const message = `Present ${res.present.length}, absent ${dryRun ? 'to email' : 'emailed'} ${res.absentToEmail.length}, ` +
    `on leave ${res.onLeave.length}${res.notOnList.length ? `, unmatched joiners ${res.notOnList.length}` : ''}` +
    `${testMode && !dryRun ? ' (TEST MODE – sent to Admin only)' : ''}`;
  await log(message);

  return {
    date: day.nice,
    status: dryRun ? 'preview' : 'done',
    testMode,
    message,
    present: res.present.map(h => ({ name: h.name, joined: h.joined })),
    absent: res.absentToEmail.map(h => ({ name: h.name, email: h.email })),
    onLeave: res.onLeave.map(h => ({ name: h.name, reason: h.reason })),
    alreadyEmailed: res.alreadyEmailed.map(h => h.name),
    notOnList: res.notOnList
  };
}

// ---------------- Find an email address for a name (Google Contacts) ----------------
/** Pure helper: picks the email(s) whose contact name matches the Meet name. */
export function pickEmails(meetName, people, myEmail = '') {
  const n = normName(meetName);
  if (!n) return [];
  const words = n.split(' ');
  const emails = new Set();
  for (const p of people) {
    const c = normName(p.name);
    const email = String(p.email || '').toLowerCase();
    if (!email || email === String(myEmail).toLowerCase()) continue;
    const nameMatch = c && (c === n || c.startsWith(n + ' ') || n.startsWith(c + ' '));
    // Single-word Meet names (e.g. "Kiran") must match exactly, to avoid picking the wrong Kiran
    if (nameMatch && (words.length > 1 || c === n)) emails.add(email);
  }
  return [...emails];
}

export async function findEmail(meetName, myEmail) {
  const people = await searchPeople(meetName);
  const emails = pickEmails(meetName, people, myEmail);
  if (emails.length === 1) return { email: emails[0], note: 'Email found in Google Contacts' };
  if (emails.length > 1) return { email: '', note: 'Several emails found – type the right one: ' + emails.join(' / ') };
  return { email: '', note: 'No email found – please type it' };
}

// ---------------- Import names (and emails) from a meeting into HOD List ----------------
/**
 * Finds today's meeting (or the latest in the last 7 days), adds new joiners to the HOD List
 * with their email from Google Contacts, and also fills emails for existing rows that are blank.
 */
export async function importFromMeeting(when = new Date()) {
  const st = await getSettings();
  const isExcluded = makeExcluder(st['Never Email']);
  const myEmail = await getMyEmail();
  const code = extractMeetingCode(st['Meeting Link or Code']);
  const to = new Date(when.getTime() + 60 * 1000);
  const from = new Date(to.getTime() - 7 * 24 * 3600 * 1000);
  const records = await listConferenceRecords(code, from, to);
  if (!records.length) throw new Error(`No meeting found for code ${code} in the last 7 days.`);
  const latest = records[0];
  const latestKey = istInfo(new Date(latest.startTime)).key;
  const meetingDay = istInfo(new Date(latest.startTime)).nice;
  const participants = [];
  for (const r of records.filter(r => istInfo(new Date(r.startTime)).key === latestKey)) {
    participants.push(...await listParticipants(r.name));
  }

  const existing = await readRange(`${TAB.HODS}!A2:E`);
  const known = new Set();
  existing.forEach(r => { [r[0], r[2]].forEach(n => { if (n) known.add(normName(n)); }); });

  let contactsError = '';
  const lookup = async name => {
    if (contactsError) return { email: '', note: 'No email found – please type it' };
    try { return await findEmail(name, myEmail); }
    catch (e) { if (e.code === 'NO_SCOPE') { contactsError = e.message; return { email: '', note: e.message }; } throw e; }
  };

  // 1) New people from the meeting
  const added = [], skipped = [], seen = new Set();
  const newRows = [];
  for (const p of participants) {
    const name = (p.signedinUser?.displayName || p.anonymousUser?.displayName || '').trim();
    const k = normName(name);
    if (!k || seen.has(k)) continue;
    seen.add(k);
    if (isExcluded(name)) { skipped.push(name); continue; }
    if (known.has(k)) continue;
    const f = await lookup(name);
    added.push({ name, email: f.email });
    newRows.push([name, f.email, name, 'YES', f.note]);
  }
  await appendRows(`${TAB.HODS}!A:E`, newRows);

  // 2) Existing rows that still have no email
  const updates = [], filled = [];
  for (let i = 0; i < existing.length; i++) {
    const r = existing[i];
    const name = r[2] || r[0];
    if (!name || (r[1] && String(r[1]).trim()) || isExcluded(r[0]) || isExcluded(r[2])) continue;
    let f = await lookup(name);
    if (!f.email && r[0] && r[0] !== name) f = await lookup(r[0]);
    const row = i + 2;
    if (f.email) { updates.push({ range: `${TAB.HODS}!B${row}`, values: [[f.email]] }); filled.push({ name, email: f.email }); }
    if (f.email || !String(r[4] || '').trim()) updates.push({ range: `${TAB.HODS}!E${row}`, values: [[f.note]] }); // keep existing notes
  }
  await batchWrite(updates);

  return {
    meetingDay,
    added,
    filled,
    skippedExcluded: skipped,
    alreadyInList: seen.size - added.length - skipped.length,
    missingEmail: [...added.filter(a => !a.email).map(a => a.name)],
    contactsError
  };
}
