// Core logic: who missed today's HOD meeting, and email them.
import {
  listConferenceRecords, listParticipants, readRange, appendRows, sendEmail, getMyEmail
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

// ---------------- Sheet readers ----------------
export async function getSettings() {
  const rows = await readRange(`${TAB.SETTINGS}!A2:B40`);
  const out = {};
  rows.forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1] ?? ''; });
  return out;
}

async function readHods() {
  const rows = await readRange(`${TAB.HODS}!A2:D`);
  return rows
    .filter(r => r[1] && isYes(r[3]))
    .map(r => ({ name: String(r[0] || r[1]).trim(), email: String(r[1]).trim(), meetName: String(r[2] || '').trim() }));
}

/**
 * Pure matching step (exported so it can be tested without Google).
 * participants: Meet API participant objects. Returns present / absent lists etc.
 */
export function matchAttendance(hods, participants, leaveMap, alreadySent) {
  const present = new Map();     // normName -> earliest join ISO
  const seenNames = new Map();   // normName -> display name
  for (const p of participants) {
    const name = p.signedinUser?.displayName || p.anonymousUser?.displayName || '';
    if (!name) continue;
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

  const hods = await readHods();
  if (!hods.length) throw new Error('No active HODs in the "HOD List" tab (Active must be YES).');

  const leaveRows = await readRange(`${TAB.LEAVE}!A2:C`);
  const leaveMap = {};
  leaveRows.forEach(r => { if (toDateKey(r[0]) === day.key && r[1]) leaveMap[String(r[1]).trim().toLowerCase()] = r[2] || 'Approved leave'; });

  const logRows = await readRange(`${TAB.LOG}!A2:D`);
  const alreadySent = new Set(logRows
    .filter(r => toDateKey(r[0]) === day.key && String(r[3] || '').startsWith('Absent – email sent'))
    .map(r => String(r[2]).trim().toLowerCase()));

  const res = matchAttendance(hods, participants, leaveMap, alreadySent);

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
