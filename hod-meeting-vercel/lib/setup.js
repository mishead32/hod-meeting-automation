// Creates the tabs, headings and default settings in the Google Sheet (safe to run again – never overwrites data).
import { getSpreadsheet, batchUpdate, readRange, writeRange, appendRows, getMyEmail } from './google.js';
import { TAB, DEFAULT_SUBJECT, DEFAULT_BODY, DEFAULT_NEVER_EMAIL } from './check.js';

// Settings rows added later than the first version – appended to existing sheets if missing.
const EXTRA_SETTINGS = [
  ['Never Email', DEFAULT_NEVER_EMAIL, 'Comma-separated Meet names that are never emailed, imported or flagged (boss, note-taker bots). Bots like Read AI / Otter are skipped automatically.']
];

export async function ensureSettingRows() {
  const rows = await readRange(`${TAB.SETTINGS}!A2:A40`);
  const have = new Set(rows.map(r => String(r[0] || '').trim()));
  const missing = EXTRA_SETTINGS.filter(r => !have.has(r[0]));
  if (missing.length) await appendRows(`${TAB.SETTINGS}!A:C`, missing);
  return missing.map(r => r[0]);
}

const HEADERS = {
  [TAB.SETTINGS]: ['Setting', 'Value', 'What to enter'],
  [TAB.HODS]: ['Name', 'Email', 'Name shown in Google Meet', 'Active (YES/NO)', 'Note'],
  [TAB.LEAVE]: ['Date (DD/MM/YYYY)', 'Email', 'Reason'],
  [TAB.HOLIDAYS]: ['Date (DD/MM/YYYY)', 'Holiday / reason no meeting'],
  [TAB.LOG]: ['Meeting Date', 'Name', 'Email', 'Status', 'Logged At', 'Note'],
  [TAB.RUNS]: ['Run At', 'Meeting Date', 'Result']
};

export async function setupSheet() {
  const ss = await getSpreadsheet();
  const existing = new Map(ss.sheets.map(s => [s.properties.title, s.properties.sheetId]));
  const requests = [{
    updateSpreadsheetProperties: {
      properties: { locale: 'en_GB', timeZone: 'Asia/Kolkata' },
      fields: 'locale,timeZone'
    }
  }];
  for (const name of Object.keys(HEADERS)) {
    if (!existing.has(name)) requests.push({ addSheet: { properties: { title: name, gridProperties: { frozenRowCount: 1 } } } });
  }
  const res = await batchUpdate(requests);
  (res.replies || []).forEach(r => { if (r.addSheet) existing.set(r.addSheet.properties.title, r.addSheet.properties.sheetId); });

  const created = [];
  for (const [name, header] of Object.entries(HEADERS)) {
    const first = await readRange(`${name}!A1:A2`);
    if (first.length) continue; // already has content – leave it alone
    created.push(name);
    await writeRange(`${name}!A1`, [header]);
    if (name === TAB.SETTINGS) {
      const me = await getMyEmail();
      await writeRange(`${name}!A2`, [
        ['Meeting Link or Code', '', 'Paste the HOD meeting link, e.g. https://meet.google.com/abc-defg-hij (same link every day)'],
        ['Meeting Start Time', "'10:45", 'For reference only. The check time is set in vercel.json'],
        ['Working Days', 'Mon,Tue,Wed,Thu,Fri,Sat', 'Days the meeting happens. Other days are skipped.'],
        ['Admin Email', me, 'Gets the daily summary, alerts, and ALL notices while Test Mode = YES'],
        ['CC Emails', '', 'Optional. Comma-separated emails copied on every absence notice'],
        ['Reply-To Email', '', 'Optional. Replies from HODs go here (e.g. HR mailbox)'],
        ['Sender Name', 'HR Department', 'Name shown as the sender'],
        ['Test Mode', 'YES', 'YES = all notices go to Admin only. Change to NO to go live.'],
        ['Email Subject', DEFAULT_SUBJECT, 'Subject of the absence notice'],
        ['Email Body', DEFAULT_BODY, 'Use [Name] and [Date] – filled in automatically'],
        ...EXTRA_SETTINGS
      ]);
    }
    if (name === TAB.HODS) {
      await writeRange(`${name}!A2`, [['Example Person', 'example@yourcompany.com', 'Example Person', 'NO']]);
    }
  }

  // Simple styling for header rows + column widths
  const style = [];
  for (const [name, header] of Object.entries(HEADERS)) {
    const sheetId = existing.get(name);
    style.push({
      repeatCell: {
        range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: header.length },
        cell: { userEnteredFormat: { backgroundColor: { red: 0.12, green: 0.31, blue: 0.47 }, textFormat: { bold: true, foregroundColor: { red: 1, green: 1, blue: 1 } } } },
        fields: 'userEnteredFormat(backgroundColor,textFormat)'
      }
    });
    style.push({
      updateDimensionProperties: {
        range: { sheetId, dimension: 'COLUMNS', startIndex: 0, endIndex: header.length },
        properties: { pixelSize: name === TAB.SETTINGS ? 300 : 210 },
        fields: 'pixelSize'
      }
    });
    style.push({ updateSheetProperties: { properties: { sheetId, gridProperties: { frozenRowCount: 1 } }, fields: 'gridProperties.frozenRowCount' } });
  }
  await batchUpdate(style);
  await ensureSettingRows();
  return { title: ss.properties.title, created };
}
