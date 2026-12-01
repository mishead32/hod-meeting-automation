// Dashboard: shows what is configured and the latest runs.
import { getMyEmail, readRange } from '../lib/google.js';
import { getSettings, TAB, istInfo, toDateKey } from '../lib/check.js';
import { json, requireAdmin } from '../lib/http.js';

export default async function handler(req, res) {
  if (!requireAdmin(req, res)) return;
  const out = {
    env: {
      GOOGLE_CLIENT_ID: !!process.env.GOOGLE_CLIENT_ID,
      GOOGLE_CLIENT_SECRET: !!process.env.GOOGLE_CLIENT_SECRET,
      GOOGLE_REFRESH_TOKEN: !!process.env.GOOGLE_REFRESH_TOKEN,
      SHEET_ID: !!process.env.SHEET_ID,
      CRON_SECRET: !!process.env.CRON_SECRET
    },
    sheetUrl: process.env.SHEET_ID ? `https://docs.google.com/spreadsheets/d/${process.env.SHEET_ID}` : null
  };
  if (!out.env.GOOGLE_REFRESH_TOKEN) return json(res, 200, out);
  try {
    out.connectedAs = await getMyEmail();
    if (out.env.SHEET_ID) {
      const st = await getSettings();
      out.testMode = st['Test Mode'];
      out.meeting = st['Meeting Link or Code'];
      const runs = await readRange(`${TAB.RUNS}!A2:C`);
      out.runs = runs.slice(-15).reverse();
      const today = istInfo().key;
      const log = await readRange(`${TAB.LOG}!A2:F`);
      out.todayLog = log.filter(r => toDateKey(r[0]) === today);
    }
  } catch (e) {
    out.error = e.message;
  }
  return json(res, 200, out);
}
