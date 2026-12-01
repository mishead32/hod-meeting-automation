// Dashboard: "Import names from meeting" – adds everyone who joined the latest meeting to the HOD List.
import { importFromMeeting } from '../lib/check.js';
import { ensureSettingRows } from '../lib/setup.js';
import { json, requireAdmin } from '../lib/http.js';

export default async function handler(req, res) {
  if (req.method !== 'POST') return json(res, 405, { error: 'Use POST' });
  if (!requireAdmin(req, res)) return;
  try {
    await ensureSettingRows();
    return json(res, 200, await importFromMeeting());
  } catch (e) {
    console.error(e);
    return json(res, 500, { error: e.message });
  }
}
