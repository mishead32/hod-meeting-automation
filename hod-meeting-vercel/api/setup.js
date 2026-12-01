// Dashboard: "Set up Google Sheet" – creates tabs and default settings.
import { setupSheet } from '../lib/setup.js';
import { json, requireAdmin } from '../lib/http.js';

export default async function handler(req, res) {
  if (req.method !== 'POST') return json(res, 405, { error: 'Use POST' });
  if (!requireAdmin(req, res)) return;
  try {
    return json(res, 200, await setupSheet());
  } catch (e) {
    console.error(e);
    return json(res, 500, { error: e.message });
  }
}
