// Dashboard: "Preview today" (dryRun = no emails, nothing written) and "Run now".
import { runCheck } from '../lib/check.js';
import { json, requireAdmin, readBody } from '../lib/http.js';

export default async function handler(req, res) {
  if (req.method !== 'POST') return json(res, 405, { error: 'Use POST' });
  if (!requireAdmin(req, res)) return;
  const body = await readBody(req);
  try {
    const result = await runCheck({ dryRun: body.dryRun !== false });
    return json(res, 200, result);
  } catch (e) {
    console.error(e);
    return json(res, 500, { error: e.message });
  }
}
