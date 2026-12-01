// Called automatically by Vercel Cron (see vercel.json). Vercel sends "Authorization: Bearer <CRON_SECRET>".
import { runCheck, getSettings } from '../lib/check.js';
import { sendEmail, getMyEmail } from '../lib/google.js';
import { json, isCron } from '../lib/http.js';

export default async function handler(req, res) {
  if (!isCron(req)) return json(res, 401, { error: 'Not allowed' });
  try {
    const result = await runCheck({ dryRun: false });
    return json(res, 200, result);
  } catch (e) {
    console.error(e);
    try {
      let admin = '';
      try { admin = (await getSettings())['Admin Email']; } catch {}
      admin = admin || await getMyEmail();
      await sendEmail({
        to: admin, fromName: 'HOD Meeting Automation',
        subject: 'HOD Meeting automation – ERROR',
        text: 'The daily HOD meeting absence check failed. No absence emails were sent today.\n\nError:\n' + e.message
      });
    } catch (e2) { console.error('Could not send error email', e2); }
    return json(res, 500, { error: e.message });
  }
}
