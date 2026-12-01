// Step 1 of the one-time Google connection: sends you to Google's sign-in page.
import { authUrl } from '../../lib/google.js';
import { json, isAdmin, baseUrl, sign } from '../../lib/http.js';
import crypto from 'node:crypto';

export default function handler(req, res) {
  if (!isAdmin(req)) return json(res, 401, { error: 'Wrong admin password.' });
  try {
    const nonce = crypto.randomBytes(12).toString('hex');
    const state = `${nonce}.${sign(nonce)}`;
    res.statusCode = 302;
    res.setHeader('Location', authUrl(`${baseUrl(req)}/api/auth/callback`, state));
    res.end();
  } catch (e) {
    json(res, 500, { error: e.message });
  }
}
