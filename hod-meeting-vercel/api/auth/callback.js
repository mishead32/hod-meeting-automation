// Step 2: Google sends you back here. Shows the refresh token to paste into Vercel as GOOGLE_REFRESH_TOKEN.
import { exchangeCode } from '../../lib/google.js';
import { baseUrl, sign } from '../../lib/http.js';

const page = (title, body) => `<!doctype html><html><head><meta charset="utf-8"><title>${title}</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>body{font-family:Segoe UI,Arial,sans-serif;max-width:760px;margin:40px auto;padding:0 20px;line-height:1.6;color:#222}
h1{color:#1f4e79}textarea{width:100%;height:90px;font-family:Consolas,monospace;font-size:13px;padding:8px}
button{background:#1f4e79;color:#fff;border:0;padding:10px 18px;border-radius:6px;font-size:15px;cursor:pointer}
.warn{background:#fdeeee;border-left:5px solid #c00000;padding:10px 14px;margin:14px 0}
li{margin-bottom:6px}</style></head><body>${body}</body></html>`;

const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

export default async function handler(req, res) {
  res.setHeader('Content-Type', 'text/html; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  const url = new URL(req.url, 'http://x');
  const code = url.searchParams.get('code');
  const state = url.searchParams.get('state') || '';
  const err = url.searchParams.get('error');
  const [nonce, sig] = state.split('.');
  if (err) return res.end(page('Not connected', `<h1>Not connected</h1><p>Google said: <b>${esc(err)}</b>. Go back to the dashboard and try again.</p>`));
  if (!code || !nonce || sig !== sign(nonce)) {
    res.statusCode = 400;
    return res.end(page('Invalid link', '<h1>Invalid or expired link</h1><p>Start again from the dashboard.</p>'));
  }
  try {
    const tokens = await exchangeCode(code, `${baseUrl(req)}/api/auth/callback`);
    if (!tokens.refresh_token) {
      return res.end(page('No token', `<h1>Almost – Google did not return a token</h1>
        <p>Open <a href="https://myaccount.google.com/connections" target="_blank">myaccount.google.com/connections</a>,
        remove "HOD Meeting Automation", then click "Connect Google account" on the dashboard again.</p>`));
    }
    res.end(page('Google connected', `<h1>✅ Google account connected</h1>
      <p>Last step: copy this code into Vercel.</p>
      <textarea id="t" readonly>${esc(tokens.refresh_token)}</textarea>
      <p><button onclick="navigator.clipboard.writeText(document.getElementById('t').value);this.textContent='Copied ✓'">Copy code</button></p>
      <ol>
        <li>Open <a href="https://vercel.com/dashboard" target="_blank">vercel.com/dashboard</a> → click your project <b>hod-meeting-automation</b>.</li>
        <li>Click <b>Settings</b> (top) → <b>Environment Variables</b> (left).</li>
        <li>Key: <code>GOOGLE_REFRESH_TOKEN</code> &nbsp; Value: paste the code (<b>Ctrl + V</b>) → click <b>Save</b>.
            (If it already exists, click the ⋯ next to it → <b>Edit</b> → paste → Save.)</li>
        <li>Click <b>Deployments</b> (top) → on the top deployment click <b>⋯</b> → <b>Redeploy</b> → <b>Redeploy</b>.</li>
        <li>Wait about 1 minute, then go back to the dashboard.</li>
      </ol>
      <div class="warn">This code is like a password for the Google account. Don't share it or send it on WhatsApp/email. Close this page after saving it.</div>`));
  } catch (e) {
    res.statusCode = 500;
    res.end(page('Error', `<h1>Something went wrong</h1><p>${esc(e.message)}</p>
      <p>Most common cause: the "Authorised redirect URI" in Google Cloud is not exactly <code>${esc(baseUrl(req))}/api/auth/callback</code></p>`));
  }
}
