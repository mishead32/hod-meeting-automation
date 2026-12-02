// Google API helpers (no external packages – uses built-in fetch, Node 18+)

export const SCOPES = [
  'openid',
  'email',
  'https://www.googleapis.com/auth/meetings.space.readonly',
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/gmail.send',
  'https://www.googleapis.com/auth/contacts.readonly',
  'https://www.googleapis.com/auth/contacts.other.readonly'
];

function env(name) {
  const v = process.env[name];
  if (!v) throw new Error(`Missing environment variable ${name} (add it in Vercel → Project → Settings → Environment Variables)`);
  return v;
}

let cachedToken = null;
let cachedUntil = 0;

/** Exchange the stored refresh token for a short-lived access token. */
export async function getAccessToken() {
  if (cachedToken && Date.now() < cachedUntil) return cachedToken;
  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: env('GOOGLE_CLIENT_ID'),
      client_secret: env('GOOGLE_CLIENT_SECRET'),
      refresh_token: env('GOOGLE_REFRESH_TOKEN'),
      grant_type: 'refresh_token'
    })
  });
  const data = await res.json();
  if (!res.ok) {
    const hint = data.error === 'invalid_grant'
      ? ' – the Google connection expired or was removed. Open the dashboard and click "Connect Google account" again, then update GOOGLE_REFRESH_TOKEN in Vercel.'
      : '';
    throw new Error(`Google sign-in failed: ${data.error || res.status} ${data.error_description || ''}${hint}`);
  }
  cachedToken = data.access_token;
  cachedUntil = Date.now() + (data.expires_in - 60) * 1000;
  return cachedToken;
}

async function api(url, options = {}) {
  const token = await getAccessToken();
  const res = await fetch(url, {
    ...options,
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json', ...(options.headers || {}) }
  });
  const text = await res.text();
  if (!res.ok) {
    let hint = '';
    if (res.status === 403 && /SERVICE_DISABLED|has not been used/.test(text)) {
      hint = ' – an API is not enabled in Google Cloud. Enable Google Meet REST API, Google Sheets API and Gmail API (guide Part B2).';
    } else if (res.status === 404 && url.includes('sheets.googleapis.com')) {
      hint = ' – SHEET_ID is wrong, or the connected Google account cannot open that sheet.';
    }
    throw new Error(`Google API error ${res.status}: ${text.slice(0, 500)}${hint}`);
  }
  return text ? JSON.parse(text) : {};
}

// ---------------- OAuth (one-time connect) ----------------
export function authUrl(redirectUri, state) {
  const p = new URLSearchParams({
    client_id: env('GOOGLE_CLIENT_ID'),
    redirect_uri: redirectUri,
    response_type: 'code',
    scope: SCOPES.join(' '),
    access_type: 'offline',
    prompt: 'consent',
    include_granted_scopes: 'true',
    state
  });
  return 'https://accounts.google.com/o/oauth2/v2/auth?' + p.toString();
}

export async function exchangeCode(code, redirectUri) {
  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      code,
      client_id: env('GOOGLE_CLIENT_ID'),
      client_secret: env('GOOGLE_CLIENT_SECRET'),
      redirect_uri: redirectUri,
      grant_type: 'authorization_code'
    })
  });
  const data = await res.json();
  if (!res.ok) throw new Error(`${data.error}: ${data.error_description || ''}`);
  return data;
}

// ---------------- Google Meet ----------------
export async function listConferenceRecords(meetingCode, fromDate, toDate) {
  const filter = `space.meeting_code = "${meetingCode}" AND start_time >= "${fromDate.toISOString()}" AND start_time <= "${toDate.toISOString()}"`;
  const out = [];
  let pageToken = '';
  do {
    const url = 'https://meet.googleapis.com/v2/conferenceRecords?pageSize=100&filter=' + encodeURIComponent(filter) +
      (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');
    const data = await api(url);
    out.push(...(data.conferenceRecords || []));
    pageToken = data.nextPageToken || '';
  } while (pageToken);
  return out.sort((a, b) => new Date(b.startTime) - new Date(a.startTime));
}

export async function listParticipants(recordName) {
  const out = [];
  let pageToken = '';
  do {
    const url = `https://meet.googleapis.com/v2/${recordName}/participants?pageSize=250` +
      (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');
    const data = await api(url);
    out.push(...(data.participants || []));
    pageToken = data.nextPageToken || '';
  } while (pageToken);
  return out;
}

// ---------------- Google Sheets ----------------
const SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets/';

export async function getSpreadsheet() {
  return api(SHEETS + env('SHEET_ID') + '?fields=properties.title,sheets.properties');
}

export async function readRange(range) {
  const data = await api(SHEETS + env('SHEET_ID') + '/values/' + encodeURIComponent(range) +
    '?valueRenderOption=FORMATTED_VALUE');
  return data.values || [];
}

export async function writeRange(range, values) {
  return api(SHEETS + env('SHEET_ID') + '/values/' + encodeURIComponent(range) + '?valueInputOption=USER_ENTERED', {
    method: 'PUT',
    body: JSON.stringify({ values })
  });
}

export async function appendRows(range, values) {
  if (!values.length) return;
  return api(SHEETS + env('SHEET_ID') + '/values/' + encodeURIComponent(range) +
    ':append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS', {
    method: 'POST',
    body: JSON.stringify({ values })
  });
}

export async function batchUpdate(requests) {
  return api(SHEETS + env('SHEET_ID') + ':batchUpdate', { method: 'POST', body: JSON.stringify({ requests }) });
}

export async function batchWrite(data) {
  if (!data.length) return;
  return api(SHEETS + env('SHEET_ID') + '/values:batchUpdate', {
    method: 'POST',
    body: JSON.stringify({ valueInputOption: 'USER_ENTERED', data })
  });
}

// ---------------- Google Contacts (to find email addresses by name) ----------------
let peopleWarm = false;
/**
 * Searches the connected account's Contacts and "Other contacts" (people it has emailed with).
 * Returns [{ name, email }]. Throws an Error with code 'NO_SCOPE' if Contacts access was not granted.
 */
export async function searchPeople(query) {
  const mask = 'names,emailAddresses';
  const urls = [
    q => `https://people.googleapis.com/v1/otherContacts:search?pageSize=30&readMask=${mask}&query=${encodeURIComponent(q)}`,
    q => `https://people.googleapis.com/v1/people:searchContacts?pageSize=30&readMask=${mask}&query=${encodeURIComponent(q)}`
  ];
  const token = await getAccessToken();
  const get = async url => {
    const r = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    const text = await r.text();
    if (r.status === 403 && /insufficient|PERMISSION_DENIED|SERVICE_DISABLED|has not been used/i.test(text)) {
      const e = new Error(/SERVICE_DISABLED|has not been used/.test(text)
        ? 'People API is not enabled in Google Cloud (search "People API" → Enable).'
        : 'Contacts access not granted yet – click "1. Connect Google account" again and update GOOGLE_REFRESH_TOKEN.');
      e.code = 'NO_SCOPE';
      throw e;
    }
    if (!r.ok) return { results: [] };
    return JSON.parse(text || '{}');
  };
  if (!peopleWarm) { // Google asks for one empty "warm-up" search before real searches
    await Promise.all(urls.map(u => get(u(''))));
    peopleWarm = true;
  }
  const out = [];
  for (const u of urls) {
    const data = await get(u(query));
    for (const r of data.results || []) {
      const p = r.person || {};
      const name = p.names?.[0]?.displayName || '';
      for (const e of p.emailAddresses || []) if (e.value) out.push({ name, email: e.value.trim() });
    }
  }
  return out;
}

// ---------------- Gmail ----------------
function b64url(str) {
  return Buffer.from(str, 'utf8').toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function encodeHeader(s) {
  return /^[\x20-\x7E]*$/.test(s) ? s : `=?UTF-8?B?${Buffer.from(s, 'utf8').toString('base64')}?=`;
}

let cachedEmail = null;
/** Email address of the connected Google account. */
export async function getMyEmail() {
  if (cachedEmail) return cachedEmail;
  const data = await api('https://openidconnect.googleapis.com/v1/userinfo');
  cachedEmail = data.email;
  return cachedEmail;
}

export async function sendEmail({ to, cc, replyTo, fromName, subject, text }) {
  const me = await getMyEmail();
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5">' +
    text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>') + '</div>';
  const boundary = 'b_' + Math.random().toString(36).slice(2);
  const lines = [
    `To: ${to}`,
    cc ? `Cc: ${cc}` : null,
    replyTo ? `Reply-To: ${replyTo}` : null,
    `From: ${encodeHeader(fromName || 'HR Department')} <${me}>`,
    `Subject: ${encodeHeader(subject)}`,
    'MIME-Version: 1.0',
    `Content-Type: multipart/alternative; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    'Content-Type: text/plain; charset="UTF-8"',
    'Content-Transfer-Encoding: base64',
    '',
    Buffer.from(text, 'utf8').toString('base64'),
    `--${boundary}`,
    'Content-Type: text/html; charset="UTF-8"',
    'Content-Transfer-Encoding: base64',
    '',
    Buffer.from(html, 'utf8').toString('base64'),
    `--${boundary}--`
  ].filter(l => l !== null);
  return api('https://gmail.googleapis.com/gmail/v1/users/me/messages/send', {
    method: 'POST',
    body: JSON.stringify({ raw: b64url(lines.join('\r\n')) })
  });
}
