// Small helpers shared by the API routes
import crypto from 'node:crypto';

export function json(res, status, data) {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(data));
}

function safeEqual(a, b) {
  const x = Buffer.from(String(a || '')), y = Buffer.from(String(b || ''));
  return x.length === y.length && crypto.timingSafeEqual(x, y);
}

/** Dashboard actions need the ADMIN_KEY (sent as the x-admin-key header or ?key=). */
export function isAdmin(req) {
  const key = process.env.ADMIN_KEY;
  if (!key) return false;
  const url = new URL(req.url, 'http://x');
  return safeEqual(req.headers['x-admin-key'] || url.searchParams.get('key'), key);
}

export function requireAdmin(req, res) {
  if (!process.env.ADMIN_KEY) { json(res, 500, { error: 'ADMIN_KEY is not set in Vercel environment variables.' }); return false; }
  if (!isAdmin(req)) { json(res, 401, { error: 'Wrong admin password.' }); return false; }
  return true;
}

export function isCron(req) {
  const secret = process.env.CRON_SECRET;
  return !!secret && safeEqual(req.headers.authorization, `Bearer ${secret}`);
}

export function baseUrl(req) {
  if (process.env.APP_URL) return process.env.APP_URL.replace(/\/$/, '');
  const proto = req.headers['x-forwarded-proto'] || 'https';
  return `${proto}://${req.headers['x-forwarded-host'] || req.headers.host}`;
}

export async function readBody(req) {
  if (req.body && typeof req.body === 'object') return req.body;
  const chunks = [];
  for await (const c of req) chunks.push(c);
  const raw = Buffer.concat(chunks).toString('utf8');
  try { return raw ? JSON.parse(raw) : {}; } catch { return {}; }
}

export function sign(value) {
  return crypto.createHmac('sha256', process.env.ADMIN_KEY || 'x').update(value).digest('hex').slice(0, 32);
}
