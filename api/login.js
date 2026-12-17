// POST /api/login { password } → sets the session cookie and the short entry ticket (see lib/access.js).
import { COOKIE, TICKET, SESSION_MS, TICKET_MS, issue, same } from '../lib/access.js';

export default async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method !== 'POST') { res.setHeader('Allow', 'POST'); return res.status(405).json({ error: 'POST만 받습니다.' }); }
  const password = process.env.ACCESS_PASSWORD;
  if (!password) return res.status(200).json({ ok: true, open: true });
  let body = req.body;
  try { if (typeof body === 'string') body = JSON.parse(body); } catch { body = {}; }
  const given = String(body?.password ?? '').slice(0, 200);
  if (!same(given, password)) {
    await new Promise(r => setTimeout(r, 1000)); // slows down guessing
    return res.status(401).json({ error: '암호가 맞지 않습니다.' });
  }
  const secure = (req.headers['x-forwarded-proto'] || 'https') === 'https' ? '; Secure' : '';
  res.setHeader('Set-Cookie', [
    // No Max-Age: a session cookie, dropped when the browser closes (and refused after 12 hours anyway).
    `${COOKIE}=${await issue(password, 'access', SESSION_MS)}; Path=/; HttpOnly; SameSite=Strict${secure}`,
    // Not HttpOnly: the main page deletes it as soon as it opens (public/web-backend.js), so it lets in one visit only.
    // Alone it opens nothing; the screen's files and API calls still need lj_access.
    `${TICKET}=${await issue(password, 'ticket', TICKET_MS)}; Path=/; Max-Age=${TICKET_MS / 1000}; SameSite=Strict${secure}`,
  ]);
  return res.status(200).json({ ok: true });
}
