// Vercel Routing Middleware: the shared access password (see lib/access.js). Opening the main page needs the
// entry ticket from a password entered just now, so every visit asks for the password; the screen's files and
// API calls need the session cookie. The login page and login API stay open. Without ACCESS_PASSWORD the site is open.
import { COOKIE, TICKET, cookieValue, valid } from './lib/access.js';

export const config = { matcher: '/:path*' };
const OPEN = new Set(['/login.html', '/api/login', '/favicon.svg']);
const ENTRY = new Set(['/', '/index.html']);
const NEED = '접속 암호가 필요합니다. 페이지를 새로고침해 암호를 넣어 주세요.';

export default async function middleware(request) {
  const password = process.env.ACCESS_PASSWORD;
  if (!password) return;
  const url = new URL(request.url);
  if (OPEN.has(url.pathname)) return;
  const cookies = request.headers.get('cookie');
  const session = await valid(password, 'access', cookieValue(cookies, COOKIE));
  if (session && (!ENTRY.has(url.pathname) || await valid(password, 'ticket', cookieValue(cookies, TICKET)))) return;
  if (url.pathname.startsWith('/api/'))
    return new Response(JSON.stringify({ error: NEED, message: NEED }),
      { status: 401, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' } });
  const login = new URL('/login.html', url);
  if (!ENTRY.has(url.pathname) || url.search) login.searchParams.set('next', url.pathname + url.search);
  return new Response(null, { status: 307, headers: { Location: login.toString(), 'Cache-Control': 'no-store' } });
}
