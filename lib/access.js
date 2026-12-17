// Shared access password (Vercel environment variable ACCESS_PASSWORD). No password set → the site stays open.
// Two signed cookies, both HMAC'd under the password (changing the password signs everyone out):
//   lj_access  session cookie (gone when the browser closes, and valid 12 hours at most) for the screen's files and API calls
//   lj_ticket  one visit: opening the main page needs it, and that page deletes it at once (public/web-backend.js),
//              so every visit asks for the password again, even while lj_access is still there. It also expires
//              30 seconds after the password is entered, in case the page never opens.
export const COOKIE = 'lj_access';
export const TICKET = 'lj_ticket';
export const SESSION_MS = 12 * 3600 * 1000;
export const TICKET_MS = 30 * 1000;

async function mac(password, label) {
  const enc = new TextEncoder();
  const key = await crypto.subtle.importKey('raw', enc.encode(password), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  const sig = await crypto.subtle.sign('HMAC', key, enc.encode(label));
  return [...new Uint8Array(sig)].map(b => b.toString(16).padStart(2, '0')).join('');
}

// "<expiry ms>.<hmac>" for kind 'access' or 'ticket'.
export async function issue(password, kind, ms) {
  const exp = Date.now() + ms;
  return exp + '.' + await mac(password, `lawjudge-web-${kind}-v2:${exp}`);
}

export async function valid(password, kind, value) {
  const [exp, sig] = String(value || '').split('.');
  if (!/^\d{10,16}$/.test(exp || '') || Number(exp) < Date.now()) return false;
  return same(sig, await mac(password, `lawjudge-web-${kind}-v2:${exp}`));
}

export function cookieValue(header, name = COOKIE) {
  for (const part of String(header || '').split(';')) {
    const at = part.indexOf('=');
    if (at > 0 && part.slice(0, at).trim() === name) return part.slice(at + 1).trim();
  }
  return '';
}

// Constant-time comparison of two strings.
export function same(a, b) {
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}
