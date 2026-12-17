// Runs the site on this PC without the Vercel CLI: node scripts/local-server.js  →  http://localhost:3000
// Same routing as on Vercel: middleware.js (access password, when ACCESS_PASSWORD is set), the api/ functions, public/.
import http from 'node:http';
import { readFile } from 'node:fs/promises';
import { extname, join, normalize } from 'node:path';
import { fileURLToPath } from 'node:url';
import review from '../api/review.js';
import login from '../api/login.js';
import middleware from '../middleware.js';

const root = fileURLToPath(new URL('../public/', import.meta.url));
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.svg': 'image/svg+xml', '.png': 'image/png' };
const FUNCTIONS = { '/api/review': review, '/api/login': login };
const port = Number(process.env.PORT || 3000);

http.createServer(async (req, res) => {
  const url = new URL(req.url, `http://localhost:${port}`);
  const blocked = await middleware(new Request(url, { method: req.method, headers: req.headers }));
  if (blocked) {
    res.writeHead(blocked.status, Object.fromEntries(blocked.headers));
    return res.end(Buffer.from(await blocked.arrayBuffer()));
  }
  const fn = FUNCTIONS[url.pathname];
  if (fn) {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const raw = Buffer.concat(chunks).toString('utf8');
    let body = {};
    try { body = raw ? JSON.parse(raw) : {}; } catch { body = raw; }
    const shim = Object.assign(res, {
      status(code) { res.statusCode = code; return shim; },
      json(value) { res.setHeader('Content-Type', 'application/json; charset=utf-8'); res.end(JSON.stringify(value)); return shim; },
    });
    req.headers['x-forwarded-proto'] = 'http';
    return fn(Object.assign(req, { body }), shim);
  }
  const path = normalize(join(root, url.pathname === '/' ? 'index.html' : decodeURIComponent(url.pathname)));
  if (!path.startsWith(root)) { res.statusCode = 403; return res.end(); }
  try {
    const data = await readFile(path);
    res.setHeader('Content-Type', TYPES[extname(path)] || 'application/octet-stream');
    res.end(data);
  } catch { res.statusCode = 404; res.end('not found'); }
}).listen(port, () => console.log(`http://localhost:${port}`));
