// POST /api/review  (Authorization: Bearer <the user's AI API key>)
// body: { provider: 'bizrouter' | 'openai', stage: 'check' | 'diff' | 'review', item, rows?, diff?, same_law? }
//   stage 'check'  → { message } : API 키 연결 확인 (짧은 요청 하나)
//   stage 'diff'   → { diff }    : 변경 부분 파악 (현행·개정안 비교일 때만 AI를 부름)
//   stage 'review' → { result }  : 규제 심사관 판단과 최종 결과
import { checkConnection, connection, PROVIDERS, ReviewError, storedKey } from '../lib/provider.js';
import { normalizeItem, runDiff, runReview } from '../lib/workflow.js';

const BUDGET_MS = 285000;

export default async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  // GET → which connections have a key stored on the server (never the key itself).
  if (req.method === 'GET') return res.status(200).json({ stored: Object.fromEntries(Object.keys(PROVIDERS).map(p => [p, !!storedKey(p)])) });
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'GET, POST');
    return res.status(405).json({ error: 'POST만 받습니다.' });
  }
  const deadline = Date.now() + BUDGET_MS;
  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : (req.body || {});
    const conn = connection(body, req.headers, deadline);
    conn.calls = [];
    const started = Date.now();
    // Time spent and AI calls made by this stage (no text, no key): returned to the browser and logged so a slow
    // review can be traced to its stage, its busy-retries and its quote-correction retries.
    const timing = () => {
      const t = { stage: body.stage, ms: Date.now() - started, calls: conn.calls };
      console.log('review timing ' + JSON.stringify(t));
      return t;
    };
    if (body.stage === 'check') return res.status(200).json(await checkConnection(conn));
    const item = normalizeItem(body.item);
    const rows = Array.isArray(body.rows) ? body.rows.slice(0, 1500).map(r => ({
      article_id: String(r?.article_id ?? ''), article_title: String(r?.article_title ?? ''),
      old_text: String(r?.old_text ?? ''), new_text: String(r?.new_text ?? '') })) : [];
    if (body.stage === 'diff') { const diff = await runDiff(conn, item, rows); return res.status(200).json({ diff, timing: timing() }); }
    if (body.stage === 'review') {
      const diff = body.diff && typeof body.diff === 'object' ? body.diff : null;
      if (item.mode === 'amendment' && !diff) throw new ReviewError('변경 부분 파악 결과가 없습니다.', 400);
      const result = await runReview(conn, item, rows, diff, body.same_law);
      return res.status(200).json({ result, timing: timing() });
    }
    throw new ReviewError('stage는 diff 또는 review여야 합니다.', 400);
  } catch (error) {
    const status = error instanceof ReviewError ? error.status : error instanceof SyntaxError ? 400 : 500;
    if (status === 500) console.error('review failed:', error?.stack || error);
    return res.status(status).json({ error: status === 500 ? '서버 오류가 발생했습니다: ' + String(error?.message || error).slice(0, 200) : error.message });
  }
}
