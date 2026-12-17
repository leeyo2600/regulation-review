// OpenAI-compatible chat call with JSON-schema output, local validation and up to two corrective retries
// (same loop as _ta_call in the LawJudge app). The API key comes from the user's browser with each request
// and is only forwarded to the provider; it is never stored or logged here.
export const PROVIDERS = {
  bizrouter: { label: '비즈라우터', baseUrl: 'https://api.bizrouter.ai/v1', model: process.env.BIZROUTER_MODEL || 'openai/gpt-6-luna' },
  openai: { label: 'OpenAI', baseUrl: 'https://api.openai.com/v1', model: process.env.OPENAI_MODEL || 'gpt-6-luna' },
};

export class ReviewError extends Error {
  constructor(message, status = 502) { super(message); this.status = status; }
}

const sleep = ms => new Promise(r => setTimeout(r, ms));

// Keys stored on the server (Vercel environment variables). When one is set, everyone uses it and nobody types a key;
// the site is behind the access password (middleware.js). Without one, the key typed in the browser is used.
const ENV_KEY = { bizrouter: 'BIZROUTER_API_KEY', openai: 'OPENAI_API_KEY' };
export const storedKey = provider => String(process.env[ENV_KEY[provider]] || '').trim();

export function connection(body, headers, deadline) {
  const provider = PROVIDERS[body?.provider] ? body.provider : 'bizrouter';
  const auth = String(headers['authorization'] || '');
  const apiKey = storedKey(provider) || (auth.toLowerCase().startsWith('bearer ') ? auth.slice(7).trim() : '');
  if (!apiKey) throw new ReviewError('API 키가 없습니다. 화면 위쪽에 ' + PROVIDERS[provider].label + ' API 키를 넣어 주세요.', 400);
  if (!/^[\x21-\x7e]{8,400}$/.test(apiKey)) throw new ReviewError('API 키 형식이 올바르지 않습니다.', 400);
  return { provider, apiKey, deadline, ...PROVIDERS[provider] };
}

function rejected(conn, status) {
  return conn.provider === 'openai'
    ? `OpenAI가 API 키를 거부했습니다 (HTTP ${status}). platform.openai.com에서 발급한 키인지 확인해 주세요.`
    : `비즈라우터가 API 토큰을 거부했습니다 (HTTP ${status}). bizrouter.ai에서 발급한 API 키인지 확인해 주세요.`;
}

export async function callModel(conn, system, payload, schema, name, checkAnswer, sanitize) {
  let messages = [{ role: 'system', content: system }, { role: 'user', content: JSON.stringify(payload) }];
  let lastProblems = [], lastAnswer = null;
  for (let attempt = 0; attempt < 3; attempt++) {
    const request = { model: conn.model, messages,
      response_format: { type: 'json_schema', json_schema: { name, strict: true, schema } } };
    request[conn.provider === 'openai' ? 'max_completion_tokens' : 'max_tokens'] = 8000;
    let response = null, failure = null, retryAfter = 0;
    // Busy (429) or provider errors: wait and resend the same request. More articles run at once than in the app,
    // so waits are longer and honour Retry-After; the request itself is unchanged.
    for (const wait of [0, 3000, 10000, 20000, 30000]) {
      if (wait) await sleep(Math.max(wait, retryAfter));
      const left = conn.deadline - Date.now();
      if (left < 15000) break;
      const started = Date.now();
      try {
        response = await fetch(conn.baseUrl + '/chat/completions', {
          method: 'POST', headers: { Authorization: 'Bearer ' + conn.apiKey, 'Content-Type': 'application/json' },
          body: JSON.stringify(request), signal: AbortSignal.timeout(Math.min(240000, left - 5000)), redirect: 'error',
        });
      } catch (error) {
        response = null; failure = error;
        conn.calls?.push({ name, attempt, ms: Date.now() - started, status: error?.name || 'network' });
        continue;
      }
      if (![429, 500, 502, 503, 504].includes(response.status)) { conn.lastStart = started; break; }
      conn.calls?.push({ name, attempt, ms: Date.now() - started, status: response.status });
      retryAfter = Math.min(30000, (Number(response.headers.get('retry-after')) || 0) * 1000);
    }
    if (!response) {
      if (lastAnswer && sanitize) { const cleaned = sanitize(lastAnswer); if (!checkAnswer(cleaned).length) return cleaned; }
      const timedOut = !failure || failure.name === 'TimeoutError' || failure.name === 'AbortError';
      throw new ReviewError(timedOut ? 'AI 응답 시간이 초과되었습니다. 잠시 뒤 다시 시도해 주세요.' : conn.label + '에 연결하지 못했습니다: ' + (failure?.message || '알 수 없는 오류').slice(0, 120), 504);
    }
    if (response.status === 401 || response.status === 403) throw new ReviewError(rejected(conn, response.status), 401);
    if (response.status === 402) throw new ReviewError(conn.label + ' 잔액 또는 결제 한도를 확인해 주세요 (HTTP 402).', 402);
    if (response.status === 429) throw new ReviewError(conn.label + ' 요청 한도를 넘었습니다 (HTTP 429). 잠시 뒤 다시 시도하거나 동시 처리 수를 줄여 주세요.', 429);
    if (response.status >= 400) {
      let detail = '';
      try { detail = String((await response.json())?.error?.message || '').slice(0, 200); } catch { /* not JSON */ }
      throw new ReviewError(`${conn.label} 요청이 실패했습니다 (HTTP ${response.status})${detail ? ': ' + detail : ''}.`, 502);
    }
    let answer, data = null;
    try {
      data = await response.json();
      let content = data.choices[0].message.content || '';
      content = content.replace(/^\s*```(?:json)?\s*|\s*```\s*$/g, '');
      answer = JSON.parse(content);
      if (!answer || typeof answer !== 'object' || Array.isArray(answer)) throw new Error();
    } catch {
      lastProblems = ['출력이 JSON 객체가 아니다. 지정된 JSON 형식 하나만 출력하라.'];
      answer = null;
    }
    const usage = data?.usage || {};
    const call = { name, attempt, ms: Date.now() - conn.lastStart, status: response.status, finish: data?.choices?.[0]?.finish_reason || null,
      input_tokens: usage.prompt_tokens ?? null, cached_tokens: usage.prompt_tokens_details?.cached_tokens ?? null,
      output_tokens: usage.completion_tokens ?? null, reasoning_tokens: usage.completion_tokens_details?.reasoning_tokens ?? null };
    conn.calls?.push(call);
    if (answer) {
      lastAnswer = answer;
      lastProblems = checkAnswer(answer);
      call.problems = lastProblems.length;
      // Which checks failed: the fixed rule text only (cut before any quoted document text).
      if (lastProblems.length) call.kinds = [...new Set(lastProblems.map(p => String(p).split(/[(:]/)[0].slice(0, 30)))];
      if (!lastProblems.length) return answer;
      // Last attempt, or not enough time left for another: drop unverifiable quotes instead of failing the article.
      if ((attempt === 2 || conn.deadline - Date.now() < 60000) && sanitize) {
        const cleaned = sanitize(answer);
        if (!checkAnswer(cleaned).length) return cleaned;
      }
      messages = [...messages, { role: 'assistant', content: JSON.stringify(answer) }];
    }
    messages = [...messages, { role: 'user', content: '다음 문제를 고쳐 같은 JSON 형식으로 다시 답하라.\n- ' + lastProblems.join('\n- ') }];
    if (conn.deadline - Date.now() < 30000) break;
  }
  throw new ReviewError('AI 응답이 검증을 통과하지 못했습니다: ' + lastProblems.slice(0, 3).join(' / '), 502);
}

// The screen's key check: one tiny request, so a wrong key or empty balance shows up before a review starts.
export async function checkConnection(conn) {
  const request = { model: conn.model, messages: [{ role: 'user', content: 'OK' }] };
  request[conn.provider === 'openai' ? 'max_completion_tokens' : 'max_tokens'] = 16;
  let response;
  try {
    response = await fetch(conn.baseUrl + '/chat/completions', { method: 'POST', redirect: 'error', signal: AbortSignal.timeout(60000),
      headers: { Authorization: 'Bearer ' + conn.apiKey, 'Content-Type': 'application/json' }, body: JSON.stringify(request) });
  } catch (error) {
    throw new ReviewError(conn.label + '에 연결하지 못했습니다: ' + String(error?.message || error).slice(0, 120), 504);
  }
  if (response.status === 401 || response.status === 403) throw new ReviewError(rejected(conn, response.status), 401);
  if (response.status === 402) throw new ReviewError(conn.label + ' 잔액 또는 결제 한도를 확인해 주세요 (HTTP 402).', 402);
  if (response.status >= 400) {
    let detail = '';
    try { detail = String((await response.json())?.error?.message || '').slice(0, 200); } catch { /* not JSON */ }
    throw new ReviewError(`${conn.label} 연결 확인이 실패했습니다 (HTTP ${response.status})${detail ? ': ' + detail : ''}.`, 502);
  }
  return { message: `${conn.label} 연결을 확인했습니다. 모델 ${conn.model.replace(/^openai\//, '')}로 검토합니다.` };
}
