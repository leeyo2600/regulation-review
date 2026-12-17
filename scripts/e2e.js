// End-to-end check of the real screen in headless Edge/Chrome with a fake AI provider (no network, no key):
//   node scripts/e2e.js [screenshot folder]
// Uploads scripts/fixtures/multi.hwpx, runs the review, and checks the result screen and the Excel download.
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { CRITERIA } from '../lib/criteria.js';

const shots = process.argv[2] || tmpdir();
const fixture = fileURLToPath(new URL('./fixtures/multi.hwpx', import.meta.url));
const fixture2 = fileURLToPath(new URL('./fixtures/sample.hwpx', import.meta.url));
const PORT = 3217, DEBUG = 9337;

// ---- fake AI provider (the server's outgoing fetch) ----
const realFetch = globalThis.fetch;
const quote = CRITERIA.text.slice(CRITERIA.text.indexOf('행정규제라 함은'), CRITERIA.text.indexOf('행정규제라 함은') + 60);
let aiCalls = 0, delay = 300;
const callLog = [];   // [article id, start, end] of each fake AI call (sample.hwpx holds 제39조 only)
globalThis.fetch = async (url, init) => {
  if (!String(url).includes('/chat/completions')) return realFetch(url, init);
  aiCalls++;
  // With a key stored on the server (BIZROUTER_API_KEY), that key is what reaches the provider.
  if (process.env.BIZROUTER_API_KEY) assert.equal(init.headers.Authorization, 'Bearer ' + process.env.BIZROUTER_API_KEY);
  const request = JSON.parse(init.body), name = request.response_format?.json_schema?.name;
  const payload = name ? JSON.parse(request.messages[1].content) : null;
  let answer = 'OK';
  if (name === 'ChangeReport') answer = { changes: [], not_comparable: [], uncertain: ['개정안 전체 확인: ' + payload.article.proposed_text_as_written] };
  if (name === 'RegulationReview') answer = {
    direction: 'strengthen', change_type: 'strengthened', obligation_target: '관리주체', before_obligation: '매년 1회 검사',
    after_obligation: '6개월마다 검사', change_reason: '검사 주기가 짧아져 부담이 늘었다.', context_findings: [], missing_context: [], citation_checks: [],
    is_regulation: 'yes', elements: { subject: '국가', object: '관리주체', purpose: '안전 확보', content: '검사 의무', form: '시행규칙' },
    exclusion: '적용 제외 사무가 아니다.', citizen_effect: '검사 의무가 강화된다.', regulation_reason: '관리주체에게 더 잦은 검사 의무를 부과하므로 행정규제에 해당한다.',
    criteria_citations: [{ record_id: CRITERIA.record_id, section: 'Ⅰ.1.', quote, application: '관리주체에게 검사 의무를 부과하므로 행정규제의 정의에 해당한다.' }],
    law_citations: [], law_context_analysis: '', missing_information: [], non_target_type: 0, non_target_type_reason: '' };
  const started = Date.now();
  await new Promise(r => setTimeout(r, delay));
  if (payload) callLog.push([payload.article?.article_id || '', started, Date.now()]);
  return new Response(JSON.stringify({ choices: [{ message: { content: typeof answer === 'string' ? answer : JSON.stringify(answer) } }] }), { status: 200 });
};
process.env.PORT = String(PORT);
await import('./local-server.js');

// ---- browser over the DevTools protocol ----
const browserPath = ['C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Google/Chrome/Application/chrome.exe'].find(existsSync);
assert.ok(browserPath, 'Edge or Chrome not found');
const profile = mkdtempSync(join(tmpdir(), 'lawjudge-e2e-'));
const browser = spawn(browserPath, ['--headless=new', '--remote-debugging-port=' + DEBUG, '--user-data-dir=' + profile, '--window-size=1400,1000', '--no-first-run', 'about:blank'], { stdio: 'ignore' });
const sleep = ms => new Promise(r => setTimeout(r, ms));
let target;
for (let i = 0; i < 50 && !target; i++) {
  await sleep(200);
  try { target = (await (await realFetch(`http://127.0.0.1:${DEBUG}/json/list`)).json()).find(t => t.type === 'page'); } catch { /* starting */ }
}
assert.ok(target, 'browser did not start');
const ws = new WebSocket(target.webSocketDebuggerUrl);
await new Promise(r => ws.addEventListener('open', r, { once: true }));
let seq = 0;
const pending = new Map(), errors = [];
ws.addEventListener('message', event => {
  const msg = JSON.parse(event.data);
  if (msg.id && pending.has(msg.id)) { pending.get(msg.id)(msg); pending.delete(msg.id); }
  if (msg.method === 'Runtime.exceptionThrown') errors.push(msg.params.exceptionDetails.exception?.description || msg.params.exceptionDetails.text);
  if (msg.method === 'Runtime.consoleAPICalled' && msg.params.type === 'error') errors.push(msg.params.args.map(a => a.value ?? a.description).join(' '));
});
const cdp = (method, params = {}) => new Promise((resolve, reject) => {
  const id = ++seq;
  pending.set(id, msg => msg.error ? reject(new Error(method + ': ' + msg.error.message)) : resolve(msg.result));
  ws.send(JSON.stringify({ id, method, params }));
});
const run = async expression => {
  const r = await cdp('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description || r.exceptionDetails.text);
  return r.result.value;
};
const waitFor = async (expression, ms = 60000) => {
  for (const end = Date.now() + ms; Date.now() < end; await sleep(300)) if (await run(expression)) return;
  throw new Error('timed out waiting for: ' + expression);
};
const shot = async name => {
  const { data } = await cdp('Page.captureScreenshot', { format: 'png', captureBeyondViewport: true });
  await writeFile(join(shots, name), Buffer.from(data, 'base64'));
};

try {
  await cdp('Runtime.enable'); await cdp('Page.enable'); await cdp('DOM.enable');
  await cdp('Page.navigate', { url: `http://localhost:${PORT}/` });
  await waitFor("document.readyState==='complete' && typeof initialize==='function'");
  await run("localStorage.setItem('lawjudge.web.mode','bizrouter'); localStorage.setItem('lawjudge.web.key.bizrouter','sk-test-1234567890'); true");
  await cdp('Page.reload');
  await waitFor("document.readyState==='complete' && document.getElementById('model-status-text').textContent.includes('검토 사용 중')");
  await shot('1-start.png');
  if (process.env.BIZROUTER_API_KEY) {
    assert.ok(await run("document.getElementById('bizrouter-change').hidden && document.getElementById('bizrouter-key').hidden"), 'no key entry with a server key');
    assert.ok(await run("!localStorage.getItem('lawjudge.web.key.bizrouter')"), 'browser key removed when the server has one');
    console.log('server key ok');
  }

  // upload the HWPX and run the review
  const { root } = await cdp('DOM.getDocument');
  const { nodeId } = await cdp('DOM.querySelector', { nodeId: root.nodeId, selector: '#amendment-file' });
  await cdp('DOM.setFileInputFiles', { nodeId, files: [fixture] });
  await waitFor("document.querySelectorAll('#file-queue .queue-item').length===1");
  await run("document.getElementById('start-batch').click(); true");
  await waitFor("!document.getElementById('panel-progress').hidden");
  await sleep(500);
  await shot('2-progress.png');
  await waitFor("!document.getElementById('result-content').hidden", 90000);
  const options = await run("[...document.querySelectorAll('#article-select option')].map(o=>o.textContent)");
  console.log('articles:', options);
  assert.equal(options.length, 2, 'blue filter keeps 제2조 and the 별표 item');
  assert.ok(options.every(o => o.includes('규제심사 대상')), 'fake AI answers strengthened + regulation');
  assert.ok(await run("document.querySelector('.conclusion-title').textContent==='규제심사 대상'"));
  assert.ok(await run("document.querySelectorAll('#article-detail mark.source-original-blue').length>=2"), 'blue marks shown in 개정안');
  await shot('3-result.png');
  await run("document.querySelectorAll('details.result-fold').forEach(d=>d.open=true); true");
  await sleep(800);
  await shot('4-result-open.png');

  // downloads come from the saved run
  const size = await run("fetch('/api/export?run_id='+encodeURIComponent(current.run_id)+'&format=xlsx').then(r=>r.blob()).then(b=>b.size)");
  assert.ok(size > 1000, 'xlsx export');
  const csv = await run("fetch('/api/export?run_id='+encodeURIComponent(current.run_id)+'&format=csv').then(r=>r.text())");
  assert.match(csv, /검토 결과,세부 판단/);
  // a reload starts a new visit: previous results are cleared and the screen opens at 문서 준비
  await cdp('Page.reload');
  await waitFor("document.readyState==='complete' && typeof initialize==='function' && !document.getElementById('panel-upload').hidden", 20000);
  assert.ok(await run("document.getElementById('result-content').hidden"), 'no previous result after a reload');

  // two files: the second file's articles start while the first is still finishing (one shared pool)
  const pick = async files => {
    const { root: r } = await cdp('DOM.getDocument');
    const { nodeId: input } = await cdp('DOM.querySelector', { nodeId: r.nodeId, selector: '#amendment-file' });
    await cdp('DOM.setFileInputFiles', { nodeId: input, files });
  };
  const savedRuns = "new Promise(ok=>{const q=indexedDB.open('lawjudge-web');q.onsuccess=()=>{const c=q.result.transaction('runs').objectStore('runs').count();c.onsuccess=()=>ok(c.result);};})";
  await run("switchTab('upload'); true");
  await pick([fixture, fixture2]);
  await waitFor("document.querySelectorAll('#file-queue .queue-item').length>=2");
  callLog.length = 0; delay = 1500;
  await run("document.getElementById('start-batch').click(); true");
  await waitFor("!batch?.active && /완료 2개/.test(document.getElementById('queue-summary').textContent)", 90000);
  const first = callLog.filter(c => c[0] !== '제39조'), second = callLog.filter(c => c[0] === '제39조');
  assert.ok(first.length && second.length, 'both files called the AI');
  assert.ok(Math.min(...second.map(c => c[1])) < Math.max(...first.map(c => c[2])), 'second file started before the first finished');
  console.log(`two files ok: ${first.length}+${second.length} AI calls, overlapping`);

  // stopping during the first file keeps nothing for the file queued behind it
  const runsBefore = await run(savedRuns);
  await run("switchTab('upload'); true");
  await pick([fixture, fixture2]);
  await waitFor("document.querySelectorAll('#file-queue .queue-item').length>=2 && !document.getElementById('start-batch').disabled");
  callLog.length = 0; delay = 4000;
  await run("document.getElementById('start-batch').click(); true");
  await sleep(1500);
  await run("document.getElementById('stop-job').click(); true");
  await waitFor("!batch?.active", 30000);
  await sleep(5000);
  const runsAfter = await run(savedRuns);
  console.log('saved runs before/after stop:', runsBefore, runsAfter, '|', await run("document.getElementById('queue-summary').textContent"));
  assert.ok(runsAfter - runsBefore <= 1, 'nothing saved for the file behind the stopped one');
  assert.ok(errors.length === 0, 'browser errors:\n' + errors.join('\n'));
  console.log(`e2e ok: ${aiCalls} fake AI calls, xlsx ${size} bytes, screenshots in ${shots}`);
} catch (error) {
  console.error('e2e FAILED:', error?.stack || error);
  process.exitCode = 1;
} finally {
  ws.close(); browser.kill();
  await sleep(500);
  try { rmSync(profile, { recursive: true, force: true }); } catch { /* browser may still hold files */ }
  process.exit(process.exitCode || 0);
}
