// Offline check of the two-stage flow with a fake AI provider (no network, no key): node scripts/selftest.js
import assert from 'node:assert/strict';
import handler from '../api/review.js';
import { CRITERIA } from '../lib/criteria.js';

const quote = CRITERIA.text.slice(CRITERIA.text.indexOf('행정규제라 함은'), CRITERIA.text.indexOf('행정규제라 함은') + 60);
const calls = [];
let script = [];
globalThis.fetch = async (url, init) => {
  const request = JSON.parse(init.body);
  calls.push({ url, request, auth: init.headers.Authorization });
  const answer = script.shift();
  if (typeof answer === 'number') return new Response('{}', { status: answer });
  return new Response(JSON.stringify({ choices: [{ message: { content: JSON.stringify(answer) } }] }), { status: 200 });
};
async function call(body, key = 'sk-test-12345678') {
  let status = 0, data = null;
  const res = { setHeader() {}, status(c) { status = c; return res; }, json(v) { data = v; return res; } };
  await handler({ method: 'POST', headers: { authorization: 'Bearer ' + key }, body }, res);
  return { status, data };
}
const review = (over = {}) => ({
  direction: 'strengthen', change_type: 'strengthened', obligation_target: '관리주체', before_obligation: '매년 1회 검사',
  after_obligation: '6개월마다 검사', change_reason: '검사 주기가 짧아져 부담이 늘었다.', context_findings: [], missing_context: [], citation_checks: [],
  is_regulation: 'yes', elements: { subject: '국가', object: '관리주체', purpose: '안전', content: '검사 의무', form: '시행규칙' },
  exclusion: '해당 없음', citizen_effect: '검사 의무 강화', regulation_reason: 'current_text와 비교하면 검사 의무가 강화된 규제다.',
  criteria_citations: [{ record_id: CRITERIA.record_id, section: 'Ⅰ-1.', quote, application: '관리주체에게 검사 의무를 부과하므로 해당한다.' }],
  law_citations: [], law_context_analysis: '', missing_information: [], non_target_type: 0, non_target_type_reason: '', ...over });

const item = { law_name: '시험법 시행규칙', article_id: '제5조', article_title: '안전검사',
  old_text: '① 관리주체는 매년 1회 안전검사를 받아야 한다.', new_text: '① 관리주체는 6개월마다 안전검사를 받아야 한다.', mode: 'amendment' };

// 1) diff: first answer misquotes the current text → corrective retry → accepted
script = [
  { changes: [{ location: '①', kind: 'modified', before: '매년 한 번', after: '6개월마다', reading: '주기 단축' }], not_comparable: [], uncertain: [] },
  { changes: [{ location: '①', kind: 'modified', before: '매년 1회', after: '6개월마다', reading: '주기 단축' }], not_comparable: [], uncertain: [] },
];
let r = await call({ provider: 'bizrouter', stage: 'diff', item, rows: [item] });
assert.equal(r.status, 200, JSON.stringify(r.data));
assert.equal(calls.length, 2);
assert.match(calls[1].request.messages.at(-1).content, /현행 칸 원문/);
assert.equal(calls[0].url, 'https://api.bizrouter.ai/v1/chat/completions');
assert.equal(calls[0].request.model, 'openai/gpt-6-luna');
assert.equal(calls[0].auth, 'Bearer sk-test-12345678');
const diff = r.data.diff;

// 2) review → strengthened + regulation → 규제심사 대상; field names humanized
script = [review()];
r = await call({ provider: 'openai', stage: 'review', item, rows: [item], diff });
assert.equal(r.status, 200, JSON.stringify(r.data));
assert.equal(calls.at(-1).url, 'https://api.openai.com/v1/chat/completions');
assert.equal(calls.at(-1).request.max_completion_tokens, 8000);
const result = r.data.result;
assert.equal(result.review_scope, 'target');
assert.equal(result.verdict, '규제 신설·강화 → 규제심사 대상');
assert.match(result.regulation_reason, /^현행과 비교하면/);
assert.ok(!JSON.stringify(calls.at(-1).request).includes('classifier'));

// 3) provision as it stands → no diff call; 비대상 유형 kept for "no"
const before = calls.length;
script = [review({ is_regulation: 'no', non_target_type: 3, non_target_type_reason: '위원회 운영 사항', criteria_citations: [] }), review({ is_regulation: 'no', non_target_type: 3, non_target_type_reason: '위원회 운영 사항' })];
r = await call({ provider: 'bizrouter', stage: 'review', item: { law_name: '시험법', article_id: '제3조', new_text: '위원회는 위원장 1명을 둔다.', mode: 'regulation_only' } });
assert.equal(r.status, 200, JSON.stringify(r.data));
assert.equal(calls.length - before, 2, 'missing criteria citation should trigger one retry');
assert.equal(r.data.result.verdict, '행정규제 미해당');
assert.equal(r.data.result.non_target_type, 3);

// 4) errors: no key, rejected key
r = await call({ stage: 'review', item }, '');
assert.equal(r.status, 400);
script = [401];
r = await call({ stage: 'diff', item });
assert.equal(r.status, 401);
assert.match(r.data.error, /거부/);
console.log('selftest ok:', calls.length, 'fake AI calls');

// 5) HWPX reader: the app's sample and a multi-article fixture (scripts/make_fixture.py)
import { readFileSync } from 'node:fs';
await import('../public/hwpx.js');
const readFixture = async name => {
  const buf = readFileSync(new URL('./fixtures/' + name, import.meta.url));
  return globalThis.HwpxReader.read(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length), name);
};
const sample = await readFixture('sample.hwpx');
assert.equal(sample.law_name, '식품위생법');
assert.deepEqual(sample.items.map(i => i.article_id), ['제39조']);
assert.deepEqual(sample.items[0].marked.proposed, ['15일']);
const multi = await readFixture('multi.hwpx');
assert.equal(multi.blue_filter, true);
assert.deepEqual(multi.items.map(i => [i.article_id, i.review]), [['제1조', false], ['제2조', true], ['1. (현행과 같음)', true]]);
assert.match(multi.items[1].old_text, /① 관리주체는[\s\S]*② 검사 결과는/);
assert.ok(!multi.items.some(i => /검토의견/.test(i.old_text + i.new_text)), '비고 column must not reach the review');
assert.equal(multi.items[2].article_title, '[별표 1] 시설기준(제3조 관련)');

// 6) marked spans go to the change finder, and an uncovered marked span triggers a retry
const art = multi.items[1];
script = [
  { changes: [{ location: '①', kind: 'modified', before: '매년 1회', after: '6개월마다', reading: '주기 단축' }], not_comparable: [], uncertain: [] },
  { changes: [{ location: '①', kind: 'modified', before: '매년 1회', after: '6개월마다', reading: '주기 단축' },
              { location: '②', kind: 'added', before: '', after: '7일 이내에', reading: '보고 기한 신설' }], not_comparable: [], uncertain: [] },
];
const n0 = calls.length;
r = await call({ stage: 'diff', item: art, rows: multi.items });
assert.equal(r.status, 200, JSON.stringify(r.data));
assert.equal(calls.length - n0, 2);
const sent = JSON.parse(calls[n0].request.messages[1].content);
assert.deepEqual(sent.article.marked_changes, { proposed: ['6개월마다', '7일 이내에'] });
assert.equal(sent.whole_document.row_count, 3);
assert.match(calls[n0 + 1].request.messages.at(-1).content, /7일이내에/);
console.log('hwpx ok:', multi.items.length, 'articles from multi.hwpx');
