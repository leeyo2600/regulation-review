// Two-stage AI review, ported from the LawJudge app (two_agent_workflow.py, version two-agent-v13) without the
// BERT classifier: the regulation reviewer's answer is final.
//   1) 변경 부분 파악 (diff): finds only what differs between 현행 and 개정안 as written; quotes are checked in code.
//   2) 규제 심사관 (review): change direction and regulation, from the change report + 판단기준서.
// Each stage is one HTTP request from the browser, so a single Vercel function call stays within its time limit.
import { DIFF_SYSTEM, NON_TARGET_TYPES as RAW_TYPES, REGULATION_SYSTEM, REGULATION_ONLY_NOTE, SAME_LAW_NOTE, PROPOSED_ONLY_NOTE } from './prompts.js';
import { CRITERIA } from './criteria.js';
import { callModel } from './provider.js';

export const WORKFLOW_VERSION = 'web-two-agent-v1 (from two-agent-v13, no classifier)';
export const NON_TARGET_TYPES = Object.fromEntries(Object.entries(RAW_TYPES).map(([k, v]) => [Number(k), v]));

// ---------- schemas ----------
const obj = (properties, required) => ({ type: 'object', additionalProperties: false, properties, required: required || Object.keys(properties) });
const STR = { type: 'string' };
export const DIFF_KINDS = { modified: '수정', added: '추가', deleted: '삭제', merged: '통합', split: '분리', moved: '이동' };
const DIFF_SCHEMA = obj({
  changes: { type: 'array', maxItems: 20, items: obj({ location: STR, kind: { type: 'string', enum: Object.keys(DIFF_KINDS) }, before: STR, after: STR, reading: STR }) },
  not_comparable: { type: 'array', items: STR },
  uncertain: { type: 'array', items: STR },
});
const REGULATION_SCHEMA = obj({
  direction: { type: 'string', enum: ['strengthen', 'relax', 'none', 'unclear'] },
  change_type: { type: 'string', enum: ['new', 'strengthened', 'relaxed', 'abolished', 'reference_fix', 'wording', 'unclear'] },
  obligation_target: STR, before_obligation: STR, after_obligation: STR, change_reason: STR,
  context_findings: { type: 'array', maxItems: 6, items: obj({ location: STR, quote: STR, meaning: STR }) },
  missing_context: { type: 'array', items: STR },
  citation_checks: { type: 'array', maxItems: 10, items: obj({
    before_ref: STR, after_ref: STR,
    before_target: { type: 'string', enum: ['absent', 'unrelated', 'same_content', 'different_content', 'unknown'] },
    before_evidence: STR, after_evidence: STR, shared_subject: STR,
    conclusion: { type: 'string', enum: ['citation_error_fix', 'renumbering', 'different_provision', 'cannot_tell'] },
    reason: STR }) },
  is_regulation: { type: 'string', enum: ['yes', 'no', 'uncertain'] },
  elements: obj(Object.fromEntries(['subject', 'object', 'purpose', 'content', 'form'].map(k => [k, STR]))),
  exclusion: STR, citizen_effect: STR, regulation_reason: STR,
  criteria_citations: { type: 'array', items: obj({ record_id: STR, section: { type: 'string', minLength: 1, maxLength: 180 },
    quote: { type: 'string', minLength: 10, maxLength: 700 }, application: { type: 'string', minLength: 10, maxLength: 700 } }) },
  law_citations: { type: 'array', items: obj({ record_id: STR, quote: STR, application: STR }) },
  law_context_analysis: STR,
  missing_information: { type: 'array', items: STR },
  non_target_type: { type: 'integer', enum: [0, ...Object.keys(NON_TARGET_TYPES).map(Number)] },
  non_target_type_reason: STR,
});

const DIRECTION_OF = { new: 'strengthen', strengthened: 'strengthen', relaxed: 'relax', abolished: 'relax', reference_fix: 'none', wording: 'none', unclear: 'unclear' };
const DIRECTION_LABELS = { strengthen: '신설·강화', relax: '폐지·완화', none: '실질 변경 없음', unclear: '변경 방향 확인 필요' };
const SUBTYPE_LABELS = { reference_fix: '인용·체계 정비', wording: '자구 정비' };
const CITATION_TARGET_LABELS = { absent: '공식 원문에 없는 번호', unrelated: '무관한 조항', same_content: '같은 내용의 조항', different_content: '다른 내용의 관련 조항', unknown: '원문 미확인' };
const CITATION_CONCLUSION_LABELS = { citation_error_fix: '인용 오류 정정', renumbering: '번호 정비(같은 내용)', different_provision: '다른 조항 적용(인용 오류 아님)', cannot_tell: '확정 불가 · 담당자 검토' };
const CHECK_ALLOWED = { absent: ['citation_error_fix', 'cannot_tell'], unrelated: ['citation_error_fix', 'cannot_tell'], same_content: ['renumbering', 'cannot_tell'], different_content: ['different_provision', 'cannot_tell'], unknown: ['cannot_tell'] };

// ---------- text helpers ----------
const PLACEHOLDER = /[-‐‑–—―─━]{3,}|\(\s*현\s*행\s*과\s*같\s*음\s*\)/;
const PLACEHOLDER_G = new RegExp(PLACEHOLDER.source, 'g');
const OMITTED = /\(\s*생\s*략\s*\)/;
const DELETED = /^\s*(제\s*\d+\s*조(\s*의\s*\d+)?)?[\s<〈[(]*삭\s*제[\s>〉\])]*(<[^>]*>|〈[^〉]*〉|\([^)]*\))?\s*$/;
const squash = t => String(t ?? '').replace(/\s+/g, '');
const contains = (source, quote) => { const q = squash(quote); return !!q && squash(source).includes(q); };
const EDGE = '.,:;·';
const stripEdge = s => { let a = 0, b = s.length; while (a < b && EDGE.includes(s[a])) a++; while (b > a && EDGE.includes(s[b - 1])) b--; return s.slice(a, b); };

const REF = /(?<![\d.])\d+(?:\.\d+){2,}(?![\d.])|(?<![\d.])\d+\.\d+(?=\s*(?:에|의|부터|까지|및|,|\)))|제\s*\d+\s*조(?:\s*의\s*\d+)?(?:\s*제\s*\d+\s*항)?(?:\s*제\s*\d+\s*호)?|별\s*표\s*\d+(?:\s*의\s*\d+)?|[「｢][^」｣\n]{2,60}[」｣]/g;
const refs = t => new Set([...String(t ?? '').matchAll(REF)].map(m => m[0].replace(/\s+/g, '')));
function citationChanges(changes) {
  const found = [];
  for (const c of changes || []) {
    const before = refs(c.before), after = refs(c.after);
    if (before.size && after.size && !(before.size === after.size && [...before].every(x => after.has(x)))) {
      const b = [...before].filter(x => !after.has(x)).sort(), a = [...after].filter(x => !before.has(x)).sort();
      found.push([b.length ? b : [...before].sort(), a.length ? a : [...after].sort()]);
    }
  }
  return found;
}
const STD = /(?<![A-Za-z])(?:KS\s?[A-Z](?:\s?(?:ISO\/IEC|ISO|IEC|EN))?|ISO\/IEC|ISO|IEC|EN|JIS\s?[A-Z]?|ASTM\s?[A-Z]?|ANSI(?:\/[A-Z]+)?|UL|NFPA|IEEE|BS\s?EN|DIN\s?EN|DIN)\s?\d+(?:[-‐.]\d+)*(?::\d{4})?/g;
function standards(text) {
  const found = [];
  for (const m of String(text ?? '').matchAll(STD)) {
    const key = m[0].replace(/\s+/g, ' ').trim().replace(/:\d{4}$/, '');
    if (!found.includes(key)) found.push(key);
  }
  return found;
}
function standardSwap(oldText, newText) {
  const before = standards(oldText), after = standards(newText);
  const removed = before.filter(s => !after.includes(s)), added = after.filter(s => !before.includes(s));
  return removed.length && added.length ? [removed, added] : null;
}
const standardHoldReason = ([removed, added]) =>
  `판단 보류 사유: 인용 기술표준이 ${removed.map(s => `「${s}」`).join(', ')}에서 ${added.map(s => `「${s}」`).join(', ')}(으)로 바뀌었습니다. 신구 표준의 요구사항 전문을 확인하지 못해 요구 수준이 강화·완화·동일한지 판단할 수 없습니다. 표준 변경 내용(신구 표준 대비표, 개정 사유서, 표준 원문 등)의 확인이 필요합니다.`;
function holdReason(citedChanges, errorFixes) {
  const changed = citedChanges.map(([b, a]) => b.join(', ') + ' → ' + a.join(', ')).join('; ');
  if (errorFixes.length) {
    const fixes = errorFixes.map(c => `${c.before_ref || ''} → ${c.after_ref || ''}`).join('; ');
    return `판단 보류 사유: AI는 인용 변경(${fixes})을 단순 인용 오류 정정으로 보았으나, 단순 오류 정정은 자동으로 규제심사 비대상 처리하지 않고 판단 보류합니다. 담당자가 두 인용 대상의 원문을 대조해 결정해 주세요.`;
  }
  return `판단 보류 사유: 인용 변경${changed ? '(' + changed + ')' : ''}이 단순 인용 오류 정정(규제심사 비대상)인지, 다른 조항을 적용하도록 바꾼 것(바뀐 조항의 요건에 따라 신설·강화 가능)인지 AI가 원문과 문맥으로 확정하지 못했습니다. 담당자가 두 인용 대상의 원문을 대조해 결정해 주세요.`;
}

// Replaces English input-field names the model may write in Korean text (with a matching particle).
const FIELD_NAMES = [
  [String.raw`whole_document(?:\.articles)?(?:\[[^\]]*\])?(?:\.(?:current|proposed))?`, '신구조문대비표'],
  [String.raw`change_report(?:\.changes)?(?:\[[^\]]*\])?`, '변경 부분 목록'],
  ['provision_text', '조문'], ['current_text_source', '현행 출처'], [String.raw`same_law_articles(?:\[[^\]]*\])?`, '같은 법 관련 조문'],
  ['proposed_text_as_written', '개정안'], ['proposed_text(?:_restored)?', '개정안'], ['current_text(?:_for_reference)?', '현행'],
  [String.raw`law_documents(?:\[[^\]]*\])?`, '조회 법령'], ['official_texts', '조회 법령'], ['marked_changes', '변경 표시'],
  ['not_comparable', '비교 불가'], ['related_context', '관련 맥락'], ['context_findings', '문서 맥락'], ['missing_context', '확인 필요 원문'],
  ['article_id', '조문 번호'], ['change_type', '변경 유형'], ['reference_fix', '인용·체계 정비'],
  ['(?<![A-Za-z_])documents(?![A-Za-z_])', '판단기준서'],
  ['(?<![A-Za-z_])proposed(?![A-Za-z_])', '개정안'], ['(?<![A-Za-z_])current(?![A-Za-z_])', '현행'],
];
const HUMANIZE_KEEP = new Set(['before', 'after', 'quote', 'record_id', 'section', 'kind', 'direction', 'change_type', 'is_regulation']);
const PARTICLE = '(?:(와|과|를|을|는|은|가|이|으로|로)(?![가-힣]))?';
const PARTICLE_PAIRS = { 와: ['와', '과'], 과: ['와', '과'], 를: ['를', '을'], 을: ['를', '을'], 는: ['는', '은'], 은: ['는', '은'], 가: ['가', '이'], 이: ['가', '이'], 로: ['로', '으로'], 으로: ['로', '으로'] };
function particle(label, p) {
  if (!p) return '';
  const last = label.charCodeAt(label.length - 1) - 0xAC00;
  const final = last >= 0 && last < 11172 ? last % 28 : 0;
  const [plain, afterConsonant] = PARTICLE_PAIRS[p];
  if (p === '로' || p === '으로') return final === 0 || final === 8 ? plain : afterConsonant;
  return final ? afterConsonant : plain;
}
function humanize(value, key) {
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    // Quotes and enum values are left exactly as they are.
    return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, HUMANIZE_KEEP.has(k) ? v : humanize(v, k)]));
  }
  if (Array.isArray(value)) return value.map(v => humanize(v, key));
  if (typeof value === 'string') {
    for (const [pattern, label] of FIELD_NAMES) {
      value = value.replace(new RegExp('(' + pattern + ')' + PARTICLE, 'g'), (m, _name, p) => label + particle(label, p));
    }
  }
  return value;
}

// ---------- inputs ----------
const CRITERIA_DOCS = [{ record_id: CRITERIA.record_id, source_file: CRITERIA.source_file, text: CRITERIA.text }];
const CRITERIA_TEXT = { [CRITERIA.record_id]: CRITERIA.text };

function wholeDocument(item, rows, limit = 150000) {
  const focus = [String(item.article_id || ''), squash(item.old_text), squash(item.new_text)].join('\u0000');
  const list = rows && rows.length ? rows : [item];
  const entries = list.map(r => ({
    article_id: r.article_id || '', article_title: r.article_title || '',
    is_focus_article: [String(r.article_id || ''), squash(r.old_text), squash(r.new_text)].join('\u0000') === focus,
    current: String(r.old_text || ''), proposed: String(r.new_text || ''),
  }));
  const total = entries.reduce((n, e) => n + e.current.length + e.proposed.length, 0);
  if (total > limit) {
    const share = Math.max(600, Math.floor(limit / Math.max(1, entries.length)));
    for (const e of entries) if (!e.is_focus_article) for (const side of ['current', 'proposed']) {
      if (e[side].length > share / 2) e[side] = e[side].slice(0, Math.floor(share / 2)) + ' …(이하 생략)';
    }
  }
  return { law_name: item.law_name || '', row_count: entries.length, shortened: total > limit, articles: entries };
}

function writtenFragments(oldText, newText, marked) {
  const oldSq = squash(oldText), found = [];
  const pieces = String(newText || '').split('\n').flatMap(line => line.split(PLACEHOLDER_G));
  for (const piece of [...pieces, ...((marked && marked.proposed) || [])]) {
    const sq = stripEdge(squash(piece));
    if (sq.length >= 2 && !oldSq.includes(sq) && !OMITTED.test(piece) && !found.includes(sq)) found.push(sq);
  }
  return found;
}
function covered(fragment, report) {
  for (const c of report.changes || []) {
    const after = stripEdge(squash(c.after));
    if (after && (after.includes(fragment) || fragment.includes(after))) return true;
  }
  return [...(report.uncertain || []), ...(report.not_comparable || [])].some(u => squash(u).includes(fragment));
}
function checkDiff(oldText, newText, report, fragments) {
  const problems = [];
  for (const c of report.changes || []) {
    const { kind } = c, before = c.before || '', after = c.after || '';
    if (before && !contains(oldText, before)) problems.push('changes.before는 현행 칸 원문의 연속 구절을 한 글자도 바꾸지 말고 복사하라: ' + before.slice(0, 40));
    if (after && (PLACEHOLDER.test(after) || !contains(newText, after))) problems.push('changes.after는 개정안 칸에 실제로 적힌 연속 구절만 복사하라(줄표 제외): ' + after.slice(0, 40));
    if (kind === 'added' && !after) problems.push('added 변경은 after에 새로 생긴 구절을 적어라.');
    if (kind === 'deleted' && !before) problems.push('deleted 변경은 before에 없어진 현행 구절을 적어라.');
    if (['modified', 'merged', 'split'].includes(kind) && !(before && after)) problems.push(kind + ' 변경은 before(현행 구절)와 after(개정안 구절)를 모두 적어라: ' + (before || after).slice(0, 40));
  }
  const missing = fragments.filter(f => !covered(f, report));
  if (missing.length) problems.push('개정안 칸에 적힌 다음 구절이 changes 어디에도 없다. 바뀐 부분이면 changes에 적고, 현행의 어느 구절을 대신하는지 정할 수 없으면 uncertain에 그 구절을 넣어 이유를 적어라: ' + missing.slice(0, 6).map(f => `「${f.slice(0, 40)}」`).join(' / '));
  return problems;
}
function sanitizeDiff(oldText, newText, report, fragments) {
  const out = { ...report };
  out.changes = (report.changes || []).filter(c => (!c.before || contains(oldText, c.before))
    && (!c.after || (!PLACEHOLDER.test(c.after) && contains(newText, c.after))) && (c.before || c.after));
  out.uncertain = [...(report.uncertain || []), ...fragments.filter(f => !covered(f, out)).map(f => `개정안에 적힌 「${f}」이(가) 현행의 어느 부분을 바꾼 것인지 확인하지 못했습니다.`)];
  return out;
}

// ---------- the item ----------
// item: { law_name, article_id, article_title, old_text, new_text, mode: 'amendment' | 'regulation_only' | 'proposed_only' }
export function normalizeItem(raw) {
  const s = v => String(v ?? '').slice(0, 60000);
  const item = { law_name: s(raw?.law_name).trim(), article_id: s(raw?.article_id).trim(), article_title: s(raw?.article_title).trim(),
    old_text: s(raw?.old_text).trim(), new_text: s(raw?.new_text).trim(), mode: raw?.mode };
  if (!['amendment', 'regulation_only', 'proposed_only'].includes(item.mode)) item.mode = item.old_text && item.new_text ? 'amendment' : 'regulation_only';
  if (item.mode === 'regulation_only') item.old_text = item.new_text = item.new_text || item.old_text;
  // Spans marked in color in the source HWPX (변경 표시); only kept when they really occur in that column.
  const spans = (list, source) => (Array.isArray(list) ? list : []).map(x => s(x).trim().slice(0, 2000)).filter(x => x && contains(source, x)).slice(0, 60);
  const current = spans(raw?.marked?.current, item.old_text), proposed = spans(raw?.marked?.proposed, item.new_text);
  item.marked = item.mode === 'amendment' && (current.length || proposed.length)
    ? Object.fromEntries([['current', current], ['proposed', proposed]].filter(([, v]) => v.length)) : null;
  if (!item.old_text && !item.new_text) throw new Error('조문 내용이 비어 있습니다.');
  return item;
}

export async function runDiff(conn, item, rows) {
  if (item.mode !== 'amendment') return { changes: [], not_comparable: [], uncertain: [] };
  const oldText = item.old_text, newText = item.new_text;
  const fragments = writtenFragments(oldText, newText, item.marked);
  const article = { law_name: item.law_name, article_id: item.article_id, article_title: item.article_title };
  const diff = await callModel(conn, DIFF_SYSTEM, {
    article: { ...article, current_text: oldText || '(현행 없음)', proposed_text_as_written: newText || '(개정안 없음)',
      marked_changes: item.marked || '원문에 변경 표시 없음. 현행과 개정안을 직접 비교하라.' },
    whole_document: wholeDocument(item, rows),
  }, DIFF_SCHEMA, 'ChangeReport', a => checkDiff(oldText, newText, a, fragments), a => sanitizeDiff(oldText, newText, a, fragments));
  return humanize(diff);
}

export async function runReview(conn, item, rows, diff, sameLaw) {
  const regulationOnly = item.mode === 'regulation_only', proposedOnly = item.mode === 'proposed_only', alone = regulationOnly || proposedOnly;
  const oldText = alone && proposedOnly ? '' : item.old_text, newText = item.new_text;
  diff = alone ? { changes: [], not_comparable: [], uncertain: [] } : (diff || { changes: [], not_comparable: [], uncertain: [] });
  const article = { law_name: item.law_name, article_id: item.article_id, article_title: item.article_title };
  const whole = wholeDocument(item, rows);
  const same = (sameLaw || []).filter(a => a && typeof a === 'object').slice(0, 12)
    .map(a => ({ article_id: String(a.article_id || ''), article_title: String(a.article_title || ''), text: String(a.text || '').slice(0, 6000) }));
  const related = {};
  if (same.length) related.same_law_articles = same;
  const contextSources = [oldText, newText, ...whole.articles.flatMap(e => [e.current, e.proposed]), ...same.map(a => a.text)];
  const targetSources = whole.articles.flatMap(e => [e.current, e.proposed]);
  const swap = standardSwap(oldText, newText);
  const cited = citationChanges(diff.changes);
  const criteriaIds = new Set(Object.keys(CRITERIA_TEXT));

  const targetQuote = q => !!squash(q) && targetSources.some(s => contains(s, q)) && !contains(oldText, q) && !contains(newText, q);
  function checkProblems(c) {
    const target = c.before_target, conclusion = c.conclusion;
    if (!(CHECK_ALLOWED[target] || []).includes(conclusion))
      return `citation_checks의 before_target(${target})과 conclusion(${conclusion})이 맞지 않는다. absent·unrelated는 citation_error_fix, same_content는 renumbering, different_content는 different_provision, 확정할 수 없으면 cannot_tell이다.`;
    if (target === 'absent' && conclusion === 'citation_error_fix' && !/인용된 항목 [\d.]+은\(는\) 존재하지 않습니다/.test(String(c.before_evidence || '')))
      return 'before_target이 absent이면 before_evidence에 조회 법령의 확정 안내("…인용된 항목 …은(는) 존재하지 않습니다.")를 그대로 복사하라. 조회 법령이 없으면 unknown과 cannot_tell로 하라.';
    if (conclusion === 'citation_error_fix' || conclusion === 'renumbering') {
      if (!targetQuote(c.before_evidence) || !targetQuote(c.after_evidence))
        return 'citation_checks의 before_evidence·after_evidence는 현행·개정안 인용 대상의 원문을 조회 법령이나 신구조문대비표의 다른 조문에서 그대로 복사해야 한다(심사 중인 조문 자체의 문장은 근거가 아니다). 원문이 없으면 cannot_tell로 하라: ' + String(c.after_evidence).slice(0, 40);
      const subject = String(c.shared_subject || '').replace(/[‘’“”'"「」『』]/g, '').trim();
      if (squash(subject).length < 2 || !contains(c.after_evidence, subject) || !(contains(oldText, subject) || contains(newText, subject))
        || (conclusion === 'renumbering' && !contains(c.before_evidence, subject)))
        return 'citation_checks의 shared_subject는 이 조문 원문과 개정안 인용 대상 원문(after_evidence)에 그대로 나오는 대상 이름이어야 한다. 같은 대상임을 원문으로 보일 수 없으면 cannot_tell로 하라: ' + subject.slice(0, 30);
    }
    return '';
  }
  const citationProblem = c => (!c.section || c.section.length > 180) ? 'criteria_citations의 section 길이·형식이 맞지 않는다(section은 비우지 않는다).'
    : (String(c.quote || '').length < 10 || String(c.quote || '').length > 700 || String(c.application || '').length < 10 || String(c.application || '').length > 700)
      ? 'criteria_citations의 quote, application 길이·형식이 맞지 않는다(quote·application은 10~700자, section은 비우지 않는다).' : '';
  function checkReview(answer) {
    const problems = [];
    const checks = answer.citation_checks || [];
    if (cited.length && !checks.length && answer.direction !== 'unclear')
      problems.push('변경 부분에서 인용 번호가 바뀌었다(' + cited.map(([b, a]) => b.join(', ') + ' → ' + a.join(', ')).join('; ') + '). citation_checks에 각각 현행·개정안 인용 대상을 읽고 판단을 써라. 확정할 수 없으면 cannot_tell과 unclear로 둔다.');
    problems.push(...checks.map(checkProblems).filter(Boolean));
    const conclusions = new Set(checks.map(c => c.conclusion));
    if (conclusions.has('cannot_tell') && answer.direction !== 'unclear') problems.push('citation_checks에 cannot_tell이 있으면 direction과 change_type을 unclear로 둔다.');
    if (conclusions.has('different_provision') && ['reference_fix', 'wording'].includes(answer.change_type))
      problems.push('다른 조항을 적용하도록 인용을 바꾼 것(different_provision)은 인용 오류 정정이 아니다. 두 조항의 요건을 비교해 강화·완화로 판정하고, 비교할 수 없으면 unclear로 둔다.');
    if (answer.change_type === 'reference_fix' && cited.length && !(checks.length && [...conclusions].every(c => c === 'citation_error_fix' || c === 'renumbering')))
      problems.push('reference_fix는 바뀐 인용이 모두 citation_error_fix 또는 renumbering일 때만 쓴다.');
    if (swap && !alone && answer.direction !== 'unclear')
      problems.push(`인용 기술표준이 바뀌었다(${swap[0].join(', ')} → ${swap[1].join(', ')}). 신구 표준의 요구사항 원문이 없으므로 direction과 change_type을 unclear로 두고 missing_context에 표준 비교가 필요하다고 적어라.`);
    if (DIRECTION_OF[answer.change_type] !== answer.direction)
      problems.push('change_type과 direction이 맞지 않는다. new/strengthened는 strengthen, relaxed/abolished는 relax, reference_fix/wording은 none, unclear는 unclear이다.');
    for (const f of answer.context_findings || []) if (!contextSources.some(s => contains(s, f.quote)))
      problems.push('context_findings.quote는 current_text·proposed_text_as_written·whole_document 원문의 연속 구절을 그대로 복사하라: ' + String(f.quote).slice(0, 40));
    const proven = checks.filter(c => ['citation_error_fix', 'renumbering'].includes(c.conclusion) && !checkProblems(c));
    if (answer.change_type === 'reference_fix' && !(answer.context_findings || []).length && !proven.length)
      problems.push('reference_fix로 판정하려면 인용 대상의 내용이 같다는 것을 보여 주는 원문을 context_findings에 인용하라. 그 원문이 제공 자료에 없으면 unclear로 판정하라.');
    if (answer.direction === 'unclear' && !(answer.missing_context || []).length) problems.push('unclear로 판정했으면 판단에 필요한 원문을 missing_context에 구체적으로 적어라.');
    for (const c of answer.criteria_citations || []) {
      if (!criteriaIds.has(c.record_id)) problems.push('criteria_citations.record_id는 documents의 record_id만 쓴다.');
      else if (!contains(CRITERIA_TEXT[c.record_id], c.quote)) problems.push('criteria_citations.quote는 판단기준서 원문을 그대로 복사하라: ' + String(c.quote).slice(0, 40));
      else { const p = citationProblem(c); if (p) problems.push(p); }
    }
    if ((answer.law_citations || []).length) problems.push('law_citations.record_id는 law_documents의 record_id만 쓴다. 없으면 빈 배열로 둔다.');
    if (['yes', 'no'].includes(answer.is_regulation) && !(answer.criteria_citations || []).length && !answer._sanitized)
      problems.push('결론에 적용한 판단기준서 문장을 criteria_citations에 하나 이상 인용하라.');
    return problems;
  }
  function sanitizeReview(answer) {
    answer = { ...answer, _sanitized: true };
    answer.context_findings = (answer.context_findings || []).filter(f => contextSources.some(s => contains(s, f.quote)));
    answer.citation_checks = (answer.citation_checks || []).filter(c => !checkProblems(c));
    const conclusions = new Set(answer.citation_checks.map(c => c.conclusion));
    const unclear = why => { answer.direction = 'unclear'; answer.change_type = 'unclear'; if (why) answer.missing_context = [...(answer.missing_context || []), why]; };
    if (answer.change_type === 'reference_fix' && !answer.context_findings.length && !conclusions.has('citation_error_fix') && !conclusions.has('renumbering'))
      unclear('인용 대상 내용이 같다는 원문 근거를 확인하지 못했습니다.');
    const unprovenFix = answer.change_type === 'reference_fix' && cited.length && !(answer.citation_checks.length && [...conclusions].every(c => c === 'citation_error_fix' || c === 'renumbering'));
    if (unprovenFix || conclusions.has('cannot_tell') || (conclusions.has('different_provision') && ['reference_fix', 'wording'].includes(answer.change_type)) || (cited.length && !answer.citation_checks.length))
      unclear('바뀐 인용이 단순 인용 오류 정정인지 다른 조항의 적용인지 원문으로 확정하지 못했습니다.');
    if (swap && !alone && answer.direction !== 'unclear') unclear();
    if (DIRECTION_OF[answer.change_type] !== answer.direction) unclear();
    if (answer.direction === 'unclear' && !(answer.missing_context || []).length) answer.missing_context = ['변경 방향을 확정할 원문을 확인하지 못했습니다.'];
    answer.criteria_citations = (answer.criteria_citations || []).filter(c => criteriaIds.has(c.record_id) && contains(CRITERIA_TEXT[c.record_id], c.quote) && !citationProblem(c));
    answer.law_citations = [];
    answer.missing_information = [...(answer.missing_information || []), '일부 인용이 원문과 일치하지 않아 제외했습니다. 담당자 확인이 필요합니다.'];
    return answer;
  }

  const shared = { documents: CRITERIA_DOCS, law_documents: [], law_lookup: {}, related_context: related };
  const input = alone
    ? { article, provision_text: newText || oldText, ...shared }
    : { article, change_report: { changes: diff.changes, not_comparable: diff.not_comparable, uncertain: diff.uncertain },
        current_text: oldText || '(현행 없음)', proposed_text_as_written: newText || '(개정안 없음)', marked_changes: item.marked || '원문에 변경 표시 없음', whole_document: whole, ...shared };
  const note = (regulationOnly ? REGULATION_ONLY_NOTE : proposedOnly ? PROPOSED_ONLY_NOTE : '') + (same.length ? SAME_LAW_NOTE : '');
  let review = await callModel(conn, REGULATION_SYSTEM + note, input, REGULATION_SCHEMA, 'RegulationReview', checkReview, sanitizeReview);
  review = humanize(review);
  return combine(item, diff, review, { alone, regulationOnly, proposedOnly, swap, cited });
}

// Deterministic final labels (same rules as the app, without the classifier step).
function combine(item, diff, review, { alone, regulationOnly, proposedOnly, swap, cited }) {
  let errorFixes = (review.citation_checks || []).filter(c => c.conclusion === 'citation_error_fix');
  if (errorFixes.length && review.direction === 'none') review = { ...review, direction: 'unclear', change_type: 'unclear' };
  else errorFixes = [];
  if (alone) { review = { ...review, direction: 'none', change_type: 'wording', citation_checks: [] }; errorFixes = []; }
  const direction = review.direction, isRegulation = review.is_regulation;
  let changeType = { new: 'new', strengthened: 'strengthened', relaxed: 'relaxed', abolished: 'abolished', reference_fix: 'editorial', wording: 'editorial', unclear: 'uncertain' }[review.change_type];
  if (direction === 'relax' && isRegulation === 'no') changeType = 'abolished';
  else if (direction === 'relax' && isRegulation === 'yes' && changeType === 'abolished') changeType = 'relaxed';
  let scope;
  if (direction === 'unclear') scope = isRegulation === 'no' ? 'non_target' : 'uncertain';
  else if (isRegulation === 'uncertain') scope = direction === 'strengthen' ? 'uncertain' : 'non_target';
  else scope = direction === 'strengthen' && isRegulation === 'yes' ? 'target' : 'non_target';
  const subtype = SUBTYPE_LABELS[review.change_type] || '';
  let directionLabel = DIRECTION_LABELS[direction] + (subtype ? '(' + subtype + ')' : '');
  let verdict = {
    'strengthen|yes': '규제 신설·강화 → 규제심사 대상', 'strengthen|no': '신설·강화이나 행정규제 미해당',
    'relax|yes': '완화 후에도 규제 유지', 'relax|no': '폐지·완화로 규제 미해당',
    'none|yes': '실질 변경 없음(규제 조문)', 'none|no': '실질 변경 없음(비규제 조문)',
    'unclear|yes': '변경 방향 확인 필요(규제 조문)', 'unclear|no': '변경 방향 확인 필요(비규제 조문)',
  }[direction + '|' + isRegulation] || '규제 여부 판단 보류';
  if (regulationOnly) {
    changeType = 'not_applicable';
    scope = { yes: 'target', no: 'non_target' }[isRegulation] || 'uncertain';
    directionLabel = '개정 아닌 조문 자체 판단';
    verdict = { yes: '행정규제 해당', no: '행정규제 미해당' }[isRegulation] || '규제 여부 판단 보류';
  }
  const omitted = proposedOnly && PLACEHOLDER.test(item.new_text);
  if (proposedOnly) {
    changeType = 'not_applicable';
    scope = isRegulation === 'no' && !omitted ? 'non_target' : 'uncertain';
    directionLabel = '현행 미확인 · 개정안만 판단';
    verdict = scope === 'non_target' ? '개정안 행정규제 미해당 → 변경 방향과 관계없이 규제심사 비대상' : '판단 보류(현행 확인 필요)';
  }
  const typeEligible = regulationOnly ? isRegulation === 'no' : scope === 'non_target';
  let nonTargetType = Number.parseInt(review.non_target_type, 10) || 0;
  if (!typeEligible || !NON_TARGET_TYPES[nonTargetType]) nonTargetType = 0;
  const nonTargetWhy = nonTargetType ? String(review.non_target_type_reason || '').trim() : '';

  const quoted = t => t ? '「' + t + '」' : '(없음)';
  const checks = review.citation_checks || [];
  const changeLines = [
    ...(diff.changes || []).map(c => `- [${DIFF_KINDS[c.kind] || '변경'}] ${c.location || ''}: ${quoted(c.before)} → ${quoted(c.after)}${c.reading ? ' · ' + c.reading : ''}`),
    ...checks.map(c => `- [인용 확인] ${c.before_ref || ''} → ${c.after_ref || ''}: 현행 인용 대상 ${CITATION_TARGET_LABELS[c.before_target] || ''} · ${CITATION_CONCLUSION_LABELS[c.conclusion] || ''}${c.reason ? ' · ' + c.reason : ''}`),
    ...(review.context_findings || []).filter(f => f.meaning).map(f => `- [문서 맥락] ${f.location || ''}: ${f.meaning}`),
  ];
  let missing = [
    ...(review.missing_context || []).filter(m => String(m).trim()).map(m => '[변경유형 판단에 필요한 원문] ' + m),
    ...(diff.uncertain || []).filter(u => String(u).trim()).map(u => '[변경 부분 확인 필요] ' + String(u).slice(0, 300)),
    ...(diff.not_comparable || []).filter(u => String(u).trim()).map(u => '[현행 칸도 생략되어 비교 불가] ' + String(u).slice(0, 300)),
  ];
  const settled = checks.length > 0 && !errorFixes.length && checks.every(c => c.conclusion !== 'cannot_tell');
  let hold = direction === 'unclear' && (cited.length || errorFixes.length) && !settled ? holdReason(cited, errorFixes) : '';
  const holdKinds = [];
  if (hold) {
    holdKinds.push('citation_change');
    directionLabel = '변경 방향 확인 필요 · 담당자 결정';
    missing = ['[담당자 결정 필요] 인용 오류 정정(규제심사 비대상)인지 다른 조항 적용(바뀐 조항 요건에 따라 신설·강화 가능)인지 결정해 주세요.', ...missing];
  }
  if (swap && !alone && direction === 'unclear') {
    holdKinds.push('standard_change');
    hold = (hold ? hold + '\n' : '') + standardHoldReason(swap);
    directionLabel = '판단 보류 · 표준 변경 내용 확인 필요';
    verdict = '판단 보류(표준 변경 내용 확인 필요)';
    missing = [`[표준 변경 내용 확인 필요] ${swap[0].join(', ')} → ${swap[1].join(', ')}: 신구 표준의 요구사항(시험 항목·기준값·적용 범위)을 비교해 강화·완화·동일 여부를 확인해 주세요.`, ...missing];
  }
  if (proposedOnly && scope === 'uncertain') {
    let why = { yes: '개정안은 행정규제에 해당하므로 신설·강화(규제심사 대상)인지 완화·유지인지 현행과 비교해야 합니다.',
      no: '개정안에 줄표나 "(현행과 같음)"으로 생략된 부분이 있어 현행 없이는 조문 전체를 알 수 없습니다.' }[isRegulation] || '개정안만으로는 행정규제 해당 여부도 확정하지 못했습니다.';
    if (omitted && isRegulation !== 'no') why += ' 개정안에 생략된 부분도 있습니다.';
    holdKinds.push('current_text_missing');
    hold = (hold ? hold + '\n' : '') + `판단 보류 사유: 현행 조문이 입력되지 않았습니다. ${why} 담당자가 현행 조문을 확인해 주세요.`;
    directionLabel = '판단 보류 · 현행 확인 필요';
    missing = [`[변경유형 판단에 필요한 원문] 현행 ${item.law_name} ${item.article_id}`.trim(), ...missing];
  }
  return {
    workflow_version: WORKFLOW_VERSION,
    input_mode: item.mode,
    is_regulation: isRegulation, direction, direction_label: directionLabel, change_type: changeType, change_subtype: review.change_type,
    review_scope: scope, verdict, hold_reason: hold, hold_kinds: holdKinds,
    non_target_type: nonTargetType, non_target_type_label: NON_TARGET_TYPES[nonTargetType] || '', non_target_type_reason: nonTargetWhy,
    obligation_target: review.obligation_target || '', before_obligation: review.before_obligation || '', after_obligation: review.after_obligation || '',
    citizen_effect: review.citizen_effect || '', exclusion: review.exclusion || '',
    change_reason: review.change_reason || '', change_lines: changeLines,
    regulation_reason: review.regulation_reason || '',
    elements: review.elements || {}, criteria_citations: review.criteria_citations || [],
    law_context_analysis: review.law_context_analysis || '',
    missing_information: [...missing, ...(review.missing_information || [])],
    change_report: diff, marked_changes: item.marked,
    deleted_article: DELETED.test(item.new_text || item.old_text),
  };
}
