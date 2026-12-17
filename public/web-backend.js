// Web stand-in for the LawJudge desktop app's local server. The original screen (index.html, app.js, style.css from
// LawJudge_0.1/LawJudge/_internal/local_app/web) calls /api/config, /api/upload, /api/jobs/… on its own PC. Here those
// calls are answered in the browser: files are read here (hwpx.js; Excel arrives as CSV from app.js), each article
// goes to the Vercel function /api/review for the AI review (no BERT classifier), and results are stored in this
// browser (IndexedDB) in the same record format the screen renders.
(() => {
  'use strict';
  // Every visit starts at the password page: the one-visit entry ticket is used up as soon as this page opens,
  // and a page brought back from the browser's back/forward cache is reloaded so it goes through the password again.
  document.cookie = 'lj_ticket=; Max-Age=0; Path=/; SameSite=Strict' + (location.protocol === 'https:' ? '; Secure' : '');
  window.addEventListener('pageshow', event => { if (event.persisted) location.reload(); });
  const realFetch = window.fetch.bind(window);
  const SERVER = '/api/review';
  const PROVIDERS = {
    bizrouter: { label: '비즈라우터', model: 'openai/gpt-6-luna' },
    openai: { label: 'OpenAI', model: 'gpt-6-luna' },
  };
  // Articles reviewed at once, across all files (one shared pool). Each runs its own diff → review requests;
  // busy replies (429) are waited out server-side.
  const CONCURRENCY = 10;
  const CRITERIA_FILE = '참고1_행정규제 판단기준.hwp';
  const DISCLAIMER = 'AI 사전검토 참고 의견이며 최종 판단은 법무담당관실 및 관계기관의 검토가 필요함';

  // ---------- settings (API keys stay in this browser) ----------
  const store = window.localStorage;
  const mode = () => (PROVIDERS[store.getItem('lawjudge.web.mode')] ? store.getItem('lawjudge.web.mode') : 'bizrouter');
  const keyOf = m => store.getItem('lawjudge.web.key.' + m) || '';
  // Connections whose key is stored on the server: nothing to type, and no key is kept in this browser.
  let stored = {};
  const storedReady = realFetch(SERVER, { method: 'GET', cache: 'no-store' }).then(r => r.ok ? r.json() : {}).then(d => {
    stored = d.stored || {};
    for (const m of Object.keys(stored)) if (stored[m]) store.removeItem('lawjudge.web.key.' + m);
  }).catch(() => {});
  const hasKey = m => !!stored[m] || !!keyOf(m);
  function config(current) {
    const m = mode(), p = PROVIDERS[m], configured = hasKey(m);
    return {
      ai_provider: { mode: m, label: p.label, model: p.model, key_configured: configured, server_key: !!stored[m], active: true,
        keys: { bizrouter: hasKey('bizrouter'), openai: hasKey('openai') },
        providers: Object.entries(PROVIDERS).map(([k, v]) => ({ mode: k, label: v.label, model: v.model })) },
      law_api: { configured: false, enabled: false },
      consent: true, model_configured: true, model: p.model.replace(/^openai\//, ''),
      features: { annex_pdf: true }, current: current || null,
    };
  }

  // ---------- saved runs (IndexedDB) ----------
  // Results live only for this visit: a new visit (or reload) clears the previous ones and starts at 문서 준비.
  // They are kept in IndexedDB during the visit so the screen can show and export them.
  store.removeItem('lawjudge.web.lastRun');
  const db = new Promise((resolve, reject) => {
    const open = indexedDB.open('lawjudge-web', 1);
    open.onupgradeneeded = () => open.result.createObjectStore('runs', { keyPath: 'run_id' });
    open.onsuccess = () => {
      const clear = open.result.transaction('runs', 'readwrite');
      clear.objectStore('runs').clear();
      clear.oncomplete = () => resolve(open.result);
      clear.onerror = () => reject(clear.error);
    };
    open.onerror = () => reject(open.error);
  });
  async function tx(kind, fn) {
    const d = await db;
    return new Promise((resolve, reject) => {
      const t = d.transaction('runs', kind), request = fn(t.objectStore('runs'));
      t.oncomplete = () => resolve(request && request.result);
      t.onerror = () => reject(t.error);
    });
  }
  const saveRun = async run => { await tx('readwrite', s => s.put(run)); store.setItem('lawjudge.web.lastRun', run.run_id); return run; };
  const loadRun = id => tx('readonly', s => s.get(id));

  // ---------- jobs (the screen polls /api/jobs/:id) ----------
  const jobs = new Map(), byOperation = new Map();
  class Fail extends Error { constructor(message, status = 400) { super(message); this.status = status; } }
  function startJob(operation, work) {
    const job = { id: crypto.randomUUID(), status: 'running', progress: { phase: 'preparing' }, value: null, message: '',
      cancelled: false, controllers: new Set(), partial: null };
    jobs.set(job.id, job);
    if (operation) byOperation.set(operation, job.id);
    Promise.resolve().then(() => work(job)).then(value => {
      if (job.cancelled) { job.status = 'cancelled'; job.value = job.partial; job.message = cancelMessage(job); }
      else { job.status = 'complete'; job.value = value; }
    }, error => {
      if (job.cancelled) { job.status = 'cancelled'; job.value = job.partial; job.message = cancelMessage(job); }
      else { job.status = 'error'; job.message = error.message || '작업을 마치지 못했습니다.'; }
    });
    return { job_id: job.id };
  }
  const cancelMessage = job => job.partial?.results?.length
    ? `작업을 중단했습니다. 완료된 조문 ${job.partial.results.length}개는 보관했습니다.` : '작업을 중단했습니다. 완료된 조문이 없습니다.';

  async function server(body, job) {
    const m = mode(), key = stored[m] ? '' : keyOf(m);
    if (!key && !stored[m]) throw new Fail(`${PROVIDERS[m].label} ${m === 'openai' ? 'API 키를' : 'API 토큰을'} 먼저 입력해 주세요.`, 401);
    const controller = new AbortController();
    job?.controllers.add(controller);
    try {
      let response;
      try {
        response = await realFetch(SERVER, { method: 'POST', signal: controller.signal,
          headers: { 'Content-Type': 'application/json', ...(key ? { Authorization: 'Bearer ' + key } : {}) }, body: JSON.stringify({ provider: m, ...body }) });
      } catch (error) {
        if (error.name === 'AbortError') throw error;
        throw new Fail('검토 서버에 연결하지 못했습니다. 인터넷 연결을 확인해 주세요.', 503);
      }
      let data = {};
      try { data = await response.json(); } catch { /* not JSON */ }
      if (!response.ok) throw new Fail(data.error || (response.status === 504 ? '검토 서버 처리 시간(5분)을 넘었습니다.' : `검토 요청이 실패했습니다 (HTTP ${response.status}).`), response.status);
      return data;
    } finally { job?.controllers.delete(controller); }
  }

  // ---------- inputs ----------
  const squash = t => String(t ?? '').replace(/\s+/g, '');
  const BOUNDARY = /^\s*(제\s*\d+\s*조(?:\s*의\s*\d+)?)/;
  function parseCsv(text) {
    text = text.replace(/^﻿/, '');
    const rows = []; let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (quoted) {
        if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') quoted = false;
        else cell += ch;
      } else if (ch === '"') quoted = true;
      else if (ch === ',') { row.push(cell); cell = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += ch;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(r => r.some(v => v.trim()));
  }
  // Same column names as the desktop app's CSV input (csv_input_service.py).
  const COLS = {
    text: ['조문원문', '조문내용', '조문 내용', '내용', '본문', '원문', '조문', 'text', 'content'],
    old: ['현행', '현행조문', '현행 조문', '현행규정', 'old_text', 'current_text'],
    new: ['개정안', '개정조문', '개정 조문', '개정규정', '개정안조문', '개정안 조문', 'new_text', 'proposed_text'],
    id: ['조문번호', '조문 번호', '조번호', 'article_id', '번호', '조문'],
    title: ['조문제목', '조문 제목', '제목', 'article_title'],
    law: ['법령명', '법령', '법률명', 'law_name'],
  };
  function column(header, names, exclude = []) {
    const folded = header.map(h => String(h).trim().toLowerCase());
    for (const n of names) { const i = folded.indexOf(n.toLowerCase()); if (i >= 0 && !exclude.includes(i)) return i; }
    return -1;
  }
  function csvItems(text, filename) {
    const rows = parseCsv(text);
    if (rows.length < 2) throw new Fail('CSV 파일에 데이터 행이 없습니다.');
    if (rows.length - 1 > 1000) throw new Fail(`행이 너무 많습니다(${rows.length - 1}행). 1,000행 이하로 나누어 올려 주세요.`);
    const header = rows[0], oldCol = column(header, COLS.old), newCol = column(header, COLS.new);
    const kind = oldCol >= 0 && newCol >= 0 ? 'paired' : newCol >= 0 ? 'proposed' : 'provision';
    const textCol = kind === 'provision' ? column(header, COLS.text) : -1;
    if (kind === 'provision' && textCol < 0)
      throw new Fail('엑셀에서 조문 내용 열을 찾지 못했습니다. 조문 목록이면 "조문원문" 또는 "내용", 개정안이면 "개정안", 신구 대비라면 "현행"과 "개정안"으로 열 이름을 정해 주세요. (현재 열: ' + header.join(', ').slice(0, 200) + ')');
    const used = [oldCol, newCol, textCol].filter(i => i >= 0);
    const idCol = column(header, COLS.id, used), titleCol = column(header, COLS.title, used), lawCol = column(header, COLS.law, used);
    const fallbackLaw = filename.replace(/\s*\(엑셀\)\.csv$/i, '').replace(/\.[^.]+$/, '');
    const items = [];
    rows.slice(1).forEach((row, i) => {
      const get = c => c >= 0 ? String(row[c] ?? '').trim() : '';
      let oldText, newText;
      if (kind === 'paired') { oldText = get(oldCol); newText = get(newCol); }
      else if (kind === 'proposed') { oldText = ''; newText = get(newCol); }
      else oldText = newText = get(textCol);
      if (!oldText && !newText) return;
      items.push({ law_name: get(lawCol) || fallbackLaw, article_id: get(idCol) || `${i + 2}행`, article_title: get(titleCol),
        old_text: oldText, new_text: newText, mode: kind === 'paired' ? 'amendment' : kind === 'proposed' ? 'proposed_only' : 'regulation_only',
        review: true, source: `${i + 2}행` });
    });
    if (!items.length) throw new Fail('읽을 조문이 없습니다.');
    return { items, blue_filter: null, warnings: [], mode: kind };
  }

  // ---------- one article → the screen's result record ----------
  const baseNo = id => (squash(id).match(/제(\d+)조/) || [])[1];
  const fullNo = id => (squash(id).match(/제\d+조(?:의\d+)?/) || [])[0];
  function sameLaw(item, all) {
    if (item.mode !== 'regulation_only') return [];
    const me = fullNo(item.article_id), base = baseNo(item.article_id);
    const cited = new Set([...squash(item.new_text).matchAll(/(?<![」｣])제\d+조(?:의\d+)?/g)].map(m => m[0]));
    return all.filter(o => o !== item && o.law_name === item.law_name && (
      (base && baseNo(o.article_id) === base && fullNo(o.article_id) !== me) || cited.has(fullNo(o.article_id))))
      .slice(0, 8).map(o => ({ article_id: o.article_id, article_title: o.article_title, text: o.new_text || o.old_text }));
  }
  function documentRows(item, all) {
    if (item.mode !== 'amendment') return [];
    const rows = all.filter(o => o.mode === 'amendment' && o.law_name === item.law_name)
      .map(o => ({ article_id: o.article_id, article_title: o.article_title, old_text: o.old_text, new_text: o.new_text, focus: o === item }));
    const total = rows.reduce((n, r) => n + r.old_text.length + r.new_text.length, 0);
    if (total > 150000) {
      const half = Math.floor(Math.max(600, Math.floor(150000 / rows.length)) / 2);
      for (const r of rows) if (!r.focus) for (const side of ['old_text', 'new_text']) if (r[side].length > half) r[side] = r[side].slice(0, half) + ' …(이하 생략)';
    }
    return rows.map(({ focus, ...r }) => r);
  }
  const forServer = item => ({ law_name: item.law_name, article_id: item.article_id, article_title: item.article_title,
    old_text: item.old_text, new_text: item.new_text, mode: item.mode, marked: item.marked || null });

  function documentContext(item, filename) {
    return { input_mode: item.mode, source: { file: filename, section: item.section || item.source || '', rows: item.rows || [],
      formatting: item.formatting || {}, extraction_method: 'text' } };
  }
  function baseRecord(item, filename) {
    return { law_name: item.law_name, article_id: item.article_id || 'unknown', article_title: item.article_title || '',
      old_text: item.mode === 'proposed_only' ? null : item.old_text || null, new_text: item.new_text || null,
      source_file: filename, document_context: documentContext(item, filename) };
  }
  function failedRecord(item, filename, message) {
    return { ...baseRecord(item, filename), model: 'not_connected', reason: message, is_administrative_regulation: 'uncertain',
      change_type: 'uncertain', review_scope: 'uncertain', missing_information: [], criteria_citations: [], evidence: [],
      norm_analysis: { input_mode: item.mode, workflow_version: 'web-two-agent-v1' } };
  }
  function identicalRecord(item, filename) {
    return { ...baseRecord(item, filename), model: 'none', is_administrative_regulation: 'uncertain', change_type: 'unchanged',
      review_scope: 'non_target', regulation_reason: '현행과 개정안이 같아 검토를 생략했습니다.', change_reason: '[실질 변경 없음] 현행과 개정안 동일',
      missing_information: [], criteria_citations: [], evidence: [], law_citations: [], law_sources: [], law_context_status: 'not_needed',
      assessment_basis: 'proposed_regulatory_relationship',
      norm_analysis: { input_mode: item.mode, identical_text: true, workflow_version: 'web-two-agent-v1' } };
  }
  function reviewedRecord(item, filename, res) {
    const nonTargetLine = res.non_target_type ? `\n[비대상 유형 ${res.non_target_type}] ${res.non_target_type_label}${res.non_target_type_reason ? ' · ' + res.non_target_type_reason : ''}`
      : (res.review_scope === 'non_target' && res.direction !== 'unclear' && res.input_mode !== 'regulation_only') || (res.input_mode === 'regulation_only' && res.is_regulation === 'no')
        ? '\n[비대상 유형] 국조실 판단사례 유형 중 해당 유형 없음' : '';
    const ids = [...new Set((res.criteria_citations || []).map(c => c.record_id))];
    const model = PROVIDERS[mode()].model.replace(/^openai\//, '');
    return { ...baseRecord(item, filename), model,
      is_administrative_regulation: res.is_regulation, change_type: res.change_type, review_scope: res.review_scope,
      obligation_target: res.obligation_target, citizen_effect: res.citizen_effect,
      before_obligation: res.before_obligation, after_obligation: res.after_obligation,
      change_reason: '[' + res.direction_label + '] ' + (res.hold_reason ? res.hold_reason + '\n' : '') + res.change_reason + (res.change_lines.length ? '\n' + res.change_lines.join('\n') : ''),
      regulation_reason: '[' + res.verdict + '] ' + res.regulation_reason + nonTargetLine,
      criteria_citations: (res.criteria_citations || []).map(c => ({ ...c, supports: ['regulation'], source_context: [] })),
      evidence: ids.map(id => ({ record_id: id, kind: 'criteria', source_file: CRITERIA_FILE, source_section: '행정규제 판단기준 전문', original_excerpt: '', data_date: '' })),
      law_citations: [], law_sources: [], law_context_status: 'not_configured', law_context_analysis: res.law_context_analysis || '',
      missing_information: res.missing_information || [], assessment_basis: 'proposed_regulatory_relationship',
      norm_analysis: {
        workflow_version: 'two-agent-web-v1', input_mode: res.input_mode, direction: res.direction, direction_label: res.direction_label,
        change_subtype: res.change_subtype, hold_reason: res.hold_reason, hold_kinds: res.hold_kinds, verdict: res.verdict,
        non_target_type: res.non_target_type, non_target_type_label: res.non_target_type_label, non_target_type_reason: res.non_target_type_reason,
        change_report: res.change_report, marked_changes: res.marked_changes, elements: res.elements, exclusion: res.exclusion,
        change_analysis: { direction: res.direction, change_type: res.change_subtype, change_reason: res.change_reason,
          obligation_target: res.obligation_target, before_obligation: res.before_obligation, after_obligation: res.after_obligation },
        regulation_review: { is_regulation: res.is_regulation, regulation_reason: res.regulation_reason, elements: res.elements },
        affair_analysis: { status: 'complete', assessment_basis: 'proposed_regulatory_relationship', classification_calls: res.input_mode === 'amendment' ? 2 : 1,
          facts_forwarded: true, workflow_version: 'two-agent-web-v1' },
      } };
  }

  async function reviewOne(job, item, all, filename) {
    if (item.mode === 'amendment' && item.old_text && item.new_text && squash(item.old_text) === squash(item.new_text)) return identicalRecord(item, filename);
    const rows = documentRows(item, all), sent = forServer(item);
    let diff = null, timing = [];
    if (item.mode === 'amendment') { const d = await server({ stage: 'diff', item: sent, rows }, job); diff = d.diff; if (d.timing) timing.push(d.timing); }
    if (job.cancelled) throw Object.assign(new Error('cancelled'), { name: 'AbortError' });
    const r = await server({ stage: 'review', item: sent, rows, diff, same_law: sameLaw(item, all) }, job);
    if (r.timing) timing.push(r.timing);
    const record = reviewedRecord(item, filename, r.result);
    // How long each stage took and which AI calls it made (kept in the result and the JSON export).
    record.norm_analysis.timing = timing;
    return record;
  }

  // ---------- one pool of AI work for every document ----------
  // Articles from all files share the CONCURRENCY slots, first come first served, so the next file's articles start
  // while the previous file is still waiting on its slowest article.
  const pool = { queue: [], running: 0 };
  const cancelledError = () => Object.assign(new Error('cancelled'), { name: 'AbortError' });
  function schedule(job, fn) {
    return new Promise((resolve, reject) => { pool.queue.push({ job, fn, resolve, reject }); pump(); });
  }
  function pump() {
    while (pool.running < CONCURRENCY && pool.queue.length) {
      const task = pool.queue.shift();
      if (task.job.cancelled) { task.reject(cancelledError()); continue; }
      pool.running++;
      Promise.resolve().then(task.fn).then(task.resolve, task.reject).finally(() => { pool.running--; pump(); });
    }
  }
  function dropQueued(job) {
    pool.queue = pool.queue.filter(t => { if (t.job !== job) return true; t.reject(cancelledError()); return false; });
  }

  // The screen reviews its file list one file at a time. When a batch starts it hands the whole list over
  // (WebBackend.prefetch, added by scripts/build_ui.py), so every file is read and queued at once; the screen's
  // later /api/upload for a file attaches to the work already running for it.
  const prefetched = new Map();
  function prefetch(files) {
    for (const task of prefetched.values()) cancelTask(task);
    prefetched.clear();
    const batch = [];
    for (const file of files || []) {
      if (!(file instanceof Blob)) continue;
      const job = { cancelled: false, controllers: new Set(), progress: { phase: 'preparing' }, partial: null };
      const task = { job, batch, attached: false };
      task.promise = uploadJob(job, file, file.name || '문서');
      task.promise.catch(() => {});
      batch.push(task);
      prefetched.set(file, task);
    }
  }
  function cancelTask(task) {
    const job = task.job;
    if (!task.attached) job.discard = true;   // the screen never showed this file as started: keep nothing
    job.cancelled = true;
    job.controllers.forEach(c => c.abort());
    dropQueued(job);
  }
  function attach(job, task) {
    const inner = task.job;
    task.attached = true;
    Object.defineProperty(job, 'progress', { get: () => inner.progress, set: v => { inner.progress = v; } });
    Object.defineProperty(job, 'partial', { get: () => inner.partial, set: v => { inner.partial = v; } });
    // Stopping the current file also stops the files queued behind it, as the screen marks them 중단.
    job.onCancel = () => { for (const other of task.batch) if (other === task || !other.attached) cancelTask(other); };
    return task.promise;
  }
  window.WebBackend = { prefetch };

  // Reviews the marked items of a document; the rest stay as context. Returns the saved run.
  async function reviewDocument(job, { filename, all, preprocessing, previous }) {
    const targets = all.filter(i => i.review !== false);
    if (!targets.length) throw new Fail('검토할 조문이 없습니다.');
    const total = targets.length, results = new Array(total);
    let done = 0, unavailable = 0, fatal = '';
    const runId = crypto.randomUUID();
    const amendments = targets.map(i => ({ ...baseRecord(i, filename), mode: i.mode, marked: i.marked || null, formatting: i.formatting || null }));
    const runOf = status => ({ run_id: runId, filename, created_at: new Date().toISOString(),
      results: results.filter(Boolean), amendments: amendments.filter((_, k) => results[k]),
      document_rows: all.map(i => ({ law_name: i.law_name, article_id: i.article_id, article_title: i.article_title, old_text: i.old_text, new_text: i.new_text, mode: i.mode })),
      preprocessing, previous_run_id: previous || null,
      completion: { status, total_articles: total } });
    job.progress = { phase: 'reviewing', total_articles: total, completed_articles: 0, filename,
      detail: `AI 심사관이 조문 ${total}개를 판단기준서로 검토합니다.` };
    await Promise.all(targets.map((item, k) => schedule(job, async () => {
      job.progress = { ...job.progress, article_id: item.article_id };
      try {
        results[k] = fatal ? failedRecord(item, filename, fatal) : await reviewOne(job, item, all, filename);
      } catch (error) {
        if (job.cancelled) return;
        results[k] = failedRecord(item, filename, error.message);
        unavailable++;
        // A rejected key or empty balance fails every article the same way: stop calling the AI.
        if ([400, 401, 402].includes(error.status)) fatal = error.message;
      }
      done++;
      job.progress = { ...job.progress, completed_articles: done, unavailable_articles: unavailable,
        detail: fatal ? 'AI 연결 문제로 남은 조문은 판단 보류로 표시합니다: ' + fatal : `AI 심사관이 조문을 검토하고 있습니다 (${done}/${total}).` };
      job.partial = runOf('interrupted');
    }).catch(() => {})));
    if (job.cancelled) {
      if (job.partial?.results.length && !job.discard) await saveRun(job.partial);
      return null;
    }
    job.progress = { ...job.progress, phase: 'saving', detail: '결과를 이 브라우저에 저장합니다.' };
    return saveRun(runOf('complete'));
  }

  async function uploadJob(job, blob, filename) {
    job.progress = { phase: 'extracting', filename, detail: '문서의 본문과 표를 읽고 있습니다.' };
    let doc;
    if (/\.hwpx$/i.test(filename)) {
      if (!window.HwpxReader) throw new Fail('한글 파일 읽기 도구를 불러오지 못했습니다. 새로고침해 주세요.');
      try { doc = await HwpxReader.read(await blob.arrayBuffer(), filename); }
      catch (error) { throw new Fail(error.message); }
    } else if (/\.csv$/i.test(filename)) doc = csvItems(await blob.text(), filename);
    else throw new Fail('한글(HWPX)과 엑셀(XLSX) 파일만 올릴 수 있습니다.');
    job.progress = { phase: 'aligning', filename, detail: '현행·개정안과 조문 번호를 정리하고 있습니다.' };
    const skipped = doc.items.filter(i => i.review === false).length;
    const preprocessing = { method: /\.hwpx$/i.test(filename) ? 'web-hwpx' : 'web-csv', articles: doc.items.length - skipped, warnings: doc.warnings,
      blue_filter: doc.blue_filter == null ? undefined : { applied: !!doc.blue_filter, total: doc.items.length, kept: doc.items.length - skipped, skipped } };
    return reviewDocument(job, { filename: filename.replace(/\s*\(엑셀\)\.csv$/i, '.xlsx'), all: doc.items, preprocessing });
  }

  function manualItem(body) {
    const oldText = String(body.old || '').trim(), newText = String(body.new || '').trim();
    const start = BOUNDARY.exec(newText) || BOUNDARY.exec(oldText);
    return { law_name: String(body.law_name || '').trim() || '직접 입력', article_id: start ? start[1].replace(/\s+/g, '') : '입력 조문', article_title: '',
      old_text: oldText, new_text: newText, mode: 'amendment', review: true, source: '직접 입력' };
  }

  async function realignJob(job, body) {
    const prior = await loadRun(body.run_id);
    const list = Array.isArray(body.amendments) && body.amendments.length ? body.amendments : prior?.amendments || [];
    if (!list.length) throw new Fail('다시 검토할 조문이 없습니다.');
    const source = prior?.amendments || [];
    const items = list.map(a => {
      const saved = source.find(s => s.article_id === a.article_id && squash(s.new_text) === squash(a.new_text)) || {};
      const m = saved.mode || a.document_context?.input_mode || a.norm_analysis?.input_mode || 'amendment';
      return { law_name: a.law_name || saved.law_name || '', article_id: a.article_id, article_title: a.article_title || '',
        old_text: String((m === 'proposed_only' ? '' : a.old_text) || ''), new_text: String(a.new_text || ''), mode: m, review: true,
        marked: saved.marked || null, formatting: saved.formatting || a.document_context?.source?.formatting || null,
        section: a.document_context?.source?.section, rows: a.document_context?.source?.rows };
    });
    // Context: the whole document the first time round (including articles left out by the blue filter).
    const context = (prior?.document_rows || []).filter(r => !items.some(i => i.article_id === r.article_id && squash(i.new_text) === squash(r.new_text)))
      .map(r => ({ ...r, review: false }));
    job.progress = { phase: 'aligning', filename: prior?.filename || '', detail: '조문을 다시 검토할 준비를 하고 있습니다.' };
    return reviewDocument(job, { filename: prior?.filename || '다시 검토', all: [...items, ...context], preprocessing: prior?.preprocessing, previous: body.run_id });
  }

  // ---------- downloads (same columns as the desktop app's export) ----------
  function outcome(r) {
    try { const o = reviewOutcome(r); return [o.title, o.detail || '']; } catch { return ['', '']; }
  }
  function holdChecks(r) {
    const [title] = outcome(r);
    if (!['판단 보류', '검토 필요'].includes(title)) return '';
    const items = [], seen = new Set();
    const add = (label, text) => { text = String(text || '').replace(/\s+/g, ' ').trim(); if (text && !seen.has(text)) { seen.add(text); items.push((label ? '[' + label + '] ' : '') + text); } };
    for (const line of String(r.norm_analysis?.hold_reason || '').split('\n')) add('보류 사유', line.replace(/^판단 보류 사유:\s*/, '').trim());
    const labels = { '변경유형 판단에 필요한 원문': '필요한 원문', '변경 부분 확인 필요': '변경 부분', '현행 칸도 생략되어 비교 불가': '비교 불가' };
    for (const raw of r.missing_information || []) {
      const text = String(raw || '').replace(/\s+/g, ' ').trim();
      if (!text || /^일부 인용이 원문과 일치하지 않아/.test(text)) continue;
      const m = text.match(/^\[([^\]]+)\]\s*(.*)$/);
      add(m ? labels[m[1]] || m[1] : '확인 사항', m ? m[2] : text);
    }
    if (r.model === 'not_connected' && r.reason) add('실패 사유', r.reason);
    if (!items.length) add('', 'AI 판단을 확정하지 못했습니다. 판단 사유와 원문을 대조해 주세요.');
    return items.map(i => '· ' + i).join('\n');
  }
  function sides(r) {
    const n = r.norm_analysis || {}, reason = String(n.regulation_review?.regulation_reason || '').trim();
    const reg = r.is_administrative_regulation;
    if (reg === 'no') return [[reason, n.non_target_type ? `비대상 유형 ${n.non_target_type}: ${n.non_target_type_label}` + (n.non_target_type_reason ? ` (${n.non_target_type_reason})` : '') : ''].filter(Boolean).join('\n'), ''];
    if (reg === 'yes') return ['', reason];
    return ['', ''];
  }
  const safe = v => { v = String(v ?? ''); return /^[=+\-@\t\r]/.test(v) ? "'" + v : v; };
  const HEADERS = ['법령명', '조문', '현행', '개정안', '검토 결과', '세부 판단', '담당자 확인 필요 사항', '비규제로 보는 판단', '규제로 보는 판단',
    '규제심사 대상여부 검토', '근거', '검토상태', '담당자 의견', '안내'];
  function exportRows(runs) {
    const out = [];
    for (const run of runs) for (const r of run.results || []) {
      const [title, detail] = outcome(r), [non, reg] = sides(r);
      const review = r.model === 'not_connected' ? 'AI 판단 미완료: ' + (r.reason || '') : [r.regulation_reason, r.change_reason].filter(Boolean).join('\n\n');
      const basis = (r.criteria_citations || []).map(c => `[행정규제 판단기준 ${c.section}] ${c.quote}\n→ ${c.application}`).join('\n\n');
      out.push([r.law_name, (r.article_id || '') + (r.article_title ? ' ' + r.article_title : ''), r.old_text || '', r.new_text || '', title, detail, holdChecks(r),
        non, reg, review, basis, r.model === 'not_connected' ? '판단 보류' : 'AI 사전검토', '', DISCLAIMER].map(v => safe(v).slice(0, 32000)));
    }
    return out;
  }
  function csvBlob(runs) {
    const cell = v => /[",\n\r]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
    const text = '﻿' + [HEADERS, ...exportRows(runs)].map(r => r.map(cell).join(',')).join('\r\n') + '\r\n';
    return new Blob([text], { type: 'text/csv;charset=utf-8' });
  }
  function xlsxBlob(runs) {
    const widths = HEADERS.map(h => ({ 법령명: 24, 조문: 14, '검토 결과': 16, '세부 판단': 24, '담당자 확인 필요 사항': 60, 검토상태: 14, '비규제로 보는 판단': 50, '규제로 보는 판단': 50 }[h] || 65));
    return new Blob([Xlsx.build([{ name: '규제심사 사전검토', rows: [HEADERS, ...exportRows(runs)], widths }])],
      { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  // ---------- routing ----------
  const json = (value, status = 200) => new Response(JSON.stringify(value), { status, headers: { 'Content-Type': 'application/json' } });
  const bodyOf = init => { try { return typeof init.body === 'string' ? JSON.parse(init.body) : {}; } catch { return {}; } };
  const header = (init, name) => { const h = init.headers || {}; if (h instanceof Headers) return h.get(name); const k = Object.keys(h).find(x => x.toLowerCase() === name.toLowerCase()); return k ? h[k] : null; };

  async function route(url, init) {
    const path = url.pathname, method = (init.method || 'GET').toUpperCase(), op = header(init, 'X-LawJudge-Operation');
    if (path === '/api/config') {
      await storedReady;
      const last = store.getItem('lawjudge.web.lastRun');
      return config(last ? await loadRun(last).catch(() => null) : null);
    }
    if (path === '/api/ai-provider' && method === 'POST') {
      const body = bodyOf(init);
      if (body.mode) { if (!PROVIDERS[body.mode]) throw new Fail('알 수 없는 연결 방식입니다.'); store.setItem('lawjudge.web.mode', body.mode); }
      if (body.api_key != null) {
        const key = String(body.api_key).trim();
        if (!/^[\x21-\x7e]{8,400}$/.test(key)) throw new Fail('API 키 형식이 올바르지 않습니다. 복사한 키를 그대로 붙여 넣어 주세요.');
        store.setItem('lawjudge.web.key.' + mode(), key);
      }
      return config();
    }
    if (path === '/api/ai-provider/check') {
      const m = mode();
      return startJob(null, async () => {
        try { return await server({ stage: 'check' }); }
        catch (error) {
          // A rejected key must not stay saved, or the screen would keep saying "검토 사용 중".
          if ([400, 401, 402].includes(error.status)) store.removeItem('lawjudge.web.key.' + m);
          throw error;
        }
      });
    }
    if (path.startsWith('/api/law-api')) throw new Fail('웹 버전에서는 국가법령정보센터 조회를 지원하지 않습니다.');
    if (path.startsWith('/api/jobs/')) {
      const job = jobs.get(decodeURIComponent(path.slice('/api/jobs/'.length)));
      if (!job) throw new Fail('작업을 찾지 못했습니다. 새로고침 전에 시작한 작업은 이어서 볼 수 없습니다.', 404);
      return { status: job.status, progress: job.progress, value: job.value, message: job.message };
    }
    if (path === '/api/cancel') {
      const id = byOperation.get(bodyOf(init).operation_id), job = id && jobs.get(id);
      if (job && job.status === 'running') { job.cancelled = true; job.controllers.forEach(c => c.abort()); dropQueued(job); job.onCancel?.(); }
      return { job_id: job ? job.id : null };
    }
    if (path === '/api/upload' && method === 'POST') {
      const filename = url.searchParams.get('filename') || '문서';
      const blob = init.body instanceof Blob ? init.body : new Blob([init.body || '']);
      const task = prefetched.get(init.body);
      if (task) { prefetched.delete(init.body); return startJob(op, job => attach(job, task)); }
      return startJob(op, job => uploadJob(job, blob, filename));
    }
    if (path === '/api/manual' && method === 'POST') {
      const item = manualItem(bodyOf(init));
      return startJob(op, job => reviewDocument(job, { filename: item.law_name + ' (직접 입력)', all: [item], preprocessing: { method: 'manual' } }));
    }
    if (path === '/api/realign' && method === 'POST') return startJob(op, job => realignJob(job, bodyOf(init)));
    if (path === '/api/restore' && method === 'POST') {
      const id = bodyOf(init).run_id;
      return startJob(op, async () => { const run = await loadRun(id); if (!run) throw new Fail('저장된 결과를 찾지 못했습니다.'); return run; });
    }
    if (path.startsWith('/api/runs/')) {
      const run = await loadRun(decodeURIComponent(path.slice('/api/runs/'.length)));
      if (!run) throw new Fail('저장된 결과를 찾지 못했습니다.', 404);
      return run;
    }
    if (path === '/api/export') {
      const run = await loadRun(url.searchParams.get('run_id'));
      if (!run) throw new Fail('저장된 결과를 찾지 못했습니다.', 404);
      const format = url.searchParams.get('format');
      if (format === 'xlsx') return new Response(xlsxBlob([run]));
      if (format === 'csv') return new Response(csvBlob([run]));
      if (format === 'json') return new Response(new Blob([JSON.stringify(run, null, 2)], { type: 'application/json' }));
      throw new Fail('지원하지 않는 형식입니다.');
    }
    if (path === '/api/review-export') {
      const ids = String(url.searchParams.get('run_ids') || '').split(',').filter(Boolean);
      const runs = (await Promise.all(ids.map(loadRun))).filter(Boolean);
      if (!runs.length) throw new Fail('저장된 결과를 찾지 못했습니다.', 404);
      return new Response(csvBlob(runs));
    }
    if (path === '/api/synthesis') return null;
    if (path === '/api/synthesize') throw new Fail('웹 버전에서는 검토서 만들기를 지원하지 않습니다. 엑셀로 받아 주세요.');
    if (path === '/api/ping' || path === '/api/shutdown') return {};
    throw new Fail('지원하지 않는 요청입니다: ' + path, 404);
  }

  window.fetch = async (input, init = {}) => {
    const url = new URL(typeof input === 'string' ? input : input.url, location.href);
    if (url.origin !== location.origin || !url.pathname.startsWith('/api/') || url.pathname === SERVER) return realFetch(input, init);
    try {
      const value = await route(url, init);
      return value instanceof Response ? value : json(value);
    } catch (error) {
      return json({ message: error.message || '요청을 처리하지 못했습니다.' }, error.status || 400);
    }
  };
})();
