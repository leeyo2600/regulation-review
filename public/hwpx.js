// 한글(HWPX) 신구조문대비표 reader, in the browser (no upload of the file itself; only the extracted articles go to
// the review). Ported from the LawJudge app's ingestion.preprocess (grouping 'annex-context-v1'), source_colors.py
// (blue marks) and blue_only.py (review only articles whose 개정안 carries a blue mark, when the document has any).
// Self-contained (own ZIP and XML reading) so the same file runs in Node for tests: it sets globalThis.HwpxReader.
(() => {
  'use strict';
  const MAX_PART = 80 * 1024 * 1024; // uncompressed bytes per XML part (guards against zip bombs)

  // ---------- ZIP ----------
  async function unzip(buffer, wanted) {
    const bytes = new Uint8Array(buffer), view = new DataView(buffer);
    let eocd = -1;
    for (let p = bytes.length - 22; p >= Math.max(0, bytes.length - 65557); p--) if (view.getUint32(p, true) === 0x06054b50) { eocd = p; break; }
    if (eocd < 0) throw new Error('HWPX 파일을 열지 못했습니다. 한글에서 HWPX 형식으로 저장한 파일인지 확인해 주세요.');
    const count = view.getUint16(eocd + 10, true);
    let p = view.getUint32(eocd + 16, true);
    const files = new Map(), decoder = new TextDecoder('utf-8');
    for (let i = 0; i < count; i++) {
      if (view.getUint32(p, true) !== 0x02014b50) throw new Error('HWPX 파일 구조가 손상되었습니다.');
      const method = view.getUint16(p + 10, true), compSize = view.getUint32(p + 20, true), size = view.getUint32(p + 24, true);
      const nameLen = view.getUint16(p + 28, true), extraLen = view.getUint16(p + 30, true), commentLen = view.getUint16(p + 32, true);
      const local = view.getUint32(p + 42, true);
      const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;
      if (!wanted(name)) continue;
      if (size > MAX_PART) throw new Error('문서가 너무 큽니다: ' + name);
      const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
      const raw = bytes.slice(start, start + compSize);
      let data;
      if (method === 0) data = raw;
      else if (method === 8) data = new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
      else throw new Error('지원하지 않는 압축 방식입니다: ' + name);
      files.set(name, decoder.decode(data));
    }
    return files;
  }

  // ---------- XML (well-formed HWPML only; enough for text, attributes and nesting) ----------
  const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const decode = s => s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => e[0] === '#'
    ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : (ENTITIES[e] ?? m));
  function parseXml(xml) {
    const root = { name: '#root', attrs: {}, children: [] }, stack = [root];
    const re = /<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!DOCTYPE[^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
    let m;
    while ((m = re.exec(xml))) {
      const top = stack[stack.length - 1];
      if (m[1] !== undefined) top.children.push(m[1]);
      else if (m[2]) { if (stack.length > 1) stack.pop(); }
      else if (m[3]) {
        const attrs = {};
        for (const a of m[4].matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) attrs[a[1].replace(/^.*:/, '')] = decode(a[2] ?? a[3]);
        const node = { name: m[3].replace(/^.*:/, ''), attrs, children: [] };
        top.children.push(node);
        if (!m[5]) stack.push(node);
      } else if (m[6] !== undefined) top.children.push(decode(m[6]));
    }
    return root;
  }
  const kids = (n, name) => n.children.filter(c => typeof c === 'object' && c.name === name);
  function* walk(n, name, skip) {
    for (const c of n.children) if (typeof c === 'object') {
      if (c.name === name) yield c;
      if (!(skip && c.name === skip && c.name !== name)) yield* walk(c, name, skip);
    }
  }

  // ---------- colors ----------
  const BLUE_COLOR = '#0000FF';
  const isBlue = v => {
    if (!/^#[0-9a-fA-F]{6}$/.test(v || '')) return false;
    const [r, g, b] = [1, 3, 5].map(i => parseInt(v.slice(i, i + 2), 16));
    return b >= 128 && b - r >= 60 && b - g >= 30;
  };

  // A cell's text as [char, blue] pairs: paragraphs on separate lines, tabs and line breaks kept.
  function cellChars(tc, blueStyles) {
    const chars = [];
    const text = (node, blue) => {
      for (const c of node.children) {
        if (typeof c === 'string') { for (const ch of c) chars.push([ch, blue]); continue; }
        if (c.name === 'tab') chars.push(['\t', blue]);
        else if (c.name === 'lineBreak' || c.name === 'br') chars.push(['\n', blue]);
        else if (c.name === 'nbSpace' || c.name === 'fwSpace') chars.push([' ', blue]);
        else text(c, blue);
      }
    };
    const visit = (node, blue) => {
      for (const c of node.children) {
        if (typeof c !== 'object') continue;
        if (c.name === 'run') visit(c, blueStyles.get(c.attrs.charPrIDRef) || false);
        else if (c.name === 't') text(c, blue);
        else if (c.name === 'p') { visit(c, blue); chars.push(['\n', false]); }
        else if (!['secPr', 'ctrl', 'cellAddr', 'cellSpan', 'cellSz', 'cellMargin', 'sz', 'pos', 'outMargin', 'inMargin', 'caption'].includes(c.name)) visit(c, blue);
      }
    };
    visit(tc, false);
    // Trim surrounding blank lines/spaces like the app's extracted cell text.
    let a = 0, b = chars.length;
    while (a < b && /\s/.test(chars[a][0])) a++;
    while (b > a && /\s/.test(chars[b - 1][0])) b--;
    return chars.slice(a, b);
  }
  // Joins cell texts with line breaks and trims the ends (like '\n'.join(...).strip()), keeping where the blue
  // characters landed: ranges are in Unicode code points, the unit the result screen highlights in.
  function joinChars(parts) {
    let chars = [];
    parts.forEach((p, i) => { if (i) chars.push(['\n', false]); chars = chars.concat(p); });
    let a = 0, b = chars.length;
    while (a < b && /\s/.test(chars[a][0])) a++;
    while (b > a && /\s/.test(chars[b - 1][0])) b--;
    chars = chars.slice(a, b);
    const ranges = [];
    for (let i = 0; i < chars.length;) {
      if (!chars[i][1]) { i++; continue; }
      let j = i;
      while (j < chars.length && chars[j][1]) j++;
      const text = chars.slice(i, j).map(c => c[0]).join('');
      if (text.trim()) ranges.push({ start: i, end: j, text, color: typeof chars[i][1] === 'string' ? chars[i][1] : BLUE_COLOR });
      i = j;
    }
    return { text: chars.map(c => c[0]).join(''), ranges };
  }
  function blueSpans(chars) {
    const spans = [];
    for (let i = 0; i < chars.length;) {
      if (!chars[i][1]) { i++; continue; }
      let j = i;
      while (j < chars.length && chars[j][1]) j++;
      const s = chars.slice(i, j).map(c => c[0]).join('').trim();
      if (s) spans.push(s);
      i = j;
    }
    return spans;
  }

  // ---------- grouping (ingestion.preprocess) ----------
  const squash = t => String(t ?? '').replace(/\s+/g, '');
  const OLD_HEADERS = new Set(['현행', '현행규정', '현행원문']);
  const NEW_HEADERS = new Set(['개정안', '제정안', '개정규정', '개정안원문', '제정안원문']);
  const BOUNDARY_START = /^\s*(제\d+조(?:의\d+)?)(?=[\s(（])|^\s*(\d+(?:\.\d+){1,})(?=\s)/;
  const BOUNDARY_ALL = /^\s*(제\d+조(?:의\d+)?)(?=[\s(（])|^\s*(\d+(?:\.\d+){1,})(?=\s)/gm;
  const ANNEX_HEADING = /^\s*\[?별표\s*\d+(?:의\s*\d+)?\s*\]?[^\n]*$/;
  const isHeading = t => ANNEX_HEADING.test(t.trim()) || squash(t) === '부칙';

  function layout(cells) {
    for (const row of [...new Set(cells.map(c => c.row))].sort((a, b) => a - b)) {
      const inRow = cells.filter(c => c.row === row);
      const oldC = inRow.find(c => OLD_HEADERS.has(squash(c.text))), newC = inRow.find(c => NEW_HEADERS.has(squash(c.text)));
      if (newC) return { first: row, oldCol: oldC ? oldC.col : null, newCol: newC.col };
    }
    return null;
  }

  async function read(buffer, filename) {
    const files = await unzip(buffer, n => n === 'Contents/header.xml' || /^Contents\/section\d+\.xml$/.test(n));
    const header = files.get('Contents/header.xml');
    const blueStyles = new Map(); // charPr id → its blue text color
    if (header) for (const cp of walk(parseXml(header), 'charPr')) if (isBlue(cp.attrs.textColor)) blueStyles.set(cp.attrs.id, cp.attrs.textColor.toUpperCase());
    const sections = [...files.keys()].filter(n => n.startsWith('Contents/section')).sort((a, b) => parseInt(a.match(/\d+/)[0]) - parseInt(b.match(/\d+/)[0]));
    if (!sections.length) throw new Error('HWPX 본문(section)을 찾지 못했습니다.');

    const tables = [];
    for (const name of sections) {
      let index = 0;
      for (const tbl of walk(parseXml(files.get(name)), 'tbl')) {
        index++;
        const cells = [];
        for (const tr of kids(tbl, 'tr')) for (const tc of kids(tr, 'tc')) {
          const addr = kids(tc, 'cellAddr')[0];
          if (!addr) continue;
          const chars = cellChars(tc, blueStyles);
          cells.push({ row: +addr.attrs.rowAddr || 0, col: +addr.attrs.colAddr || 0, chars, text: chars.map(c => c[0]).join(''),
            images: [...walk(tc, 'pic')].length });
        }
        tables.push({ section: `${name}/표${index}`, cells });
      }
    }

    let lawName = String(filename || '').replace(/\.[^.]+$/, '');
    outer: for (const t of tables) for (const label of t.cells) if (squash(label.text) === '1.법령명') {
      const value = t.cells.find(c => c.row === label.row && c.col > label.col && c.text.trim());
      if (value) { lawName = value.text.trim(); break outer; }
    }

    const items = [], warnings = [];
    for (const table of tables) {
      const lay = layout(table.cells);
      if (!lay) continue;
      const { first, oldCol, newCol } = lay;
      let group = null, annex = null, annexUsed = false;
      const cellAt = (row, col) => col == null ? null : table.cells.find(c => c.row === row && c.col === col);
      // Group texts are kept as [char, color] lists so the blue marks keep their exact place in the joined text.
      const charsAt = (row, col) => cellAt(row, col)?.chars || [];
      const plain = chars => chars.map(c => c[0]).join('');
      const flush = () => {
        if (!group) return;
        let oldJoined = joinChars(group.old), newJoined = joinChars(group.new);
        if (group.annexTitle && group.id !== group.annexTitle && annex) {
          if (annex.old.trim() && squash(oldJoined.text) === squash(annex.old)) oldJoined = { text: '', ranges: [] };
          if (annex.new.trim() && squash(newJoined.text) === squash(annex.new)) newJoined = { text: '', ranges: [] };
        }
        if (oldJoined.text || newJoined.text) {
          const ownRows = group.rows.filter(r => !(annex && group.annexTitle && r === annex.row && group.id !== group.annexTitle));
          const cellsOf = (col, rows) => rows.map(r => cellAt(r, col)).filter(Boolean);
          const proposedBlue = cellsOf(newCol, ownRows).flatMap(c => blueSpans(c.chars));
          const format = joined => ({ provenance: 'hwpx_charPrIDRef', offset_unit: 'unicode_codepoints', ranges: joined.ranges });
          items.push({
            law_name: lawName, article_id: group.id, article_title: group.annexTitle || '',
            old_text: oldJoined.text, new_text: newJoined.text, mode: 'amendment',
            marked: { current: oldJoined.ranges.map(r => r.text.trim()), proposed: newJoined.ranges.map(r => r.text.trim()) },
            formatting: { old_text: format(oldJoined), new_text: format(newJoined) },
            has_blue: proposedBlue.length > 0,
            images: cellsOf(oldCol, group.rows).concat(cellsOf(newCol, group.rows)).reduce((n, c) => n + c.images, 0),
            section: table.section, rows: [...group.rows],
            source: `${table.section} ${group.rows.length > 1 ? group.rows[0] + '~' + group.rows[group.rows.length - 1] : group.rows[0]}행`,
          });
        }
        group = null;
      };
      const preserveHeading = () => {
        if (annex && !annexUsed && squash(annex.old) !== squash(annex.new)) {
          group = { id: annex.title, annexTitle: annex.title, old: annex.old ? [annex.oldChars] : [], new: annex.new ? [annex.newChars] : [], rows: [annex.row] };
          flush();
        }
      };
      const fromAnnex = () => ({ old: annex && annex.old ? [annex.oldChars] : [], new: annex && annex.new ? [annex.newChars] : [], rows: annex ? [annex.row] : [], annexTitle: annex ? annex.title : '' });
      for (const row of [...new Set(table.cells.map(c => c.row))].filter(r => r > first).sort((a, b) => a - b)) {
        const oldChars = charsAt(row, oldCol), newChars = charsAt(row, newCol);
        const oldText = plain(oldChars), newText = plain(newChars);
        // An annex caption (or 부칙 heading) is context for the provisions below it.
        if (isHeading(newText || oldText) && [oldText, newText].every(t => !t.trim() || isHeading(t))) {
          flush(); preserveHeading();
          annex = { old: oldText, new: newText, oldChars, newChars, row, title: (newText || oldText).trim() }; annexUsed = false;
          continue;
        }
        // 제정안: the whole bill may sit in one cell.
        if (oldCol == null) {
          const positions = [...newText.matchAll(BOUNDARY_ALL)];
          if (positions.length) {
            flush();
            const at = index => Array.from(newText.slice(0, index)).length; // UTF-16 index → code point index
            positions.forEach((m, i) => {
              const part = newChars.slice(at(m.index), i + 1 < positions.length ? at(positions[i + 1].index) : newChars.length);
              const base = fromAnnex();
              group = { id: m[1] || m[2], annexTitle: base.annexTitle, old: [], new: [...base.new, part], rows: [...base.rows, row] };
              if (annex) annexUsed = true;
              flush();
            });
            continue;
          }
        }
        const start = BOUNDARY_START.exec(newText) || BOUNDARY_START.exec(oldText);
        if (start || /^\[?별표\s*\d+/.test(newText || oldText)) flush();
        if (!group) {
          if (!oldText.trim() && !newText.trim()) continue;
          group = { id: start ? (start[1] || start[2]) : (newText || oldText).split('\n')[0].slice(0, 70), ...fromAnnex() };
          if (annex) annexUsed = true;
        }
        group.old.push(oldChars); group.new.push(newChars); group.rows.push(row);
      }
      flush(); preserveHeading();
    }
    if (!tables.some(t => layout(t.cells))) throw new Error('현행·개정안 또는 제정안 표를 찾지 못했습니다. 신구조문대비표의 머리 칸이 "현행", "개정안"인지 확인해 주세요.');
    if (!items.length) throw new Error('표에서 분석할 조문을 찾지 못했습니다.');
    const images = items.reduce((n, i) => n + i.images, 0);
    if (images) warnings.push(`조문 칸에 그림 ${images}개가 있습니다. 웹 버전은 그림 속 글자를 읽지 못하니 해당 조문은 원본과 대조해 주세요.`);
    // blue_only: when the 개정안 column has blue marks, only the marked articles are reviewed; the rest stay as context.
    const blue = items.some(i => i.has_blue);
    items.forEach(i => { i.review = blue ? i.has_blue : true; });
    return { law_name: lawName, items, blue_filter: blue, warnings };
  }

  globalThis.HwpxReader = { read, _internals: { parseXml, unzip, isBlue } };
})();
