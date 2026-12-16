(() => {
  'use strict';

  const EXTS = Object.freeze('xlsx xlsm xls ods csv tsv txt hwpx hwp docx odt pptx pdf'.split(' '));
  const MB = 1024 ** 2, LIMIT = 60 * MB, MAX_CELLS = 2_000_000;
  const DATE = '\uE000날짜:';
  const clean = s => typeof s === 'string' ? s.trim() : '';
  const key = s => clean(s).replace(/\s/g, '');
  const hkey = s => key(s).replace(/\([^()]*\)/g, '');
  const view = b => new DataView(b.buffer, b.byteOffset, b.byteLength);
  const utf8 = new TextDecoder();
  const utf16 = new TextDecoder('utf-16le');
  const bad = () => new Error('파일 형식이 손상되었거나 지원되지 않습니다');
  const large = () => new Error('파일의 데이터가 너무 큽니다');

  let sheetLoad;
  function sheetJS() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    return sheetLoad ||= new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
      script.integrity = 'sha384-EnyY0/GSHQGSxSgMwaIPzSESbqoOLSexfnSMN2AP+39Ckmn92stwABZynq1JyzdT';
      script.crossOrigin = 'anonymous';
      script.onload = () => window.XLSX ? resolve(window.XLSX) : reject(bad());
      script.onerror = () => reject(new Error('표 읽기 라이브러리를 불러오지 못했습니다'));
      document.head.append(script);
    }).catch(e => { sheetLoad = null; throw e; });
  }

  function decode(b) {
    if (b[0] === 255 && b[1] === 254) return utf16.decode(b);
    if (b[0] === 254 && b[1] === 255) return new TextDecoder('utf-16be').decode(b);
    try { return new TextDecoder('utf-8', { fatal: true }).decode(b); }
    catch { return new TextDecoder('euc-kr').decode(b); }
  }

  function grid(rows, cols) {
    if (rows > MAX_CELLS || cols > MAX_CELLS || rows * cols > MAX_CELLS) throw large();
    return Array.from({ length: rows }, () => Array(cols).fill(''));
  }
  function rect(rows) {
    const cols = rows.reduce((n, row) => Math.max(n, row.length), 0);
    const out = grid(rows.length, cols);
    rows.forEach((row, r) => row.forEach((s, c) => { out[r][c] = s; }));
    return out;
  }
  function paint(g, r, c, h, w, s) {
    for (let y = r; y < Math.min(r + h, g.length); y++)
      for (let x = c; x < Math.min(c + w, g[y].length); x++) g[y][x] = s;
  }
  function layout(cells, nr = 0, nc = 0) {
    for (const { r, c, h, w } of cells) {
      nr = Math.max(nr, r + h);
      nc = Math.max(nc, c + w);
    }
    const g = grid(nr, nc);
    for (const { r, c, h, w, s } of cells) paint(g, r, c, h, w, s);
    return g;
  }

  async function workbook(input, delimited = false, FS) {
    const X = await sheetJS();
    const book = X.read(input, {
      type: typeof input === 'string' ? 'string' : 'array',
      cellNF: true, cellText: true, raw: delimited, ...(FS ? { FS } : {})
    });
    return book.SheetNames.flatMap((name, i) => {
      if (book.Workbook?.Sheets?.[i]?.Hidden) return [];
      const sheet = book.Sheets[name];
      if (!sheet?.['!ref']) return [[]];
      const { s, e } = X.utils.decode_range(sheet['!ref']);
      const g = grid(e.r - s.r + 1, e.c - s.c + 1);
      for (let r = s.r; r <= e.r; r++) for (let c = s.c; c <= e.c; c++) {
        const cell = sheet[X.utils.encode_cell({ r, c })];
        if (!cell) continue;
        const formatted = String(cell.w ?? X.utils.format_cell(cell));
        const date = cell.t === 'n' && X.SSF.is_date(cell.z || '') &&
          X.SSF.parse_date_code(cell.v, { date1904: !!book.Workbook?.WBProps?.date1904 });
        g[r - s.r][c - s.c] = date ? `${DATE}${date.m}-${date.d}\n${formatted}` : formatted;
      }
      for (const m of sheet['!merges'] || []) {
        const r = m.s.r - s.r, c = m.s.c - s.c;
        if (r >= 0 && c >= 0 && g[r] && c < g[r].length)
          paint(g, r, c, m.e.r - m.s.r + 1, m.e.c - m.s.c + 1, g[r][c]);
      }
      return [g];
    });
  }

  // 사파리에서도 동작하는 원시 DEFLATE 해제
  function inflate(b, expected) {
    let pos = 0, bits = 0, held = 0, used = 0;
    let out = new Uint8Array(expected ?? Math.min(LIMIT, Math.max(4096, b.length * 2)));
    function take(n) {
      while (held < n) {
        if (pos >= b.length) throw bad();
        bits |= b[pos++] << held;
        held += 8;
      }
      const value = bits & ((1 << n) - 1);
      bits >>>= n;
      held -= n;
      return value;
    }
    function reserve(n) {
      if (n > LIMIT) throw large();
      if (n <= out.length) return;
      if (expected !== undefined) throw bad();
      const next = new Uint8Array(Math.min(LIMIT, Math.max(n, out.length * 2)));
      next.set(out);
      out = next;
    }
    function tree(lengths) {
      const counts = Array(16).fill(0), codes = Array(16).fill(0);
      const maps = Array.from({ length: 16 }, () => new Map());
      for (const n of lengths) if (n) counts[n]++;
      for (let n = 1; n <= 15; n++) {
        codes[n] = (codes[n - 1] + counts[n - 1]) * 2;
        if (codes[n] + counts[n] > 1 << n) throw bad();
      }
      lengths.forEach((n, i) => { if (n) maps[n].set(codes[n]++, i); });
      return maps;
    }
    function symbol(t) {
      let code = 0;
      for (let n = 1; n <= 15; n++) {
        code = code * 2 + take(1);
        const value = t[n].get(code);
        if (value !== undefined) return value;
      }
      throw bad();
    }
    const fixed = tree(Array.from({ length: 288 }, (_, i) => i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8));
    const fixedDist = tree(Array(32).fill(5));
    const order = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15];
    let last;
    do {
      last = take(1);
      const type = take(2);
      if (!type) {
        take(held % 8);
        const n = take(16);
        if ((n ^ take(16)) !== 65535 || pos + n > b.length) throw bad();
        reserve(used + n);
        out.set(b.subarray(pos, pos + n), used);
        pos += n;
        used += n;
        continue;
      }
      let lit = fixed, dist = fixedDist;
      if (type === 2) {
        const nl = take(5) + 257, nd = take(5) + 1, nc = take(4) + 4;
        const code = Array(19).fill(0), lengths = [];
        for (let i = 0; i < nc; i++) code[order[i]] = take(3);
        const ct = tree(code);
        while (lengths.length < nl + nd) {
          const v = symbol(ct);
          if (v < 16) { lengths.push(v); continue; }
          if (v === 16 && !lengths.length) throw bad();
          const count = v === 16 ? take(2) + 3 : v === 17 ? take(3) + 3 : take(7) + 11;
          const fill = v === 16 ? lengths.at(-1) : 0;
          for (let i = 0; i < count; i++) lengths.push(fill);
        }
        if (lengths.length !== nl + nd || !lengths[256]) throw bad();
        lit = tree(lengths.slice(0, nl));
        dist = tree(lengths.slice(nl));
      } else if (type !== 1) throw bad();
      for (;;) {
        const v = symbol(lit);
        if (v === 256) break;
        if (v < 256) { reserve(used + 1); out[used++] = v; continue; }
        if (v > 285) throw bad();
        const i = v - 257, le = i < 8 ? 0 : (i >> 2) - 1;
        const len = i === 28 ? 258 : (i < 8 ? i + 3 : ((4 + (i & 3)) << le) + 3) + take(le);
        const d = symbol(dist);
        if (d > 29) throw bad();
        const de = d < 4 ? 0 : (d >> 1) - 1;
        const back = (d < 4 ? d + 1 : ((2 + (d & 1)) << de) + 1) + take(de);
        if (back > used) throw bad();
        reserve(used + len);
        for (let j = 0; j < len; j++) { out[used] = out[used - back]; used++; }
      }
    } while (!last);
    if (expected !== undefined && used !== expected) throw bad();
    return out.subarray(0, used);
  }

  function zip(b) {
    const d = view(b), u16 = p => d.getUint16(p, true), u32 = p => d.getUint32(p, true);
    let end = b.length - 22;
    for (; end >= Math.max(0, b.length - 65557); end--)
      if (u32(end) === 0x06054b50 && end + 22 + u16(end + 20) === b.length) break;
    if (end < Math.max(0, b.length - 65557) || u16(end + 4) || u16(end + 6)) throw bad();
    const entries = new Map();
    let p = u32(end + 16);
    for (let i = 0; i < u16(end + 10); i++) {
      if (p + 46 > end || u32(p) !== 0x02014b50) throw bad();
      const n = u16(p + 28), next = p + 46 + n + u16(p + 30) + u16(p + 32);
      if (next > end) throw bad();
      const size = u32(p + 24);
      if (size > LIMIT) throw large();
      entries.set(utf8.decode(b.subarray(p + 46, p + 46 + n)), {
        size, packed: u32(p + 20), offset: u32(p + 42), method: u16(p + 10), flags: u16(p + 8)
      });
      p = next;
    }
    return { names: [...entries.keys()], get(name) {
      const e = entries.get(name);
      if (!e || e.flags & 1 || e.offset + 30 > end || u32(e.offset) !== 0x04034b50) throw bad();
      const start = e.offset + 30 + u16(e.offset + 26) + u16(e.offset + 28);
      if (start + e.packed > end) throw bad();
      const data = b.subarray(start, start + e.packed);
      if (e.method === 0 && data.length === e.size) return data;
      if (e.method === 8) return inflate(data, e.size);
      throw bad();
    } };
  }

  const children = (e, n) => Array.from(e?.children || []).filter(c => c.localName === n);
  const all = (e, n) => Array.from(e.getElementsByTagNameNS('*', n));
  const attr = (e, n) => Array.from(e?.attributes || []).find(a => a.localName === n)?.value;
  const num = (e, n, fallback = 1, cap = 10000) => Math.min(cap, Math.max(fallback, +attr(e, n) || fallback));
  const inside = (e, n) => { for (; e; e = e.parentElement) if (e.localName === n) return e; return null; };
  const natural = (a, b) => a.localeCompare(b, 'en', { numeric: true });

  function xmlPart(data, kind, result) {
    const doc = new DOMParser().parseFromString(decode(data), 'application/xml');
    if (all(doc, 'parsererror').length) throw bad();
    const tn = kind === 'odt' ? 'table' : 'tbl';
    const pn = kind === 'odt' ? ['p', 'h'] : ['p'];
    const paragraphs = Array.from(doc.getElementsByTagName('*')).filter(e => pn.includes(e.localName));
    function para(p, table) {
      if (kind !== 'odt') return all(p, 't').filter(t => inside(t, tn) === table && inside(t, 'p') === p)
        .map(t => t.textContent).join('');
      function content(e) {
        return Array.from(e.childNodes, n => {
          if (n.nodeType === 3 || n.nodeType === 4) return n.data;
          if (n.nodeType !== 1 || n.localName === tn || pn.includes(n.localName)) return '';
          if (n.localName === 'tab') return '\t';
          if (n.localName === 'line-break') return '\n';
          if (n.localName === 's') return ' '.repeat(num(n, 'c', 1, 256));
          return content(n);
        }).join('');
      }
      return content(p);
    }
    function cellText(cell, table) {
      return pn.flatMap(n => all(cell, n)).filter(p => inside(p, tn) === table)
        .map(p => para(p, table)).join('\n').trim();
    }
    for (const p of paragraphs) if (!inside(p, tn)) {
      result.lines.push(...para(p, null).split(/\r?\n/).map(clean).filter(Boolean));
    }
    for (const table of all(doc, tn)) {
      const cells = [];
      if (kind === 'hwpx') {
        for (const row of children(table, 'tr')) for (const cell of children(row, 'tc')) {
          const a = children(cell, 'cellAddr')[0], sp = children(cell, 'cellSpan')[0];
          const r = +attr(a, 'rowAddr'), c = +attr(a, 'colAddr');
          if (Number.isInteger(r) && Number.isInteger(c) && r >= 0 && c >= 0)
            cells.push({ r, c, h: num(sp, 'rowSpan'), w: num(sp, 'colSpan'), s: cellText(cell, table) });
        }
        result.tables.push(layout(cells, num(table, 'rowCnt', 0), num(table, 'colCnt', 0)));
        continue;
      }
      const rows = kind === 'odt' ? all(table, 'table-row').filter(r => inside(r, tn) === table) : children(table, 'tr');
      let r = 0, cols = children(children(table, 'tblGrid')[0], 'gridCol').length;
      let previous = new Map();
      for (const row of rows) {
        const repeat = kind === 'odt' ? num(row, 'number-rows-repeated', 1, 256) : 1;
        for (let k = 0; k < repeat; k++, r++) {
          const rp = children(row, 'trPr')[0], current = new Map();
          let c = kind === 'docx' ? num(children(rp, 'gridBefore')[0], 'val', 0) : 0;
          for (const cell of Array.from(row.children)) {
            const odt = kind === 'odt', docx = kind === 'docx';
            if (odt ? !['table-cell', 'covered-table-cell'].includes(cell.localName) : cell.localName !== 'tc') continue;
            const p = children(cell, 'tcPr')[0], m = children(p, 'vMerge')[0];
            const w = odt ? num(cell, 'number-columns-spanned') :
              docx ? num(children(p, 'gridSpan')[0], 'val') : num(cell, 'gridSpan');
            const h = odt ? num(cell, 'number-rows-spanned') : docx ? 1 : num(cell, 'rowSpan');
            const count = odt ? num(cell, 'number-columns-repeated', 1, 256) : 1;
            const covered = odt ? cell.localName === 'covered-table-cell' :
              !docx && ['hMerge', 'vMerge'].some(n => /^(1|true)$/.test(attr(cell, n)));
            const s = covered ? '' : cellText(cell, table);
            for (let j = 0; j < count; j++) {
              if (cells.length >= MAX_CELLS) throw large();
              if (docx && m && attr(m, 'val') !== 'restart') {
                const origin = previous.get(c);
                if (origin && origin.c === c && origin.w === w) {
                  origin.h++;
                  for (let x = c; x < c + w; x++) current.set(x, origin);
                } else cells.push({ r, c, w, h, s });
              } else if (!covered) {
                const item = { r, c, w, h, s };
                cells.push(item);
                if (docx && m) for (let x = c; x < c + w; x++) current.set(x, item);
              }
              c += docx ? w : 1;
            }
          }
          cols = Math.max(cols, c);
          previous = current;
        }
      }
      result.tables.push(layout(cells, r, cols));
    }
  }

  async function hwp(b, result, cfb) {
    const header = Uint8Array.from(cfb.FileIndex[cfb.FullPaths.findIndex(p => /\/FileHeader$/i.test(p))]?.content || []);
    if (header.length < 40 || !utf8.decode(header.subarray(0, 17)).startsWith('HWP Document File')) throw bad();
    const flags = view(header).getUint32(36, true);
    if (flags & 2) throw new Error('암호가 걸린 파일입니다');
    if (flags & 4) throw new Error('배포용 문서입니다. 한글에서 HWPX로 저장해 주세요');
    const sections = cfb.FullPaths.map((p, i) => ({ p, i })).filter(x => /\/BodyText\/Section\d+$/i.test(x.p));
    for (const { i } of sections.sort((a, b) => natural(a.p, b.p))) {
      let data = Uint8Array.from(cfb.FileIndex[i].content);
      if (data.length > LIMIT) throw large();
      if (flags & 1) {
        const packed = data;
        let stream;
        try { stream = new Blob([packed]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader(); }
        catch { data = inflate(packed); }
        if (stream) {
          const chunks = [];
          let size = 0;
          try {
            for (;;) {
              const { done, value } = await stream.read();
              if (done) break;
              size += value.length;
              if (size > LIMIT) { await stream.cancel(); throw large(); }
              chunks.push(value);
            }
          } catch (e) {
            if (size > LIMIT) throw e;
            // 스트림이 끝부분에서 실패하면 원시 블록으로 다시 읽는다.
            try { data = inflate(packed); } catch (err) {
              if (!size || err.message === large().message) throw err;
            }
          }
          if (data === packed) {
            data = new Uint8Array(size);
            let at = 0;
            for (const chunk of chunks) { data.set(chunk, at); at += chunk.length; }
          }
        }
      }
      const d = view(data), u16 = p => d.getUint16(p, true), u32 = p => d.getUint32(p, true);
      const stack = [], tables = [];
      let paragraph = null;
      for (let p = 0; p + 4 <= data.length;) {
        const header = u32(p), tag = header & 1023, level = (header >>> 10) & 1023;
        let size = header >>> 20;
        p += 4;
        if (size === 4095) { if (p + 4 > data.length) break; size = u32(p); p += 4; }
        const end = p + size;
        if (end > data.length) break;
        const at = p;
        p = end;
        while (stack.length && level < stack.at(-1).level) stack.pop();
        if (tag === 71) {
          while (stack.length && level <= stack.at(-1).level) stack.pop();
        }
        if (tag === 77 && size >= 8) {
          const nr = u16(at + 4), nc = u16(at + 6);
          if (!nr || !nc || nr * nc > MAX_CELLS) continue;
          const table = { level, nr, nc, cells: [], cell: null };
          stack.push(table);
          tables.push(table);
        }
        const t = stack.at(-1);
        if (tag === 72 && t && level === t.level) {
          t.cell = null;
          if (size < 16) continue;
          const c = u16(at + 8), r = u16(at + 10), w = u16(at + 12), h = u16(at + 14);
          if (w && h && r + h <= t.nr && c + w <= t.nc) {
            t.cell = { r, c, w, h, parts: [] };
            t.cells.push(t.cell);
          }
        }
        if (tag === 66) paragraph = { level, cell: t && level >= t.level ? t.cell : null };
        if (tag === 67) {
          let s = '', start = at;
          for (let q = at; q + 1 < end;) {
            const code = u16(q);
            if (code >= 32) { q += 2; continue; }
            s += utf16.decode(data.subarray(start, q));
            if (code === 10) s += '\n';
            if (code === 9) s += '\t';
            q = Math.min(end, q + (code === 0 || code === 10 || code === 13 || code >= 24 ? 2 : 16));
            start = q;
          }
          s = (s + utf16.decode(data.subarray(start, end - (size & 1)))).trim();
          if (s && paragraph?.cell && paragraph.cell === t?.cell && level >= paragraph.level)
            paragraph.cell.parts.push(s);
          else if (s && !t) result.lines.push(...s.split('\n').map(clean).filter(Boolean));
        }
      }
      for (const t of tables) result.tables.push(layout(t.cells.map(c => ({ ...c, s: c.parts.join('\n') })), t.nr, t.nc));
    }
  }

  let pdfLoad;
  async function pdf(b, result) {
    const base = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.4.168/';
    const P = await (pdfLoad ||= import(`${base}build/pdf.min.mjs`).catch(e => { pdfLoad = null; throw e; }));
    P.GlobalWorkerOptions.workerSrc = `${base}build/pdf.worker.min.mjs`;
    const task = P.getDocument({ data: b, cMapUrl: `${base}cmaps/`, cMapPacked: true, isEvalSupported: false });
    let found = false;
    try {
      const doc = await task.promise;
      for (let n = 1; n <= Math.min(30, doc.numPages); n++) {
        const page = await doc.getPage(n), vp = page.getViewport({ scale: 1 });
        const { items } = await page.getTextContent();
        const words = items.filter(i => clean(i.str)).map(i => {
          const [x, y] = vp.convertToViewportPoint(i.transform[4], i.transform[5]);
          return { x, y, w: Math.abs(i.width), h: Math.abs(i.height) || 10, s: i.str };
        }).sort((a, b) => a.y - b.y || a.x - b.x);
        const rows = [];
        for (const word of words) {
          const row = rows.at(-1);
          if (row && word.y - row.y <= Math.max(2, Math.min(row.h, word.h) * 0.32)) row.words.push(word);
          else rows.push({ y: word.y, h: word.h, words: [word] });
        }
        const starts = [];
        for (const row of rows) {
          row.cells = [];
          for (const w of row.words.sort((a, b) => a.x - b.x)) {
            const last = row.cells.at(-1), gap = last ? w.x - last.end : Infinity;
            if (gap > Math.max(8, w.h * 0.85)) {
              const cell = { x: w.x, end: w.x + w.w, s: w.s };
              row.cells.push(cell);
            } else {
              if (gap > w.h * 0.22 && !last.s.endsWith(' ') && !w.s.startsWith(' ')) last.s += ' ';
              last.s += w.s;
              last.end = Math.max(last.end, w.x + w.w);
            }
          }
          if (row.cells.length === 1) result.lines.push(row.cells[0].s.trim());
          if (row.cells.length > 1) starts.push(...row.cells);
        }
        if (!starts.length) starts.push(...rows.flatMap(r => r.cells));
        starts.sort((a, b) => a.x - b.x);
        const columns = [];
        for (const cell of starts) {
          if (!columns.length || cell.x - columns.at(-1) > 9) columns.push(cell.x);
        }
        const g = grid(rows.length, columns.length);
        rows.forEach((row, r) => row.cells.forEach(cell => {
          let lo = 0, hi = columns.length - 1;
          while (lo < hi) {
            const mid = (lo + hi) >> 1;
            if (cell.x > (columns[mid] + columns[mid + 1]) / 2) lo = mid + 1;
            else hi = mid;
          }
          g[r][lo] = [g[r][lo], cell.s.trim()].filter(Boolean).join(' ');
        }));
        found ||= words.length > 0;
        result.tables.push(g);
        page.cleanup();
      }
    } finally { await task.destroy(); }
    if (!found) throw new Error('글자가 없는(스캔한) PDF라 읽을 수 없습니다');
  }

  function textRows(text, sep) {
    const rows = [];
    let row = [], field = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (quoted) {
        if (c === '"' && text[i + 1] === '"') { field += '"'; i++; }
        else if (c === '"') quoted = false;
        else field += c;
      } else if (c === '"' && !field) quoted = true;
      else if (c === sep) { row.push(field); field = ''; }
      else if (c === '\r' || c === '\n') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(field); rows.push(row); row = []; field = '';
      } else field += c;
    }
    if (field || row.length) rows.push([...row, field]);
    return rows.filter(r => r.some(s => s.trim()));
  }

  async function read(file) {
    if (file.size > 20 * MB) throw new Error('20MB 이하의 파일만 읽을 수 있습니다');
    const b = new Uint8Array(await file.arrayBuffer());
    if (b.length > 20 * MB) throw large();
    const ext = String(file.name || '').split('.').at(-1).toLowerCase();
    const result = { tables: [], lines: [] };
    const sig = b.length >= 4 ? view(b).getUint32(0) : 0;
    if (sig === 0x25504446 && b[4] === 45) await pdf(b, result);
    else if (sig === 0xd0cf11e0) {
      const X = await sheetJS(), cfb = X.CFB.read(b, { type: 'array' });
      if (cfb.FullPaths.some(p => /\/FileHeader$/i.test(p))) await hwp(b, result, cfb);
      else result.tables = await workbook(b);
    } else if (sig === 0x504b0304 || sig === 0x504b0506) {
      const z = zip(b);
      const hw = z.names.filter(n => /^Contents\/section\d+\.xml$/i.test(n)).sort(natural);
      const pp = z.names.filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort(natural);
      if (hw.length) hw.forEach(n => xmlPart(z.get(n), 'hwpx', result));
      else if (z.names.includes('word/document.xml')) xmlPart(z.get('word/document.xml'), 'docx', result);
      else if (pp.length) pp.forEach(n => xmlPart(z.get(n), 'pptx', result));
      else if (z.names.includes('content.xml') && z.names.includes('mimetype') &&
        utf8.decode(z.get('mimetype')).trim() === 'application/vnd.oasis.opendocument.text')
        xmlPart(z.get('content.xml'), 'odt', result);
      else if (z.names.includes('content.xml') || z.names.includes('xl/workbook.xml') ||
        z.names.includes('xl/workbook.bin')) result.tables = await workbook(b);
      else throw bad();
    } else if (ext === 'csv' || ext === 'tsv') {
      result.tables = await workbook(decode(b), true, ext === 'csv' ? ',' : '\t');
    } else if (ext === 'txt' || !['xlsx', 'xlsm', 'xls', 'ods'].includes(ext)) {
      if (b.includes(0) && !(b[0] === 255 && b[1] === 254) && !(b[0] === 254 && b[1] === 255)) throw bad();
      const text = decode(b);
      for (const sep of ['\t', ',']) {
        const rows = textRows(text, sep);
        if (rows.length > 1 && rows[0].length > 1 && rows.every(r => r.length === rows[0].length)) {
          result.tables = [rect(rows)];
          return result;
        }
      }
      result.lines = text.split(/\r\n|\n|\r/).map(clean).filter(Boolean);
    } else {
      const isText = !b.includes(0) || (b[0] === 255 && b[1] === 254) || (b[0] === 254 && b[1] === 255);
      result.tables = await workbook(isText ? decode(b) : b, isText);
    }
    return result;
  }

  function normRoom(s) {
    const text = clean(s);
    const m = /^([1-3])(?:\s*[-/.]\s*|\s*학년\s*)(\d{1,2})(?:\s*반)?$/.exec(text);
    return m && +m[2] >= 1 && +m[2] <= 20 ? `${m[1]}-${+m[2]}` : '';
  }
  const grade = s => /^([1-3])(?:학년)?$/.exec(key(s))?.[1] || '';
  const cls = s => {
    const m = /^(\d{1,2})(?:반)?$/.exec(key(s));
    return m && +m[1] >= 1 && +m[1] <= 20 ? String(+m[1]) : '';
  };
  function classRoom(s, g) {
    const text = clean(s);
    if (text.startsWith(DATE)) return normRoom(text.slice(DATE.length).split('\n', 1)[0]);
    const compact = /^([1-3])(\d{2})$/.exec(text);
    return normRoom(text) || (compact && normRoom(`${compact[1]}-${compact[2]}`)) ||
      (grade(g) && cls(text) ? `${grade(g)}-${cls(text)}` : '') || '';
  }

  const words = s => new Set(s.split(' '));
  const NAME = words('성명 이름 교사명 교원명 교직원명 담당자 담당자명');
  const DEPT = words('부서 부서명 소속 소속부서 업무부서 담당부서'); const DUTY = words('담당업무 업무 보직');;
  const ROOM = words('담임 담임반 담임학급 학급 반 학반 학년반 담당학급');
  const STUDENT = /^(학번|학생명|학생성명|보호자|보호자명|학부모|학부모명)$/;
  const TITLE = /명렬표|학생\s*명단|반\s*편성/;
  const SUR = words('가 간 갈 감 강 개 견 경 계 고 곡 공 곽 구 국 군 궁 궉 권 금 기 길 김 나 남 낭 내 노 뇌 누 도 돈 동 두 라 류 리 마 만 맹 명 모 목 묵 문 미 민 박 반 방 배 백 범 변 복 봉 부 빈 빙 사 삼 상 서 석 선 설 성 소 손 송 수 순 승 시 신 심 아 안 양 어 엄 여 연 염 엽 영 예 오 옥 온 왕 용 우 운 원 위 유 육 윤 은 음 이 인 임 장 전 점 정 제 조 종 좌 주 준 지 진 차 창 채 천 초 최 추 탁 탄 태 팽 편 평 표 풍 피 하 한 함 해 허 현 형 호 홍 화 황 후');
  const DOUBLE = words('남궁 황보 제갈 사공 선우 독고 동방 서문 어금 망절 무본 소봉 장곡');
  const STOP = words('교무부 연구부 이름 성명 담임 부담임 기획 전산 정보부 학생부 안전부 진로 상담 보건 영양 사서 국어 영어 수학 과학 사회 체육 음악 미술 한문 기술 정보 도덕 역사 지리 공무원 주무관 전문상담 조리사 원어민 정규 기간제 휴직 파견 전입 신규 남자 여자 주소 전화 비고 연락처 구분 소계 합계 총계 인원 이하여백 임시 주당 시수 고사 성적 장학 유공 전문 지원 방송 안내 조직 공석 미정 교무 교원 교사 교감 교장 교직원 교직원명 교사명 교원명 교직 부장 실장 과장 팀장 업무 업무분장 담당 담당자 담당자명 책임 관리 운영 교육 학생 학부모 보호자 학년 학급 학반 학번 학생명 학생성명 부서 부서명 소속 직급 직위 보직 교과 과목 학과 성별 생년월일 주민번호 주민등록번호 이메일 휴대전화 전화번호 연락 전화 내선 교무실 행정실 교장실 교감실 상담실 보건실 회의실 준비실 연구실 자료실 업무내용 분장 내용 업무명 평가 행사 인사 연수 연번 번호 순번 명단 명렬표 선생님 강사 교탁 학적 생활 안전 급식 환경 시설 예산 회계 수업 교실 도서 도서관 방과후 동아리 자율 봉사 창체 학습 복무 민원 공문 결재 배정 교생 공란 겸임 순회 원격 대체 해당없음 현황 비상 비상연락');
  const ROLE = '선생님|부장교사|기간제교사|정교사|보직교사|교사|부장|교감|교장|실장|팀장|과장|주무관|기간제|시간강사|강사|담당자|담당';
  const leading = new RegExp(`^(?:${ROLE})\\s+`);
  const trailing = new RegExp(`\\s*(?:${ROLE})$`);

  function person(raw, header, known) {
    let s = clean(raw);
    if (!s || s.length > 60 || s.startsWith(DATE)) return null;
    s = s.replace(/\([^()]*\)|（[^（）]*）/g, ' ').trim().replace(leading, '').replace(trailing, '').trim();
    const n = key(s);
    if (!n || STOP.has(n) || known.has(n) || DEPT.has(n) || ROOM.has(n)) return null;
    const surname = DOUBLE.has(n.slice(0, 2)) || SUR.has(n[0]);
    if (/^[가-힣]{2,4}$/.test(n) || (/^[가-힣]{5}$/.test(n) && DOUBLE.has(n.slice(0, 2))))
      return surname || header ? { name: n, check: surname ? '' : '이름인지 확인' } : null;
    if (header && /^[\p{L}\p{M}][\p{L}\p{M} .’'-]{1,59}$/u.test(s) &&
      /\p{Script=Latin}|\p{Script=Han}|\p{Script=Hiragana}|\p{Script=Katakana}|\p{Script=Cyrillic}/u.test(s) &&
      (s.match(/\p{L}/gu) || []).length >= 2 &&
      !/^(?:name|teacher|staff|email|phone|address|employee|id|none|unknown|total|n\/a)$/i.test(s))
      return { name: s.replace(/\s+/g, ' '), check: '이름인지 확인' };
    return null;
  }

  function names(raw, header, known) {
    const s = clean(raw);
    if (!s || s.length > 300 || s.startsWith(DATE)) return [];
    return s.split(/[\r\n,\/·ㆍ・;]+/).flatMap(part => {
      let text = part.trim();
      if (!header) {
        const label = /^([가-힣 ]{1,16})[:：]\s*/.exec(text);
        if (label) text = text.slice(label[0].length);
      }
      const tokens = text.split(/\s+/);
      if (!header && tokens.length > 1 && tokens.every(t => /^[가-힣]{2,5}$/.test(t) && person(t, false, known)))
        return tokens.map(t => person(t, false, known));
      const one = person(text, header, known);
      if (one) return [one];
      if (header || tokens.length > 16 || !tokens.every(t =>
        person(t, false, known) || new RegExp(`^(?:${ROLE})$`).test(t))) return [];
      return tokens.map(t => person(t, false, known)).filter(Boolean);
    });
  }

  function deptClean(raw, known) {
    let s = clean(raw).replace(/^\d{1,2}\s*[.)]\s*/, '').replace(/\s*\(\s*[\d+\s]{1,9}명\s*\)\s*$/, '').replace(/\s+/g, ' ');
    s = /^[가-힣 ]+$/.test(s) ? s.replace(/ /g, '').replace(/(부|과)장$/, '$1') : s;
    if (/학교$|^학교/.test(s)) return '';
    if (!s || s.length > 36 || s.startsWith(DATE) || /\d|@|https?:|[=:：]/i.test(s)) return '';
    if (known.has(key(s))) return known.get(key(s));
    if (!/^[가-힣A-Za-z][가-힣A-Za-z .&·ㆍ()/-]*$/.test(s) ||
      /(?:특별시|광역시|특별자치|시청|군청|로길|번지|아파트|주민등록|생년월일|전화번호|이메일)/.test(s) ||
      /^(?:[가-힣]{1,12}(?:동|읍|면|리|대로|로|길)|교과|과목|직위|직급|보직|학과)$/.test(s)) return '';
    return s;
  }
  function chartDept(s, known) {
    const d = deptClean(s, known), k = key(d);
    return d && (known.has(k) || (k.length >= 2 && /[부실과팀]$/.test(k) &&
      !/^(?:외부|내부|일부|전부|여부|첨부|공부|연습실|교실|상담실|보건실|회의실|준비실|자료실|연구실|교과|학과|결과|성과|평가결과)$/.test(k))) ? d : '';
  }

  function analyze(input, opts = {}) {
    const tables = Array.isArray(input?.tables) ? input.tables : [];
    const lines = Array.isArray(input?.lines) ? input.lines : [];
    const known = new Map();
    for (const d of Array.isArray(opts?.depts) ? opts.depts : []) {
      const s = deptClean(d, new Map());
      if (s) known.set(key(s), s);
    }
    const hits = [], roomCounts = new Map();
    let student = lines.slice(0, 4).some(s => clean(s).length < 40 && TITLE.test(clean(s))), skipped = 0, staffDept = false;
    function add(p, dept, room, table, row, col, mode) {
      hits.push({ ...p, dept, room, table, row, col, mode });
      if (mode === 'header' && dept) staffDept = true;
      if (mode === 'header' && room) {
        if (!roomCounts.has(room)) roomCounts.set(room, new Set());
        roomCounts.get(room).add(p.name);
      }
    }

    tables.forEach((table, ti) => {
      if (!Array.isArray(table)) return;
      const rows = table.map(r => Array.isArray(r) ? Array.from(r, clean) : []);
      const usable = new Set(), labeledCols = new Set();
      let active = null, ctxDept = '';
      const nearest = (arr, n) => arr.reduce((best, c) =>
        best < 0 || Math.abs(c - n) < Math.abs(best - n) ? c : best, -1);
      function headers(r) {
        const out = { n: [], d: [], g: [], c: [], a: [], b: [], u: [], v: [] };
        r.forEach((s, c) => {
          const k = hkey(s);
          if (NAME.has(k)) { out.n.push(c); if (/\(부\)/.test(key(s))) out.v.push(c); }
          if (DEPT.has(k)) out.d.push(c);
          if (DUTY.has(k)) out.u.push(c);
          if (k === '학년') out.g.push(c);
          if (ROOM.has(k)) out.c.push(c);
          if (k === '담임' || k === '담임교사' || k === '담임성명') out.a.push(c);
          if (/^부담임(?:교사|성명)?$/.test(k)) out.b.push(c);
        });
        return out;
      }
      const valid = h => h.n.length || (h.a.length && (h.g.length || h.c.some(c => !h.a.includes(c)) || h.b.length));
      function combined(a, b) {
        return Array.from({ length: Math.max(a.length, b.length) }, (_, i) => {
          const x = key(a[i]), y = key(b[i]), joined = x + y;
          if (!x || !y || x === y) return y || x;
          if (NAME.has(joined) || DEPT.has(joined) || ROOM.has(joined) || /^(?:부담임|담임교사|담임성명|학년)$/.test(joined))
            return joined;
          const h = headers([y]);
          return Object.values(h).some(v => v.length) || STUDENT.test(y) ? y : x;
        });
      }

      rows.forEach((row, ri) => {
        if (usable.has(ri)) return;
        const nonempty = row.filter(Boolean);
        if (nonempty.some(s => STUDENT.test(key(s))) || (ri < 3 && nonempty.length <= 2 && nonempty.some(s => s.length < 40 && TITLE.test(s)))) student = true;
        if (nonempty.length && new Set(nonempty).size === 1) { const td = chartDept(nonempty[0], known); if (td) { ctxDept = td; return; } }
        const h = headers(row), below = rows[ri + 1] || [], bh = headers(below);
        const combo = headers(combined(row, below));
        const lowerHeader = Object.values(bh).some(a => a.length) ||
          row.some((s, c) => s && below[c] && (() => {
            const j = key(s) + key(below[c]);
            return NAME.has(j) || DEPT.has(j) || ROOM.has(j) || STUDENT.test(j);
          })());
        const extra = Object.keys(combo).some(k => combo[k].some(c => !h[k].includes(c)));
        const two = lowerHeader && valid(combo) && extra && (!valid(bh) || valid(h) || Object.values(h).some(a => a.length));
        if (two || valid(h)) {
          active = two ? combo : h;
          usable.add(ri);
          if (two) {
            usable.add(ri + 1);
            if (combined(row, below).some(s => STUDENT.test(key(s)))) student = true;
          }
          return;
        }
        if (!active || !nonempty.length) return;
        const { n, d, g, c, a, b, u, v = [] } = active;
        const per = n.length > 1 && n.every((x, i) => !i || x - n[i - 1] === n[1] - n[0]) ? n[1] - n[0] : 0;
        const lead = per > 1 && [d, g, c, u].some(arr => arr.some(x => x < n[0]));
        let count = 0, attempted = false;
        for (const [i, col] of n.entries()) {
          if (!row[col]) continue;
          attempted = true;
          const left = i ? n[i - 1] : -1, right = n[i + 1] ?? Infinity;
          // (부서·직책·이름)처럼 같은 묶음이 옆으로 되풀이되면, 그 이름이 속한 묶음 안의 칸만 쓴다
          const own = arr => {
            if (per) { const blk = arr.filter(x => lead ? x > col - per && x < col : x > col && x < col + per); if (blk.length) return blk; }
            return arr.filter(x => x > left && x < right && nearest(n, x) === col);
          };
          const dc = nearest(own(d), col), gc = nearest(own(g), col);
          const rc = nearest(own(c), col), uc = nearest(own(u), col);
          const own_ = deptClean(row[dc], known), dept = own_ || chartDept(row[uc], known) || ctxDept;
          const room = classRoom(row[rc], row[gc]), raw = rc >= 0 && !room && /\d/.test(row[rc]) ? row[rc].replace(/\s+/g, ' ').slice(0, 20) : '';
          for (const p of names(row[col], true, known)) { add({ ...p, w: own_ ? 3 : v.includes(col) ? 0.25 : 1, hint: raw }, dept, room, ti, ri, col, 'header'); count++; }
        }
        for (const col of a) {
          const rc = nearest(c.filter(x => !a.includes(x)), col), gc = nearest(g, rc < 0 ? col : rc);
          if (!row[col] || classRoom(row[col], row[gc])) continue;
          const room = classRoom(row[rc], row[gc]);
          if (!room && n.length) continue;
          attempted = true;
          for (const p of names(row[col], true, known)) { add(p, '', room, ti, ri, col, 'header'); count++; }
        }
        for (const col of b) if (row[col]) {
          attempted = true;
          for (const p of names(row[col], true, known)) { add(p, '', '', ti, ri, col, 'header'); count++; }
        }
        if (attempted) {
          usable.add(ri);
          if (!count) skipped++;
        }
      });

      rows.forEach((row, ri) => {
        const gs = row.flatMap((s, c) => { const m = /^([1-3])학년/.exec(key(s)); return m ? [[c, m[1]]] : []; });
        const sub = rows[ri + 1] || [];
        if (!gs.length || !sub.some(s => key(s) === '정담임')) return;
        usable.add(ri); usable.add(ri + 1);
        for (let r = ri + 2; r < rows.length; r++) {
          const n = /^\d{1,2}$/.test(key(rows[r][0])) ? +key(rows[r][0]) : 0;
          if (!n) { if (rows[r].some(Boolean) && !rows[r].some(s => /^\(\d담임\)$/.test(key(s)))) break; continue; }
          usable.add(r);
          for (const [c, g] of gs) if (key(sub[c]) === '정담임' || key(sub[c]) === '부담임')
            for (const p of names(rows[r][c], true, known)) add(p, '', key(sub[c]) === '정담임' ? `${g}-${n}` : '', ti, r, c, 'matrix');
        }
      });

      rows.forEach((row, ri) => {
        if (usable.has(ri)) return;
        for (const reverse of [false, true]) {
          const columnKey = reverse ? grade : cls, rowKey = reverse ? cls : grade;
          const columnSuffix = reverse ? /학년$/ : /반$/;
          const rowSuffix = reverse ? /반$/ : /학년$/;
          const axes = row.flatMap((s, c) => columnSuffix.test(key(s)) && columnKey(s) ? [[c, columnKey(s)]] : []);
          if (!axes.length) continue;
          for (let r = ri + 1; r < rows.length && !usable.has(r); r++) {
            const line = rows[r], label = line.slice(0, axes[0][0]).find(s => rowSuffix.test(key(s)) && rowKey(s));
            if (!label) break;
            let added = false;
            for (const [c, x] of axes) for (const p of names(line[c], false, known)) {
              add(p, '', reverse ? `${x}-${rowKey(label)}` : `${rowKey(label)}-${x}`, ti, r, c, 'matrix');
              added = true;
            }
            if (added) usable.add(r);
          }
        }
      });

      rows.forEach((row, ri) => {
        if (usable.has(ri)) return;
        const labels = row.flatMap((s, c) => {
          const d = chartDept(s, known);
          return d ? [[c, d]] : [];
        });
        const headerCols = rows[ri + 1]?.flatMap((s, c) => NAME.has(key(s)) ? [c] : []) || [];
        for (const [i, [c, dept]] of labels.entries()) {
          const next = labels[i + 1]?.[0] ?? row.length;
          let added = false;
          const candidates = labels.length === 1 && c > 0 && !row.slice(c + 1).some(Boolean)
            ? row.slice(0, c).map((_, j) => j) : row.slice(c + 1, next).map((_, j) => c + 1 + j);
          for (const j of candidates) for (const p of names(row[j], false, known)) {
            add(p, dept, '', ti, ri, j, 'chart');
            added = true;
          }
          if (added) continue;
          const cols = headerCols.filter(j => j >= c && j < next);
          for (const col of cols.length ? cols : [c]) {
            const marker = `${ri}/${col}`;
            if (labeledCols.has(marker)) continue;
            labeledCols.add(marker);
            for (let r = ri + (cols.length ? 2 : 1); r < rows.length; r++) {
              if (chartDept(rows[r][c], known)) break;
              if (!rows[r].some(Boolean)) break;
              if (usable.has(r) && !cols.length) break;
              for (const p of names(rows[r][col], false, known))
                add(p, dept, '', ti, r, col, 'chart');
            }
          }
        }
      });
    });

    if (!staffDept && [...roomCounts.values()].some(group => group.size > 3)) student = true;
    if (student) return { people: [], student, skipped };
    hits.sort((a, b) => a.table - b.table || a.row - b.row || a.col - b.col);
    const found = new Set(hits.map(p => p.name));
    lines.forEach((line, ri) => {
      const s = clean(line);
      if (!s || s.length > 300) return;
      const colon = s.search(/[:：]/);
      const label = colon >= 0 ? chartDept(s.slice(0, colon), known) : '';
      if (label) {
        for (const p of names(s.slice(colon + 1), false, known))
          if (!found.has(p.name)) add(p, label, '', tables.length, ri, 0, 'line');
        return;
      }
      const m = /^([가-힣]{2,5}|[가-힣](?: [가-힣]){1,4})\s+(.+)$/.exec(s);
      if (!m) return;
      const p = person(m[1], false, known);
      if (!p || found.has(p.name)) return;
      const tail = /(?:^|\s)([1-3]\s*(?:[-/.]|학년)\s*\d{1,2}(?:\s*반)?)$/.exec(m[2]);
      const dept = chartDept(tail ? m[2].slice(0, tail.index) : m[2], known);
      if (dept) add(p, dept, tail ? normRoom(tail[1]) : '', tables.length, ri, 0, 'line');
    });

    const people = [], byName = new Map();
    for (const hit of hits) {
      let e = byName.get(hit.name);
      if (!e) { e = { name: hit.name, depts: new Map(), rooms: new Set(), check: hit.check || '', hint: '' }; byName.set(hit.name, e); people.push(e); }
      if (hit.dept) e.depts.set(hit.dept, (e.depts.get(hit.dept) || 0) + (hit.w || 1));
      if (hit.room) e.rooms.add(hit.room);
      if (hit.hint) e.hint = hit.hint;
      if (!hit.check) e.check = e.check === '이름인지 확인' ? '' : e.check;
    }
    for (const e of people) {
      const ds = [...e.depts].sort((a, b) => /팀$/.test(a[0]) - /팀$/.test(b[0]) || b[1] - a[1]);
      e.dept = ds[0]?.[0] || '';
      if (ds.length > 1 && ds[1][1] === ds[0][1]) e.check ||= '부서가 여러 곳: ' + ds.slice(0, 3).map(x => x[0]).join(', ');
      e.room = e.rooms.size === 1 ? [...e.rooms][0] : '';
      if (e.rooms.size > 1) e.check ||= '담임 반이 여러 개: ' + [...e.rooms].join(', ');
      if (!e.room && e.hint) e.check ||= '담임 반을 적어 주세요 (원본: ' + e.hint + ')';
    }
    const full = [...new Set(people.map(e => e.dept).filter(Boolean)), ...known.values()];
    for (const e of people) {
      const longer = [...new Set(full.filter(d => d !== e.dept && d.endsWith(e.dept)))];
      if (e.dept && longer.length === 1) e.dept = longer[0];
    }
    // 한 문서 안에서 "스마트팜과"·"스마트팜부"처럼 끝 글자만 다르게 쓴 부서는 많이 쓴 쪽 하나로 맞춘다
    const stem = d => d.replace(/(?:부|과)$/, ''), tally = new Map();
    for (const e of people) if (e.dept) tally.set(e.dept, (tally.get(e.dept) || 0) + 1);
    for (const e of people) {
      if (!e.dept || known.has(key(e.dept))) continue;
      const best = [...tally].filter(([d]) => d !== e.dept && stem(d) === stem(e.dept)).sort((a, b) => b[1] - a[1] || /부$/.test(b[0]) - /부$/.test(a[0]))[0];
      const mine = tally.get(e.dept) || 0;
      if (best && (best[1] > mine || (best[1] === mine && /부$/.test(best[0])))) e.dept = best[0];
    }
    const rooms = new Set(), mostly = people.filter(p => p.dept).length > people.length / 2;
    return { people: people.map(({ name, dept, room, check }) => {
      if (!dept && mostly && !check) check = '부서 없음';
      if (room && rooms.has(room)) check = '같은 반 담임이 둘입니다';
      if (room) rooms.add(room);
      return { name, dept, room, check };
    }), student, skipped };
  }

  window.Roster = { read, analyze, normRoom, EXTS, inflate };
})();