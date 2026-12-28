'use strict';
// Looks up the numbers of the report in the Excel file. Runs on the paragraphs from docx.js and the sheets from sheet.js.
// A number is found when a cell, or the mean, SD or sum of a column (mean or SD of a row), rounds to it. That says the number exists, not that it is the right one.
// Only in a table whose row name and column name are both in Excel does it know which cell belongs to which number.
const Numbers = (() => {
  const SKIP = /inleiding|introduc|theor|method|materia|voorwoord|preface|afkorting|abbrev|begrippen|literatu|referen|bronnen|bibliogra|bijlage|appendi|inhoud|contents/i, KEEP = /result|bevinding|finding/i;
  const NOTVALUE = /(?:\b(?:figuur|figuren|fig|figure|figures|tabel|tabellen|table|tables|paragraaf|hoofdstuk|section|chapter|bijlage|appendix|versie|version|release|formule|vergelijking|equation|stap|step|kit|spss|excel|office|windows|prism|graphpad)\.?\s*|[<>≤≥]\s*|\b[vV]\.?)$/i;
  const RAW = /(?<![\p{L}\d.,:/_\\]|\p{L}[-‑–]|\d[-‑–:/])([-−–]?)(\d+(?:[.,\u00a0\u202f\u2009]\d+)*)(?:\s*[×x·*]\s*10(?:([⁻⁺]?[⁰¹²³⁴-⁹]+)|\^\s*([-−–]?\d+))|[eE]([-+−]?\d+))?(?![\p{L}\d]*[:/]\d)/gu;
  const RANGE = /(?<=\d\s?[-–]\s?)(\d+[.,]\d+)(?!\d|[.,]\d)/gu; // the second number in 2,1–3,4
  const SUP = '⁰¹²³⁴⁵⁶⁷⁸⁹';
  const unit = new RegExp(`^[ \\u00a0\\u2009\\u202f]?(?:${[...Check.UNITS.keys()].sort((a, b) => b.length - a.length).map((u) => u.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')).join('|')})(?![\\p{L}\\d])`, 'u');

  // '1.234' can be 1234 or 1.234, so a written number may have two readings: { v, d } with d decimals.
  function readings(s) {
    const marks = s.match(/\D/g) || [], groups = s.split(/\D/), last = marks[marks.length - 1];
    const threes = (g) => g[0].length <= 3 && g[0] !== '0' && g.slice(1).every((x) => x.length === 3);
    const whole = { v: +groups.join(''), d: 0 }, dec = { v: +(groups.slice(0, -1).join('') + '.' + groups[groups.length - 1]), d: groups[groups.length - 1].length };
    if (!marks.length) return [whole];
    if (!/[.,]/.test(last)) return threes(groups) ? [whole] : [];
    if (marks.length === 1) return threes(groups) ? [dec, whole] : [dec];
    if (new Set(marks).size === 1) return threes(groups) ? [whole] : []; // 3.2.1 is not a number
    return new Set(marks.slice(0, -1)).size === 1 && marks[0] !== last && threes(groups.slice(0, -1)) ? [dec] : [];
  }
  const digits = (s) => s.replace(/\D/g, '').replace(/^0+/, '');

  function inText(raw) { // every number in a piece of text
    const text = raw.replace(/μ/g, 'µ').replace(/https?:\S+|www\.\S+|\bdoi:\S+/gi, (u) => ' '.repeat(u.length)), out = [];
    const push = (s, all, sign, n, exp) => {
      const e = s + all.length, after = text.slice(e), before = text.slice(0, s), power = exp ? +exp.replace(/[⁰¹²³⁴-⁹]/g, (c) => SUP.indexOf(c)).replace('⁻', '-').replace('⁺', '').replace(/[−–]/, '-') : 0;
      const reads = readings(n).map((x) => ({ v: (sign ? -1 : 1) * x.v * 10 ** power, step: 10 ** (power - x.d) }));
      if (!reads.length || NOTVALUE.test(before)) return;
      const u = after.match(unit)?.[0].trim();
      out.push({ s, e, text: text.slice(s, e), n, reads, pct: u === '%', measured: /[.,]\d/.test(n) || !!exp || !!u || /^\s*±/.test(after) || /±\s*$/.test(before) });
    };
    for (const m of text.matchAll(RAW)) push(m.index, m[0], m[1], m[2], m[3] || m[4] || m[5]);
    for (const m of text.matchAll(RANGE)) if (!out.some((x) => x.s < m.index + m[0].length && x.e > m.index)) push(m.index, m[0], '', m[1]);
    return out.sort((a, b) => a.s - b.s);
  }

  // Replicates next to each other, not a sample number beside a mass beside a pH.
  const alike = (run) => { const v = run.map((x) => Math.abs(x.v)); return v.length <= 12 && Math.min(...v) > 0 && Math.max(...v) <= 3 * Math.min(...v); };
  // Everything that can be found: cells first, then what follows from a column or row. Sorted on value for quick lookup.
  function pool(files) {
    const cells = [], made = [];
    const several = files.length > 1;
    for (const f of files) for (const sh of f.sheets) {
      const where = [several && f.name, (f.sheets.length > 1 || !several) && sh.name].filter(Boolean).join(', ');
      const cols = new Map(), rows = new Map(), names = new Map();
      for (const c of sh.cells) {
        if (c.v === undefined) { names.set(c.c + ',' + c.r, c.t); continue; }
        const at = Sheet.at(c.r, c.c);
        cells.push({ v: c.v, at, where });
        if (c.pct) cells.push({ v: c.v * 100, at, where, pct: true });
        for (const [m, k, i] of [[cols, c.c, c.r], [rows, c.r, c.c]]) m.has(k) ? m.get(k).push([i, c]) : m.set(k, [[i, c]]);
      }
      for (const [isCol, map] of [[true, cols], [false, rows]]) for (const [, list] of map) {
        list.sort((a, b) => a[0] - b[0]);
        for (let i = 0; i < list.length;) {
          let j = i + 1;
          while (j < list.length && list[j][0] === list[j - 1][0] + 1) j++;
          const run = list.slice(i, j).map((x) => x[1]), n = run.length;
          i = j;
          if (n < 2 || !isCol && !alike(run)) continue;
          const sum = run.reduce((a, x) => a + x.v, 0), mean = sum / n, sd = Math.sqrt(run.reduce((a, x) => a + (x.v - mean) ** 2, 0) / (n - 1));
          const at = `${Sheet.at(run[0].r, run[0].c)}:${Sheet.at(run[n - 1].r, run[n - 1].c)}`;
          for (const [stat, v] of [['mean', mean], ['sd', sd], ...(isCol ? [['sum', sum]] : [])]) for (const pct of run.every((x) => x.pct) ? [false, true] : [false]) made.push({ v: pct ? v * 100 : v, at, where, stat, pct, col: isCol });
        }
      }
    }
    for (const x of [cells, made]) x.sort((a, b) => a.v - b.v);
    return { cells, made, means: made.filter((x) => x.stat === 'mean' && x.col) };
  }

  function near(list, v, step) { // the cells that round to v
    const tol = step / 2 * (1 + 1e-9) + Math.abs(v) * 1e-12, out = [];
    let lo = 0, hi = list.length;
    while (lo < hi) { const m = (lo + hi) >> 1; if (list[m].v < v - tol) lo = m + 1; else hi = m; }
    for (; lo < list.length && list[lo].v <= v + tol; lo++) out.push(list[lo]);
    return out;
  }
  const closest = (list, v) => list.reduce((a, b) => Math.abs(b.v - v) < Math.abs(a.v - v) ? b : a);

  function find(x, p) {
    for (const list of [p.cells, p.made]) {
      for (const r of x.reads) {
        let hit = near(list, r.v, r.step);
        if (hit.length) return { ref: closest(hit, r.v), n: hit.length };
        if (x.pct && (hit = near(list, r.v / 100, r.step / 100)).length) return { ref: closest(hit, r.v / 100), n: hit.length };
      }
    }
    return null;
  }

  // What could have gone wrong? Only when exactly one value in Excel explains it, because in a large file everything resembles something.
  function guess(x, p) {
    const one = (tries) => { // tries: [value, step, extra]
      const hits = tries.flatMap(([v, step, k]) => [p.cells, p.means].flatMap((l) => near(l, v, step)).map((ref) => ({ ref, k })));
      return hits.length && hits.every((h) => Math.abs(h.ref.v - hits[0].ref.v) <= 1e-9 * Math.abs(hits[0].ref.v)) ? hits[0] : null;
    };
    const { v, step } = x.reads[0], size = digits(x.n).length;
    if (size < 2) return null;
    const sign = one([[-v, step]]);
    if (sign) return { key: 'numSign', ...sign };
    if (size < 3) return null;
    // cut off instead of rounded: the cell lies between v and v + 1 step
    const cut = one([[v + (v < 0 ? -1 : 1) * step * 0.75, step / 2 * 0.999]]);
    if (cut) return { key: 'numCut', ...cut };
    const shift = one([-3, -2, -1, 1, 2, 3].map((k) => [v * 10 ** k, step * 10 ** k, k]));
    if (shift) return { key: 'numShift', ...shift };
    const raw = String(Math.round(Math.abs(v) / step)), scale = (s) => [Math.sign(v) * +s * step, step];
    const swaps = [], typos = [];
    for (let i = 0; i < raw.length; i++) {
      if (i && raw[i] !== raw[i - 1]) swaps.push(scale(raw.slice(0, i - 1) + raw[i] + raw[i - 1] + raw.slice(i + 1)));
      for (let d = i ? 0 : 1; d < 10; d++) if (+raw[i] !== d) typos.push(scale(raw.slice(0, i) + d + raw.slice(i + 1)));
    }
    const swap = one(swaps);
    if (swap) return { key: 'numSwap', ...swap };
    const typo = one(typos);
    return typo && { key: 'numTypo', ...typo };
  }

  const norm = (s) => String(s).toLowerCase().replace(/[([][^)\]]*[)\]]/g, ' ').replace(/[\s.:_*-]+/g, ' ').trim();
  const unitOf = (s) => (String(s).match(/[([]([^)\]]*)[)\]]/)?.[1] || '').replace(/μ/g, 'µ').replace(/\s/g, '').toLowerCase();
  // The cells in Excel that sit in the row and column with these names.
  function index(files) {
    const sheets = files.flatMap((f) => f.sheets.map((sh) => {
      const names = new Map(), grid = new Map();
      for (const c of sh.cells) {
        const k = norm(c.t ?? c.raw ?? c.v);
        grid.set(c.r + ',' + c.c, c);
        if (k) names.has(k) ? names.get(k).push(c) : names.set(k, [c]);
      }
      return { names, grid, where: [files.length > 1 && f.name, (f.sheets.length > 1 || files.length === 1) && sh.name].filter(Boolean).join(', ') };
    }));
    return (row, col) => {
      const out = new Map();
      if (!norm(row) || !norm(col)) return [];
      for (const s of sheets) for (const h of s.names.get(norm(col)) || []) {
        if (h.t === undefined || unitOf(h.t) !== unitOf(col)) continue;
        for (const l of s.names.get(norm(row)) || []) {
          const c = l.r > h.r && l.c < h.c && s.grid.get(l.r + ',' + h.c);
          if (c && c.v !== undefined) out.set(s.where + c.r + ',' + c.c, { v: c.v, pct: c.pct, at: Sheet.at(c.r, c.c), where: s.where });
        }
      }
      return [...out.values()];
    };
  }

  function run(files, blocks, list) {
    const p = pool(files), look = index(files), findings = [], found = [], lost = new Map(), shifts = new Map();
    let off = false, compared = 0, skipped = 0;
    const tables = new Map(); // id -> rows -> cells -> text
    blocks.forEach((b) => { if (b.table === undefined) return; const t = tables.get(b.table) || tables.set(b.table, []).get(b.table), r = t[b.row] ||= []; r[b.cell] = [r[b.cell], b.text].filter(Boolean).join(' '); });
    const add = (level, key, v, places) => findings.push({ cat: 'num', level, key, v, places });
    const level1 = Math.min(...blocks.filter((b) => b.kind === 'heading').map((b) => b.level));
    blocks.forEach((b, i) => {
      if (b.kind === 'heading') { if (b.level === level1) off = SKIP.test(b.text) && !KEEP.test(b.text); return; }
      if (b.kind === 'toc' || b.kind === 'bibl' || b.kind === 'title' || list && i >= list.from && i < list.to) return;
      const inTable = b.table !== undefined, rows = inTable && tables.get(b.table);
      if (inTable && (b.cell === 0 || b.row === 0)) return;
      const all = inText(b.text), only = inTable && all.length === 1 && !/\p{L}/u.test((b.text.slice(0, all[0].s) + b.text.slice(all[0].e).replace(unit, '')).replace(/\S*[%°µ/]\S*/g, ''));
      for (const x of all) {
        if (!x.measured && !inTable || inTable && !x.measured && !only) continue;
        if (/^(?:0|100)$/.test(x.n) && x.pct) continue;
        if (off) { skipped++; continue; }
        compared++;
        const place = { b: i, s: x.s, e: x.e };
        if (inTable && /%/.test(rows[0]?.[b.cell] || '')) x.pct = true;
        if (only && rows[b.row].length === rows[0]?.length) {
          const row = rows[b.row][0], col = rows[0][b.cell], cells = look(row || '', col || '');
          const fits = (c) => x.reads.some((r) => near([c], r.v, r.step).length || (c.pct || x.pct) && near([{ v: c.v * 100 }], r.v, r.step).length);
          const same = cells.find(fits);
          if (same) { found.push({ x: x.text, ref: same, n: 1, sure: true }); continue; }
          if (cells.length === 1) { add('fix', 'numCell', { x: x.text, row, col, ref: cells[0] }, [place]); continue; }
        }
        const hit = find(x, p);
        if (hit) { found.push({ x: x.text, ...hit }); continue; }
        const g = guess(x, p);
        if (!g) { lost.has(x.text) ? lost.get(x.text).push(place) : lost.set(x.text, [place]); continue; }
        if (g.key === 'numShift') { const s = shifts.get(g.k) || shifts.set(g.k, []).get(g.k); s.push({ x: x.text, ref: g.ref, place }); continue; }
        const old = findings.find((f) => f.key === g.key && f.v.x === x.text);
        if (old) old.places.push(place); else add('check', g.key, { x: x.text, ref: g.ref }, [place]);
      }
    });
    for (const s of shifts.values()) add('check', s.length > 1 ? 'numShifts' : 'numShift', { x: s[0].x, ref: s[0].ref, ...(s.length > 1 && { n: s.length }) }, s.map((y) => y.place));
    if (lost.size) add('check', 'numLost', { n: lost.size, list: [...lost.keys()] }, [...lost.values()].flat());
    const first = (f) => f.places[0].b * 1e6 + f.places[0].s;
    findings.sort((a, b) => (a.key === 'numLost') - (b.key === 'numLost') || first(a) - first(b));
    return { findings, found, stats: { compared, foundNumbers: found.length, skipped, empty: files.reduce((n, f) => n + f.sheets.reduce((m, s) => m + s.empty, 0), 0) } };
  }
  return { run, readings, inText };
})();
if (typeof module !== 'undefined') module.exports = Numbers;
