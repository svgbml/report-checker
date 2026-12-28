'use strict';
// The three checks. Input: the paragraphs from docx.js. Output: findings { cat, level, key, v, places: [{ b, s, e }] }
// where b is the paragraph index and s..e the characters. level 'fix' = almost certainly wrong, 'check' = have a look.
const Check = (() => {
  const Y = String.raw`(?:(?:1[5-9]|20)\d\d[a-z]?(?![\d\p{L}])|[zn]\.\s?d\.(?:-[a-z])?|in druk|in press)`;
  const YEARS = `${Y}(?:\\s*(?:,|en|and|&)\\s*${Y})*`;
  const PART = String.raw`(?:van|von|de|den|der|het|ter|ten|te|la|le|du|di|da|del|della|dos|bin|ibn|al|el|op|in|voor|for|of|on|'t|’t|the)`;
  const SMALL = /^(?:(?:van|von|de|den|der|het|ter|ten|te|la|le|du|di|da|del|della|dos|op|in|the|'t|’t)\s+)+/;
  const ETAL = /[\s,]*(?:\bet\.? al\b\.?|\be\.\s?a\.|\bc\.\s?s\.|\ben anderen\b|\band others\b|\band colleagues\b|\ben collega['’]?s\b).*$/i;
  const MONTH = /^(?:\d{1,2}\s+)?(?:januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december|january|february|march|may|june|july|august|october)\b/i;
  const NOTNAME = /^(?:figuur|fig|figure|tabel|table|afbeelding|grafiek|bijlage|appendix|hoofdstuk|chapter|paragraaf|versie|version|microsoft|windows|office|excel|word)\b/i;
  const LEAD = /^\s*(?:(?:zie|zie ook|see|see also|vgl\.|cf\.|bijv\.|bijvoorbeeld|e\.g\.,?|i\.e\.,?|o\.a\.|onder andere|aangepast (?:van|naar|uit)|adapted from|overgenomen (?:uit|van)|reprinted from|gebaseerd op|based on|afkomstig (?:van|uit)|naar|uit|from|volgens|bron:|source:)\s+)+/i;
  const STARTERS = /^(?:Volgens|In|Uit|Ook|Als|Zoals|Door|Bij|Met|Naar|Toen|Zowel|Zo|Dit|Deze|Daarnaast|Echter|Hierin|Een|Het|According|As|By|From|However|While|Both|Similarly|Although|Since|When|This|These|To|With|Zie|See)\s+(?:to\s+)?/;
  const REFHEAD = /^(?:(?:hoofdstuk|chapter)?\s*[\d.]+\s*)?(?:literatuur(?:lijst|opgave|verwijzingen)?|bronnen(?:lijst)?|bronvermelding(?:en)?|referenties?|referentielijst|bibliografie|geraadpleegde (?:bronnen|literatuur)|references?|reference list|bibliography|works cited|literature(?: cited)?)\s*:?\s*$/i;
  const APPENDIX = /^(?:[\d.]+\s*)?(?:bijlagen?|appendix|appendices)\b.{0,100}$/i;

  const norm = (s) => s.normalize('NFD').replace(/\p{M}/gu, '').replace(/ß/g, 'ss').toLowerCase().replace(/[^\p{L}\d& ]+/gu, ' ').replace(/\s+/g, ' ').trim();
  const nameKey = (s) => norm(s).replace(SMALL, '');
  const yearKey = (y) => /^[zn]\./.test(y) ? 'nd' + (y.match(/-([a-z])$/)?.[1] || '') : /^in/.test(y) ? 'press' : y;
  const baseYear = (k) => k.replace(/^(\d{4}|nd).*/, '$1');
  const made = new Map();
  const re = (s, f = 'gu') => { // compiled once; always used from the start of the text
    const k = f + s;
    if (!made.has(k)) made.set(k, new RegExp(s, f));
    const r = made.get(k);
    r.lastIndex = 0;
    return r;
  };
  const years = (s) => [...s.matchAll(re(Y))].map((m) => yearKey(m[0]));

  function near(a, b) { // at most 2 typos, 1 in short names
    const max = Math.min(a.length, b.length) < 6 ? 1 : 2;
    if (Math.abs(a.length - b.length) > max || a.length < 4) return false;
    let row = Array.from({ length: b.length + 1 }, (_, i) => i);
    for (let i = 1; i <= a.length; i++) {
      const next = [i];
      for (let j = 1; j <= b.length; j++) next[j] = Math.min(row[j] + 1, next[j - 1] + 1, row[j - 1] + (a[i - 1] !== b[j - 1]));
      row = next;
    }
    return row[b.length] <= max;
  }

  // ---------- sources ----------
  function findList(blocks) {
    const body = blocks.map((b, i) => ({ b, i })).filter(({ b }) => !b.note && b.kind !== 'toc');
    const heads = body.filter(({ b }) => b.table === undefined && REFHEAD.test(b.text.trim()));
    const head = heads.filter(({ b }) => b.kind === 'heading').pop() || heads.pop();
    const bibl = body.filter(({ b }) => b.kind === 'bibl' && b.text.trim());
    if (!head) return bibl.length ? { from: bibl[0].i, to: bibl[bibl.length - 1].i + 1 } : null;
    let to = blocks.length;
    for (let i = head.i + 1; i < blocks.length; i++) {
      const b = blocks[i];
      if (b.note || (b.kind === 'heading' && !(head.b.kind === 'heading' && b.level > head.b.level)) || APPENDIX.test(b.text.trim()) && !re(Y).test(b.text)) { to = i; break; }
    }
    return { from: head.i, to, head: head.i };
  }

  function parseEntry(text) {
    const paren = text.match(re(String.raw`\(\s*(${Y})[^)]*\)`, 'u')), loose = paren || text.match(re(String.raw`(?:^|[\s.,;])(${Y})(?=[\s.,;:]|$)`, 'u'));
    const ref = { year: loose ? yearKey(loose[1]) : null, surnames: [], abbr: [] };
    let who = (loose && loose.index > 1 ? text.slice(0, loose.index) : text.split(/\.\s|,/)[0]).trim();
    for (const m of who.matchAll(/[([]([\p{L}\d&-]{2,12})[)\]]/gu)) ref.abbr.push(norm(m[1]));
    who = who.replace(/[([][^)\]]*[)\]]/g, ' ').replace(/[\s.,]+$/, '');
    for (const m of (who + '.').matchAll(/([^,&]+?),\s*((?:\p{Lu}\p{L}{0,2}\.[\s-]*)+)/gu)) ref.surnames.push(nameKey(m[1].replace(/^[\s.…]*(?:(?:en|and)\s+)?/, '')));
    if (!ref.surnames.length) for (const m of who.matchAll(/(?:^|,\s*|\s(?:en|and|&)\s+)([\p{L}'’ -]+?)\s\p{Lu}{1,3}(?=,|$|\s(?:en|and|&)\s)/gu)) ref.surnames.push(nameKey(m[1])); // Jansen PA, Bakker L
    ref.person = ref.surnames.length > 0;
    ref.who = who;
    ref.full = nameKey(who);
    ref.first = ref.surnames[0] || nameKey(who.split(/,|&/)[0]);
    if (!ref.person) {
      const caps = who.match(/(?<![\p{L}])\p{Lu}/gu) || [];
      const short = caps.join('').toLowerCase();
      if (caps.length > 1) ref.abbr.push(short, short.replace(/^ios$/, 'iso')); // ISO is not in the order of its name
    }
    const raw = loose && loose.index > 1 ? text.slice(0, loose.index).trim() : who, short = raw.length > 60 ? raw.slice(0, 57) + '…' : raw;
    ref.label = ref.year ? `${short} (${loose[1]})` : text.slice(0, 60);
    return ref;
  }

  function entriesOf(blocks, list) {
    const out = [];
    for (let i = list.from; i < list.to; i++) {
      const b = blocks[i], text = b.text.trim();
      if (i === list.head || !text || b.kind === 'heading' || b.kind === 'toc') continue;
      const hasYear = re(Y).test(text), last = out[out.length - 1];
      if (last && !hasYear && !b.numbered && /^(?:https?:|www\.|doi|geraadpleegd|retrieved)/i.test(text)) continue; // address on its own line
      const own = text.match(/^\[?(\d{1,3})(?:\]|[.)](?=\s)|\t)\s*/);
      if (!hasYear && !own && !b.numbered && text.length < 40) continue; // "Websites"
      const rest = own ? text.slice(own[0].length) : text, s = b.text.indexOf(text);
      out.push({ ...parseEntry(rest), n: own ? +own[1] : out.length + 1, numbered: !!own || !!b.numbered, place: { b: i, s, e: s + text.length } });
    }
    return out;
  }

  // Does the cited name fit this reference? 2 = also the second author fits, 1 = first author fits, 0 = no.
  function fits(ref, name) {
    const etal = ETAL.test(name), clean = name.replace(ETAL, '').replace(/[[(][^\])]*[\])]/g, ' ').replace(/^["'“‘”’]+|["'“‘”’]+$/g, '').replace(/['’]s?$/, '');
    const full = nameKey(clean), parts = clean.split(/,|&|\s(?:en|and)\s/).map(nameKey).filter(Boolean);
    if (!full) return 0;
    if (full === ref.full || ref.abbr.includes(full) || ref.abbr.includes(norm(clean))) return 2;
    if (!ref.person) return ref.full && (full.length > 3 && ref.full.startsWith(full + ' ') || ref.full.length > 3 && full.startsWith(ref.full + ' ')) ? 2 : 0;
    if (parts[0] !== ref.first) return 0;
    if (parts.length === 1) return etal || ref.surnames.length === 1 ? 2 : 1;
    return ref.surnames.includes(parts[1]) ? 2 : 1;
  }

  function citations(blocks, skip) {
    const out = [];
    blocks.forEach((b, i) => {
      if (skip(i) || b.kind === 'heading') return;
      const body = b.text.replace(re(String.raw`\((\p{Lu}[\p{L}\d-]{1,11})\)(?=,\s*${Y})`), '[$1]'); // (Instituut (NFI), 2020)
      for (const m of body.matchAll(/\(([^()]*)\)/g)) {
        const inner = m[1], at = m.index + 1;
        if (!re(Y).test(inner)) continue;
        const run = inner.match(re(String.raw`^\s*(${YEARS})\s*(?:$|[,:;])`, 'u'));
        if (run) { // Jansen (2019)
          const from = Math.max(0, m.index - 160), before = body.slice(from, m.index).replace(/^\S+/, (w) => from ? ' '.repeat(w.length) : w);
          const nm = before.match(re(String.raw`(?:${PART}\s+)*\p{Lu}[\p{L}\p{M}'’-]*(?:,?\s+(?:${PART}|en|and|&|et\.? al\.?|e\.\s?a\.|c\.\s?s\.|\p{Lu}[\p{L}\p{M}'’-]*)(?![\p{L}]))*\.?\s*$`, 'u'));
          if (!nm) continue;
          const name = nm[0].trimEnd();
          for (const y of years(run[1])) out.push({ name, year: y, running: true, place: { b: i, s: from + nm.index, e: m.index + m[0].length } });
          continue;
        }
        let off = 0;
        for (const piece of inner.split(';')) {
          let text = piece, start = at + off;
          off += piece.length + 1;
          const drop = (n) => { text = text.slice(n); start += n; };
          const via = text.match(/^.*(?:geciteerd in|aangehaald in|geciteerd door|as cited in|cited in)\s+/i) || text.match(re(String.raw`^.*${Y},\s*in\s+(?=\p{Lu}|${PART}\s)`, 'u'));
          if (via) drop(via[0].length);
          else if (/persoonlijke|personal comm|mondelinge|interview/i.test(text)) continue; // not in the list, by APA rule
          while (text) {
            drop((text.match(LEAD) || [''])[0].length);
            const c = text.match(re(String.raw`^\s*(.+?)(,?)\s*(?<![\p{L}\d])(${YEARS})`, 'u'));
            if (!c) break;
            const name = c[2] ? c[1].trim().replace(re(String.raw`^(?:(?!${PART}\s)\p{Ll}[\p{L}.]*:?\s+)+(?=(?:${PART}\s+)*\p{Lu})`, 'u'), '') : c[1].trim(), s = start + c[0].indexOf(name);
            const looksName = re(String.raw`^["'“‘]?(?:${PART}\s+)*\p{Lu}`, 'u').test(name) && name.length < 160 && !MONTH.test(name) && !NOTNAME.test(name) && !/\d{1,2}\s\p{L}+$|[=<>]/u.test(name);
            if (looksName) for (const y of years(c[3])) out.push({ name, year: y, comma: !!c[2], place: { b: i, s, e: start + c[0].length } });
            drop(c[0].length);
            const tail = text.match(/^\s*,\s*(?:(?:pp?|blz|par|para|hfst|fig|figuur|tabel|table|hoofdstuk|chapter)\b\.?[^,]*(?:,\s*)?)?/i);
            if (!tail) break;
            drop(tail[0].length);
          }
        }
      }
    });
    return out;
  }

  function resolve(cite, refs) {
    const options = [cite.name]; // "Volgens Jansen (2019)": also try the name without its first words
    if (cite.running) for (const m of cite.name.matchAll(/\s+(?=\S)/g)) if (re(String.raw`^(?:${PART}\s+)*\p{Lu}`, 'u').test(cite.name.slice(m.index).trim())) options.push(cite.name.slice(m.index).trim());
    let other = null;
    for (const name of options) {
      const same = refs.map((r) => ({ r, f: fits(r, name) })).filter((x) => x.f);
      const top = Math.max(0, ...same.map((x) => x.f)), best = same.filter((x) => x.f === top);
      const exact = best.filter((x) => x.r.year === cite.year);
      if (exact.length) {
        const second = top === 1 && /,|&|\s(?:en|and)\s/.test(name.replace(ETAL, ''));
        return { name, refs: exact.map((x) => x.r), problem: second ? 'coauthor' : null };
      }
      const loose = best.filter((x) => x.r.year && baseYear(x.r.year) === baseYear(cite.year));
      if (loose.length) return { name, refs: loose.map((x) => x.r), problem: loose.length > 1 && cite.year === baseYear(cite.year) ? 'letter' : 'year' };
      const weaker = same.filter((x) => x.r.year === cite.year);
      if (weaker.length) return { name, refs: weaker.map((x) => x.r), problem: 'coauthor' };
      if (best.length && !other) other = { name, refs: best.map((x) => x.r), problem: 'year', unsure: true };
    }
    if (other) return other;
    for (const name of options) {
      const key = nameKey(name.replace(ETAL, '').split(/,|&|\s(?:en|and)\s/)[0]);
      const typo = refs.filter((r) => r.year === cite.year && (near(key, r.first) || near(nameKey(name), r.full)));
      if (typo.length) return { name, refs: typo, problem: 'spelling' };
    }
    const name = cite.running ? cite.name.replace(STARTERS, '') : cite.name;
    return { name, refs: [], problem: re(String.raw`\p{Lu}`, 'u').test(name) ? 'missing' : null };
  }

  const DIGIT = '⁰¹²³⁴⁵⁶⁷⁸⁹';
  const expand = (s) => { // "1, 3-5" -> [1, 3, 4, 5]
    const out = [];
    for (const m of s.matchAll(/(\d+)(?:\s*[-–⁻]\s*(\d+))?/g)) for (let n = +m[1]; n <= Math.min(+(m[2] || m[1]), +m[1] + 200); n++) out.push(n);
    return out;
  };
  function numeric(blocks, skip, how) {
    const list = String.raw`\d{1,3}(?:\s*[,;–-]\s*\d{1,3})*`, sup = `[${DIGIT}]+(?:[,⁻][${DIGIT}]+)*`;
    const rx = { square: re(String.raw`\[(${list})\]`), round: re(String.raw`(?<=[\p{L}\d.,;:)"”’%]\s?)\((${list})\)`), sup: re(String.raw`(?<=\p{Ll}{3}|[.,;:)"”’])(${sup})`) }[how], out = [];
    blocks.forEach((b, i) => {
      if (skip(i) || b.kind === 'heading') return;
      for (const m of b.text.matchAll(rx)) {
        if (/(?:vergelijking|formule|stap|equation|step)\s*$/i.test(b.text.slice(0, m.index))) continue;
        out.push({ ns: expand(m[1].replace(re(`[${DIGIT}]`), (c) => DIGIT.indexOf(c))), place: { b: i, s: m.index, e: m.index + m[0].length } });
      }
    });
    return out;
  }

  function group(add, items, keyOf, make) {
    const map = new Map();
    for (const x of items) { const k = keyOf(x); if (!map.has(k)) map.set(k, []); map.get(k).push(x); }
    for (const g of map.values()) add({ ...make(g[0], g), places: g.map((x) => x.place) });
  }

  function sources(blocks, list, stats) {
    const out = [], add = (f) => out.push({ cat: 'src', ...f });
    const inList = (i) => !!list && i >= list.from && i < list.to, skip = (i) => inList(i) || blocks[i].kind === 'toc' || blocks[i].kind === 'bibl';
    const refs = list ? entriesOf(blocks, list) : [], cites = citations(blocks, skip), square = numeric(blocks, skip, 'square');
    stats.refs = refs.length; stats.cites = cites.length; stats.style = 'name';
    let nums = square.length > cites.length ? square : null;
    if (!nums && !cites.length && refs.length && refs.some((r) => r.numbered)) {
      const a = numeric(blocks, skip, 'round'), b = numeric(blocks, skip, 'sup');
      nums = a.length || b.length ? (a.length > b.length ? a : b) : null;
    }
    const total = nums ? nums.length : cites.length;
    stats.cites = total;
    if (nums) stats.style = 'number';
    if (!refs.length) {
      if (total) add({ level: 'fix', key: list ? 'emptyList' : 'noList', v: { n: total }, places: (nums || cites).slice(0, 1).map((c) => c.place) });
      return out;
    }
    if (!total) { add({ level: 'fix', key: 'noCites', v: { n: refs.length }, places: [refs[0].place] }); return out; }

    for (const r of refs) if (!r.person && r.who.length > 5) { // "Rijksinstituut voor ... (RIVM, 2022)" in the text explains the abbreviation
      const rx = re(r.who.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&') + String.raw`\s*[(\[](\p{Lu}[\p{L}\d-]{1,11})[,;)\]]`, 'giu');
      blocks.forEach((b, i) => { if (!skip(i)) for (const m of b.text.matchAll(rx)) r.abbr.push(norm(m[1])); });
    }
    const used = new Set();
    if (nums) {
      const by = new Map(refs.map((r) => [r.n, r])), lost = [];
      for (const c of nums) for (const n of c.ns) by.has(n) ? used.add(by.get(n)) : lost.push({ n, place: c.place });
      group(add, lost, (x) => x.n, (x) => ({ level: 'fix', key: 'numMissing', v: { n: x.n, max: Math.max(...by.keys()) } }));
    } else {
      const bad = [], known = new Map();
      for (const c of cites) {
        const k = [c.running, c.name, c.year].join('|');
        if (!known.has(k)) known.set(k, resolve(c, refs));
        const r = known.get(k);
        // A wrong year or co-author still points at a reference, so that one is not reported as unused as well.
        r.refs.forEach((x) => used.add(x));
        if (r.problem) bad.push({ ...c, ...r });
      }
      group(add, bad, (x) => [x.problem, nameKey(x.name), x.year].join('|'), (x) => {
        const m = blocks[x.place.b].text.slice(x.place.s, x.place.e), cite = x.running ? m.slice(Math.max(0, m.indexOf(x.name))) : m;
        const soft = x.problem === 'letter' || x.problem === 'missing' && !x.running && !x.comma;
        return { level: soft ? 'check' : 'fix', key: 'cite_' + x.problem, v: { cite, ref: x.refs.slice(0, 3).map((r) => r.label).join('; ') } };
      });
    }
    for (const r of refs) if (!used.has(r)) add({ level: 'fix', key: 'unused', v: { ref: nums ? `[${r.n}] ${r.label}` : r.label }, places: [r.place] });
    return out;
  }

  // ---------- figures and tables ----------
  const WORDS = String.raw`(figuren|figuur|figures|figure|figs\.?|fig\.?|afbeeldingen|afbeelding|afb\.?|grafieken|grafiek|graphs|graph|tabellen|tabel|tables|table|tab\.)`;
  const NUM = String.raw`(?:\p{Lu}\.?)?\d{1,3}(?:[.\-‑–]\d{1,3})*`;
  const kindOf = (w) => /^t/i.test(w) ? 'table' : /^f/i.test(w) ? 'figure' : /^a/i.test(w) ? 'image' : 'graph';
  const plural = (w) => /(?:en|es|phs|igs\.?)$/i.test(w);
  const numKey = (n) => n.replace(/[-‑–]/g, '.').toUpperCase();
  const VERB = /^(?:laat|laten|toont|tonen|geeft|geven|is|zijn|was|waren|staat|staan|bevat|beschrijft|wordt|worden|en|and|t\/m|shows?|illustrates?|presents?|gives?|represents?|contains?|summari[sz]es?|lists?|displays?|depicts?|demonstrates?|vat|te)\b/i;

  function figures(blocks, list, stats) {
    const out = [], caps = new Map(), order = [];
    const skip = (i) => blocks[i].kind === 'toc' || blocks[i].kind === 'bibl' || (list && i >= list.from && i < list.to);
    const nearObject = (i) => [i - 1, i, i + 1].some((j) => { const b = blocks[j]; return b && (b.images?.length || (b.table !== undefined && blocks[i].table === undefined)); });
    const nextText = (i) => { let j = i + 1; while (blocks[j] && !blocks[j].text.trim() && !blocks[j].images?.length) j++; return j; };
    const ownLabel = new Map();
    blocks.forEach((b, i) => {
      if (skip(i) || b.note) return;
      const m = b.text.match(re(String.raw`^\s*${WORDS}\s*(${NUM})(?!\d)`, 'iu'));
      if (!m || plural(m[1])) return;
      const rest = b.text.slice(m[0].length), t = rest.trim();
      const is = b.kind === 'caption' || b.seq || !t || /^\s*[.:|–—\n\t]/.test(rest) && !/^\s*[–—]\s*\d/.test(rest) || (nearObject(i) || nearObject(nextText(i))) && b.text.length < 250 && !VERB.test(t) && !/^[,;)]/.test(t);
      if (!is) return;
      const kind = kindOf(m[1]), key = kind + ' ' + numKey(m[2]), s = m.index + m[0].length - m[0].trimStart().length, place = { b: i, s, e: m[0].length };
      ownLabel.set(i, { key, end: m[0].length });
      const label = m[0].trim();
      if (caps.has(key)) caps.get(key).places.push(place); else { caps.set(key, { key, label, places: [place], hits: 0 }); order.push(key); }
    });
    const find = (kind, n) => caps.get(kind + ' ' + n) || (kind !== 'table' && ['figure', 'image', 'graph'].map((k) => caps.get(k + ' ' + n)).find(Boolean)) || null;
    const lost = [];
    let mentions = 0;
    const link = String.raw`\s*[a-z]?(?:\s*(?:,|en|and|&|\+|-|–)\s*[a-h](?![\p{L}\d]))*\s*`;
    const any = re(String.raw`(?<![\p{L}])${WORDS}\s*(${NUM})((?:${link}(?:,\s*(?:en|and)|,|en|and|&|\/|of|or|t\/m|tot en met|to|through|-|–)\s*${NUM}(?!\d|\s*(?:${unitSource}|%|×)(?![\p{L}])))*)`, 'giu');
    blocks.forEach((b, i) => {
      if (skip(i) || b.kind === 'heading') return;
      const own = ownLabel.get(i), base = own ? own.end : 0;
      for (const m of b.text.slice(base).matchAll(any)) {
        const after = b.text.slice(base + m.index + m[0].length);
        if (/^\p{Ll}?\s*(?:in|van|uit|of|from)\s+[^.;]{2,60}?\(?(?:19|20)\d\d/u.test(after)) continue; // a figure in someone else's work
        const kind = kindOf(m[1]), place = { b: i, s: base + m.index, e: base + m.index + m[0].length }, ns = [];
        const take = (raw) => {
          const span = raw.match(/^(\d+)[-‑–](\d+)$/);
          if (span && !find(kind, numKey(raw)) && +span[2] > +span[1] && +span[2] - span[1] < 60) for (let n = +span[1]; n <= +span[2]; n++) ns.push(String(n));
          else ns.push(numKey(raw));
        };
        take(m[2]);
        for (const t of m[3].matchAll(re(String.raw`(,\s*(?:en|and)|,|(?<!\p{L})(?:en|and|of|or|to|through)|&|\/|t\/m|tot en met|-|–)\s*(${NUM})`, 'giu'))) {
          if (t[1] === ',' && !plural(m[1])) break; // "Figuur 3, 24 monsters"
          const from = +ns[ns.length - 1], till = +t[2];
          if (/^(?:t\/m|tot en met|to|through|-|–)$/i.test(t[1]) && till > from && till - from < 60) for (let n = from + 1; n <= till; n++) ns.push(String(n)); else take(t[2]);
        }
        mentions++;
        for (const n of ns) {
          const cap = find(kind, n);
          if (!cap) lost.push({ kind, n, label: m[1].replace(/\.$/, '') + ' ' + n, place });
          else if (!own || own.key !== cap.key) cap.hits++;
        }
      }
    });
    stats.figures = [...caps.keys()].filter((k) => !k.startsWith('table')).length;
    stats.tables = caps.size - stats.figures;
    stats.mentions = mentions;
    for (const k of order) {
      const c = caps.get(k);
      if (c.places.length > 1) out.push({ cat: 'fig', level: 'fix', key: 'capTwice', v: { fig: c.label, n: c.places.length }, places: c.places });
      if (!c.hits) out.push({ cat: 'fig', level: 'fix', key: 'capUnused', v: { fig: c.label }, places: [c.places[0]] });
    }
    group((f) => out.push({ cat: 'fig', ...f }), lost, (x) => x.kind + x.n, (x) => ({ level: 'fix', key: 'figMissing', v: { fig: x.label.replace(/^(figuren|figures|figs)\b/i, (w) => /^figur?en/i.test(w) ? 'Figuur' : 'Figure').replace(/^(tabellen|tables)\b/i, (w) => /llen/i.test(w) ? 'Tabel' : 'Table') } }));
    return out;
  }

  // ---------- units ----------
  // spelling -> { g: group, as: how to write it, c: 'ok' | 'wrong' | 'word' }
  const UNITS = new Map();
  const unit = (g, as, c, ...names) => names.forEach((n) => UNITS.set(n, { g, as, c }));
  for (const p of ['', 'm', 'c', 'd', 'n', 'p', 'µ']) unit('litre', null, 'ok', p + 'l', p + 'L');
  unit('litre', 'µL', 'wrong', 'ul', 'uL'); unit('litre', 'mL', 'wrong', 'ML', 'Ml', 'cc');
  for (const p of ['', 'm', 'k', 'n', 'p', 'µ']) unit(p + 'g', p + 'g', 'ok', p + 'g');
  unit('g', 'g', 'wrong', 'gr', 'Gr'); unit('g', 'g', 'word', 'gram', 'grams'); unit('mg', 'mg', 'wrong', 'MG', 'mgr'); unit('kg', 'kg', 'wrong', 'Kg', 'KG'); unit('µg', 'µg', 'wrong', 'ug', 'mcg');
  for (const p of ['', 'm', 'n', 'p', 'µ']) { unit(p + 'M', p + 'M', 'ok', p + 'M'); unit(p + 'mol', p + 'mol', 'ok', p + 'mol'); unit(p + 'M', p + 'M', 'word', p + 'mol/L', p + 'mol/l'); }
  unit('µM', 'µM', 'wrong', 'uM'); unit('µmol', 'µmol', 'wrong', 'umol');
  for (const p of ['', 'c', 'm', 'k', 'n', 'µ']) unit(p + 'm', p + 'm', 'ok', p + 'm');
  unit('µm', 'µm', 'wrong', 'um');
  unit('s', 's', 'ok', 's'); unit('s', 's', 'wrong', 'sec', 'Sec'); unit('s', 's', 'word', 'seconden', 'seconde', 'seconds', 'second');
  unit('min', 'min', 'ok', 'min'); unit('min', 'min', 'wrong', 'mins'); unit('min', 'min', 'word', 'minuten', 'minuut', 'minutes', 'minute');
  unit('h', null, 'ok', 'h', 'u'); unit('h', 'h', 'wrong', 'hr', 'hrs'); unit('h', 'h', 'word', 'uur', 'hours', 'hour');
  unit('Da', 'Da', 'ok', 'Da'); unit('kDa', 'kDa', 'ok', 'kDa'); unit('kDa', 'kDa', 'wrong', 'kD', 'KDa', 'kda', 'KD');
  unit('kb', 'kb', 'ok', 'kb'); unit('kb', 'kb', 'wrong', 'Kb'); unit('bp', 'bp', 'ok', 'bp'); unit('rpm', null, 'ok', 'rpm', 'RPM');
  unit('°C', '°C', 'ok', '°C'); unit('°C', '°C', 'wrong', '° C', 'ºC', 'º C', '˚C', '˚ C', '℃', '°c'); unit('°C', '°C', 'word', 'graden Celsius', 'graden celsius', 'degrees Celsius');
  unit('%', '%', 'ok', '%'); unit('%', '%', 'word', 'procent', 'percent');
  for (const u of ['V', 'kV', 'mV', 'mA', 'W', 'Hz', 'kHz', 'MHz', 'Pa', 'kPa', 'J', 'kJ', 'U']) unit(u, u, 'ok', u);
  const unitSource = [...UNITS.keys()].sort((a, b) => b.length - a.length).map((u) => u.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')).join('|');
  const GAP = '[ \u00a0\u2009\u202f]';

  function units(blocks, list, stats) {
    const out = [], add = (level, key, v, items) => out.push({ cat: 'unit', level, key, v, places: items.map((x) => x.place) });
    const seen = [], decimals = [];
    let nl = 0, en = 0;
    const withNumber = re(String.raw`(?<![\p{L}\d_.,]|\p{L}[-‑])(\d+(?:[.,]\d+)*)(${GAP}*)(${unitSource})(?![\p{L}\d]|['’]\p{L})`), bare = re(String.raw`(?<=\/)(${unitSource})(?![\p{L}\d\/.])|(?<=[(\[])(${unitSource})(?=[)\]\/])`);
    blocks.forEach((b, i) => {
      if (b.kind === 'toc' || b.kind === 'bibl' || (list && i >= list.from && i < list.to)) return;
      const text = b.text.replace(/μ/g, 'µ').replace(/https?:\S+|www\.\S+|\bdoi:\S+/gi, (u) => ' '.repeat(u.length)); // same length, so positions stay right
      nl += (text.match(/\b(?:de|het|een|van|is)\b/g) || []).length; en += (text.match(/\b(?:the|of|and|a|was)\b/g) || []).length;
      const dec = (n, text, place) => {
        const m = n.match(/^\d+([.,])\d+$/);
        if (m && !(/^[1-9]\d{0,2}[.,]\d{3}$/.test(n))) decimals.push({ mark: m[1], text, place }); // 1.000 can be a thousand
      };
      for (const m of text.matchAll(withNumber)) {
        const [all, n, gap, u] = m, place = { b: i, s: m.index, e: m.index + all.length };
        if (u === 's' && /^\d{4}$/.test(n)) continue; // the 1990s
        if (!gap && /^[A-Z]$/.test(u) && u !== 'L') continue; // 3M, panel 2W
        if (gap && /^[MVWJU]$/.test(u) && /(?:figuur|fig\.?|figure|tabel|table|groep|group)\s*$/i.test(text.slice(0, m.index))) continue;
        seen.push({ u, gap: !!gap, number: true, text: all, place, ...UNITS.get(u) });
        dec(n, all, place);
      }
      for (const m of text.matchAll(bare)) {
        const u = m[1] || m[2];
        if (u.length < 2 && !/^l$/i.test(u) || u === '%') continue;
        seen.push({ u, text: u, place: { b: i, s: m.index, e: m.index + u.length }, ...UNITS.get(u) });
      }
      for (const m of text.matchAll(/\bpH(?:\s*(?:=|van|of))?\s*(\d+[.,]\d+)/g)) dec(m[1], m[0], { b: i, s: m.index, e: m.index + m[0].length });
    });
    stats.units = seen.filter((x) => x.number).length;
    const minority = (a, b) => a.length <= b.length ? [a, b] : [b, a];
    const by = (items, f) => { const m = new Map(); for (const x of items) { const k = f(x); m.has(k) ? m.get(k).push(x) : m.set(k, [x]); } return m; };
    const show = (x) => [...new Set(x.map((y) => y.u))].slice(0, 4).join(', ');

    const wrong = seen.filter((x) => x.c === 'wrong');
    for (const [u, items] of by(wrong, (x) => x.u)) add('fix', 'unitWrong', { u, as: items[0].as, n: items.length }, items);
    for (const [g, items] of by(seen.filter((x) => x.c !== 'wrong'), (x) => x.g)) {
      const ok = items.filter((x) => x.c === 'ok'), words = items.filter((x) => x.c === 'word');
      const forms = [...by(ok, (x) => g === 'litre' ? x.u.slice(-1) : x.u).values()].sort((a, b) => b.length - a.length);
      if (forms.length > 1) { const few = forms.slice(1).flat(); add('fix', g === 'litre' ? 'litreMix' : 'unitMix', { a: show(forms[0]), na: forms[0].length, b: show(few), nb: few.length }, few); }
      if (ok.length && words.length) { const [few, many] = minority(words, ok); add('check', 'unitWord', { a: show(many), na: many.length, b: show(few), nb: few.length }, few); }
    }
    const spaced = seen.filter((x) => x.number && x.c !== 'word');
    const plain = spaced.filter((x) => x.g !== '%' && x.g !== '°C'), pct = spaced.filter((x) => x.g === '%'), deg = spaced.filter((x) => x.g === '°C');
    for (const [key, set] of [['space', plain], ['space', deg], ['pct', pct]]) {
      const yes = set.filter((x) => x.gap), no = set.filter((x) => !x.gap);
      if (yes.length && no.length) {
        const [few, many] = key === 'pct' ? minority(yes, no) : [no, yes];
        add('fix', key + 'Mix', { a: many[0].text, na: many.length, b: few[0].text, nb: few.length }, few);
      } else if (key === 'space' && no.length) add('check', 'spaceNone', { b: no[0].text, nb: no.length }, no);
    }
    const comma = decimals.filter((d) => d.mark === ','), dot = decimals.filter((d) => d.mark === '.');
    if (comma.length && dot.length) {
      const [few, many] = comma.length === dot.length ? (nl >= en ? [dot, comma] : [comma, dot]) : minority(comma, dot);
      add('fix', 'decimalMix', { a: many[0].text, na: many.length, b: few[0].text, nb: few.length }, few);
    }
    return out;
  }

  function run(blocks) {
    const stats = {}, list = findList(blocks);
    const findings = [...sources(blocks, list, stats), ...figures(blocks, list, stats), ...units(blocks, list, stats)];
    return { findings, stats, list };
  }
  return { run, UNITS };
})();
if (typeof module !== 'undefined') module.exports = Check;
