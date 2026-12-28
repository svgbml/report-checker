'use strict';
// Abbreviations and headings. Same input and findings as check.js; list is the reference list that check.js found.
const Structure = (() => {
  const ABBR = String.raw`(?:\p{Ll}{0,2}\p{Lu}[\p{L}]*\p{Lu}[\p{L}]*)(?:-\p{Lu}{2,})*`;
  // Everyday words in capitals and letters that are not abbreviations. DNA and the like need no explanation (APA).
  const KNOWN = new Set('DNA RNA HIV AIDS PDF USA EU VS UK US NL BE ISO NEN CD DVD PC TV OK URL AI IQ GPS SMS USB CSV UV PhD BSc MSc MBO HBO WO COVID QR LED PIN VPN WC SD SE'.split(' '));
  const ELEMENT = /^(?:(?:H|He|Li|Be|B|C|N|O|F|Ne|Na|Mg|Al|Si|P|S|Cl|Ar|K|Ca|Cr|Mn|Fe|Co|Ni|Cu|Zn|As|Se|Br|Kr|Ag|Cd|Sn|I|Xe|Ba|Pt|Au|Hg|Pb)\d*)+$/;
  const PLAINSALT = new Set(['HCL', 'KOH', 'KCN', 'HF', 'KI', 'CO', 'NO', 'HCN', 'KF']);
  const LISTHEAD = /^(?:[\d.]+\s*)?(?:lijst (?:van|met) (?:gebruikte )?(?:afkortingen|begrippen)(?: en (?:begrippen|afkortingen|symbolen))?|afkortingen(?:lijst)?(?: en (?:begrippen|symbolen))?|begrippenlijst|(?:list of )?abbreviations(?: and symbols)?|glossary)\s*:?$/i;
  const SUMMARY = /^(?:[\d.]+\s*)?(?:management)?\s*(?:samenvatting|summary|abstract)\s*$/i;
  const APPENDIX = /^(?:[\d.]+\s*)?(?:bijlagen?|appendix|appendices)\b/i;

  // Do the letters of the abbreviation occur in order, starting at the start of a word? Returns where, or -1.
  function spells(short, words) {
    const want = short.replace(/[^\p{L}]/gu, '').replace(/s$/, '').toLowerCase(), text = words.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase();
    if (text.length !== words.length) return words.toLowerCase().includes(want[0]) ? 0 : -1; // accents moved the letters; do not be strict
    for (const m of [...text.matchAll(/(?<![\p{L}])\p{L}/gu)].reverse()) {
      let k = 0;
      for (let i = m.index; i < text.length && k < want.length; i++) if (text[i] === want[k]) k++;
      if (k === want.length) return m.index;
    }
    const first = [...text.matchAll(/(?<![\p{L}])(\p{L})\p{L}{4,}/gu)].filter((m) => m[1] === want[0]).pop(); // polymerasekettingreactie (PCR): a translated term
    return first ? first.index : -1;
  }

  function abbreviations(blocks, list) {
    const out = [], defs = new Map(), uses = new Map(), listed = new Map();
    const push = (map, k, v) => map.has(k) ? map.get(k).push(v) : map.set(k, [v]);
    const skip = (i) => blocks[i].kind === 'toc' || blocks[i].kind === 'bibl' || blocks[i].kind === 'title' || (list && i >= list.from && i < list.to);
    const lower = new Set();
    let inList = false, summary = false, total = 0;
    blocks.forEach((b, i) => { if (!skip(i)) for (const m of b.text.matchAll(/(?<![\p{L}\d])\p{Ll}{4,6}(?![\p{L}\d])/gu)) lower.add(m[0]); });
    blocks.forEach((b, i) => {
      if (skip(i)) return;
      const text = b.text.replace(/https?:\S+|www\.\S+|\S+@\S+/gi, (u) => ' '.repeat(u.length)), line = text.trim();
      if (b.kind === 'heading' || LISTHEAD.test(line)) { inList = LISTHEAD.test(line); summary = SUMMARY.test(line); if (b.kind === 'heading' || inList) return; }
      if (inList) { // "PCR  polymerase chain reaction", as a table or as lines
        const m = b.table !== undefined ? (b.cell === 0 ? line.match(new RegExp(`^(${ABBR}|\\p{L}[\\p{L}\\d-]{1,9})$`, 'u')) : null) : line.match(new RegExp(`^(${ABBR})\\s*(?:[:=–-]|\\s|$)`, 'u'));
        if (m) push(listed, m[1], { b: i, s: b.text.indexOf(m[1]), e: b.text.indexOf(m[1]) + m[1].length });
        return;
      }
      const defined = [];
      const define = (short, s, e) => { defined.push([short, s]); push(defs, short, { b: i, s, e, summary, cite: /^\s*,\s*(?:\d{4}|[zn]\.)/.test(text.slice(e - 1)) }); };
      for (const m of text.matchAll(new RegExp(`\\(\\s*["“'‘]?(${ABBR}?)(?:['’]?s)?["”'’]?\\s*(?=[),;])`, 'gu'))) { // polymerase chain reaction (PCR)
        const short = m[1], before = text.slice(0, m.index).split(/[.;:(]\s/).pop(), near = (before.match(new RegExp(`(?:\\S+\\s*){1,${short.length + 4}}$`)) || [''])[0], at = spells(short, near);
        if (at >= 0 && /\p{Ll}{3}/u.test(near.slice(at)) && near.slice(at).trim() !== short) define(short, m.index - near.length + at, m.index + m[0].length + 1);
      }
      for (const m of text.matchAll(new RegExp(`(?<![\\p{L}\\d-])(${ABBR})\\s+\\(([^()]{5,120})\\)`, 'gu'))) // PCR (polymerase chain reaction)
        if (/\p{Ll}{3}/u.test(m[2]) && !/\d{4}/.test(m[2]) && spells(m[1], m[2]) === 0) define(m[1], m.index, m.index + m[0].length);
      const letters = text.match(/\p{L}/gu) || [], caps = text.match(/\p{Lu}/gu) || [];
      if (letters.length > 8 && caps.length > letters.length * 0.6) return; // a line in capitals
      for (const m of text.matchAll(new RegExp(`(?<![\\p{L}\\d_/.@]|\\p{L}-)(${ABBR})(?:['’]s)?(?![\\p{L}\\d_@]|\\.\\p{L})`, 'gu'))) {
        let short = m[1];
        const up = (short.match(/\p{Lu}/gu) || []).length, low = short.replace(/[^\p{Ll}]/gu, '').length;
        if (low >= up || short.length > 12) continue; // GraphPad
        if (/\p{Lu}s$/u.test(short) && !defs.has(short)) short = short.slice(0, -1); // SNPs
        push(uses, short, { b: i, s: m.index, e: m.index + m[1].length, summary, table: b.table !== undefined, note: !!b.note, isDef: defined.some(([d, s]) => d === short && m.index >= s && m.index <= s + 200 && defs.get(d).some((x) => x.b === i && m.index >= x.s && m.index < x.e)) });
        total++;
      }
    });
    const add = (level, key, short, places, extra = {}) => out.push({ cat: 'abbr', level, key, v: { a: short, ...extra }, places });
    const before = (x, y) => x.b < y.b || x.b === y.b && x.s < y.s;
    const plain = (s) => KNOWN.has(s) || Check.UNITS.has(s) || /^[IVXLC]+$/.test(s) || /^[ACGTUN]{5,}$/.test(s) || PLAINSALT.has(s.toUpperCase()) || ELEMENT.test(s) && /\p{Ll}/u.test(s) || /^[A-Z]{4,}$/.test(s) && lower.has(s.toLowerCase());
    const known = (s) => plain(s) || defs.has(s) || listed.has(s);
    for (const [short, all] of uses) {
      const body = all.filter((u) => !u.isDef), text = body.filter((u) => !u.table);
      if (!known(short)) {
        if (text.length && !(short.includes('-') && short.split('-').every(known))) add('check', 'abbrNone', short, [text[0]], { n: body.length });
        continue;
      }
      const d = (defs.get(short) || []).filter((x) => !x.summary), main = body.filter((u) => !u.summary && !u.note && !u.table);
      if (d.length && !listed.has(short) && !plain(short) && main.length && before(main[0], d[0])) add('fix', 'abbrLate', short, [main[0], d[0]]);
      if (d.length > 1) add('check', 'abbrTwice', short, d, { n: d.length });
    }
    for (const [short, d] of defs) if (!listed.has(short) && !d[0].cite && !(uses.get(short) || []).some((u) => !u.isDef)) add('check', 'abbrOnce', short, [d[0]]);
    for (const [short, places] of listed) if (!uses.has(short) && !uses.has(short + 's') && !blocks.some((b, i) => !skip(i) && !places.some((p) => p.b === i) && new RegExp(`(?<![\\p{L}\\d])${short}(?![\\p{L}\\d])`, 'u').test(b.text))) add('fix', 'abbrListed', short, [places[0]]);
    return { out, stats: { abbr: uses.size, abbrUses: total, explained: new Set([...defs.keys(), ...listed.keys()]).size } };
  }

  const clean = (s) => s.replace(/^\s*(?:(?:hoofdstuk|chapter)\s+)?\d+(?:\.\d+)*\.?[\s\t]+/i, '').replace(/[\s:.]+$/, '').replace(/\s+/g, ' ').trim().toLowerCase();

  function headings(blocks) {
    const out = [], add = (level, key, v, places) => out.push({ cat: 'head', level, key, v, places });
    const place = (h) => ({ b: h.i, s: h.at, e: h.at + h.text.length });
    const heads = [];
    blocks.forEach((b, i) => { if (b.kind === 'heading' && b.text.trim() && b.table === undefined && !b.note) heads.push({ i, level: b.level, text: b.text.trim(), at: b.text.indexOf(b.text.trim()), number: b.text.trim().match(/^(\d+(?:\.\d+)*)\.?\s+\S/)?.[1] || null }); });
    const stats = { heads: heads.length, toc: 0 };
    if (!heads.length) {
      if (blocks.filter((b) => b.text.trim()).length > 15) add('check', 'headNone', {}, []);
      return { out, stats };
    }
    const filled = (from, to) => blocks.slice(from, to).some((b) => !b.note && (b.text.trim() || b.images?.length));
    heads.forEach((h, k) => {
      const next = heads[k + 1], prev = heads[k - 1], v = { h: h.text };
      if (prev && h.level > prev.level + 1) add('fix', 'headSkip', { ...v, a: prev.level, b: h.level }, [place(h)]);
      if (!filled(h.i + 1, next ? next.i : blocks.length) && !(next && next.level > h.level)) add('fix', 'headEmpty', v, [place(h)]);
      if (/[^.][.:;]$/.test(h.text) && !/\b(?:e\.a|et al|spp?|etc)\.$/.test(h.text)) add('check', 'headDot', v, [place(h)]);
      const kids = [];
      for (let j = k + 1; j < heads.length && heads[j].level > h.level; j++) if (heads[j].level === h.level + 1) kids.push(heads[j]);
      if (kids.length === 1) add('check', 'headLone', { h: kids[0].text, up: h.text }, [place(kids[0])]);
      const seen = new Map();
      for (const c of kids) { const t = clean(c.text); seen.has(t) ? seen.get(t).push(c) : seen.set(t, [c]); }
      for (const same of seen.values()) if (same.length > 1) add('check', 'headTwice', { h: same[0].text, n: same.length }, same.map(place));
    });
    const tops = new Map();
    for (const h of heads.filter((x) => x.level === 1)) { const t = clean(h.text); tops.has(t) ? tops.get(t).push(h) : tops.set(t, [h]); }
    for (const same of tops.values()) if (same.length > 1) add('check', 'headTwice', { h: same[0].text, n: same.length }, same.map(place));
    // Numbers typed by hand. Numbers that Word adds itself are always right and are not in the text.
    const last = [];
    for (const h of heads) {
      if (!h.number || APPENDIX.test(h.text)) continue;
      const n = h.number.split('.').map(Number), depth = n.length, was = last.slice(0, depth), up = n.slice(0, -1).join('.') === last.slice(0, depth - 1).join('.');
      const want = depth === 1 ? (last.length ? last[0] + 1 : n[0]) : up ? (was[depth - 1] ?? 0) + 1 : 1;
      const good = depth === 1 ? n[0] === want : up && (n[depth - 1] === want || want === 1 && n[depth - 1] === 0);
      if (!good) add('fix', 'headNumber', { h: h.text, as: [...(depth === 1 ? [] : last.slice(0, depth - 1)), want].join('.') }, [place(h)]);
      last.length = 0; last.push(...n);
    }
    // Table of contents against the headings.
    const toc = [];
    blocks.forEach((b, i) => {
      const m = b.kind === 'toc' && b.text.match(/^(.*?\S)[\s.…]*[\t\s.…]\s*(\d+|[ivx]+)\s*$/);
      if (m && !/^\s*(?:figuur|figure|tabel|table|afbeelding|grafiek)\s*\d/i.test(m[1])) toc.push({ i, text: m[1].trim(), at: b.text.indexOf(m[1].trim()) });
    });
    stats.toc = toc.length;
    if (toc.length) {
      const inBody = new Set(heads.map((h) => clean(h.text))), inToc = new Set(toc.map((x) => clean(x.text)));
      const gone = toc.filter((x) => !inBody.has(clean(x.text))), missing = heads.filter((h) => h.level === 1 && !inToc.has(clean(h.text)) && !/^(?:inhoud|inhoudsopgave|table of contents|contents)$/i.test(clean(h.text)) && h.i > toc[toc.length - 1].i);
      if (gone.length) add('fix', 'tocOld', { h: gone[0].text, n: gone.length }, gone.map(place));
      if (missing.length) add('check', 'tocMissing', { h: missing[0].text, n: missing.length }, missing.map(place));
    }
    return { out, stats };
  }

  function run(blocks, list) {
    const a = abbreviations(blocks, list), h = headings(blocks);
    return { findings: [...a.out, ...h.out], stats: { ...a.stats, ...h.stats } };
  }
  return { run };
})();
if (typeof module !== 'undefined') module.exports = Structure;
