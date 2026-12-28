'use strict';
// A pasted rubric, one criterion per line. For each criterion this looks up what can be counted. It never says that a criterion is met:
// facts are { key, v, ok: true | false | null, places }, where null means "this is what the report has, judge it yourself".
const Rubric = (() => {
  const SECTIONS = [
    ['summary', /\b(?:samenvatting|summary|abstract)\b/i], ['preface', /\b(?:voorwoord|preface|foreword)\b/i], ['intro', /\b(?:inleiding|introductie|introduction)\b/i],
    ['theory', /\b(?:theoretisch(?:e)? (?:kader|achtergrond)|theoretical (?:framework|background))\b/i],
    ['method', /\b(?:materia(?:al|len) en methoden?|materials and methods|methoden?|methodologie|methods?|methodology|werkwijze)\b/i],
    ['results', /\b(?:resultaten|results)\b/i], ['discussion', /\b(?:discussie|discussion)\b/i], ['conclusion', /\b(?:conclusies?|conclusions?)\b/i],
    ['advice', /\b(?:aanbeveling(?:en)?|recommendations?)\b/i], ['refs', /\b(?:literatuurlijst|bronnenlijst|referentielijst|reference list|bibliography)\b/i], ['appendix', /\b(?:bijlagen?|appendix|appendices)\b/i],
  ];
  const HEADONLY = { refs: /\b(?:literatuur|bronnen|referenties|references)\b/i }; // "Bronnen" as a heading is the list, in a criterion it is not
  const TERMS = ['hoofdvraag', 'onderzoeksvraag', 'deelvragen', 'deelvraag', 'hypotheses', 'hypothesen', 'hypothese', 'probleemstelling', 'doelstelling', 'research question', 'hypothesis', 'standaardafwijking', 'standaarddeviatie', 'standard deviation', 'significantie', 'significant', 'betrouwbaarheidsinterval', 'confidence interval', 'positieve controle', 'negatieve controle', 'positive control', 'negative control'];
  const LEVELS = /^(?:criteri(?:um|a|on)|beoordelingscriteri(?:um|a)|onderdeel|onvoldoende|matig|voldoende|ruim voldoende|goed|zeer goed|uitstekend|insufficient|sufficient|poor|fair|good|excellent|punten|score|points|weging|weight|cijfer|grade|opmerkingen|feedback|max(?:\.|imaal)?(?: punten)?|\d+|)$/i;
  const NUMBERS = { een: 1, één: 1, twee: 2, drie: 3, vier: 4, vijf: 5, zes: 6, zeven: 7, acht: 8, negen: 9, tien: 10, vijftien: 15, twintig: 20, one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, fifteen: 15, twenty: 20 };
  const N = String.raw`(\d{1,3}(?:[. ,]\d{3})+|\d+|${Object.keys(NUMBERS).join('|')})`;
  const value = (s) => NUMBERS[s.toLowerCase()] ?? +s.replace(/[. ,]/g, '');

  function parse(text) {
    const out = [];
    for (const raw of text.split(/\r?\n/)) {
      const cells = raw.split('\t').map((c) => c.trim()), filled = cells.filter(Boolean);
      if (!filled.length || filled.every((c) => LEVELS.test(c))) continue;
      const first = filled.find((c) => !LEVELS.test(c)), line = first.replace(/^(?:[-–•*▪◦·☐□]|\d{1,2}[.)]|[a-z][.)])\s*/i, '').trim();
      if (line.length < 3) continue;
      out.push({ text: line, more: filled.filter((c) => c !== first && !LEVELS.test(c)).join(' / ') });
    }
    return out.filter((c, i) => out.findIndex((d) => d.text === c.text) === i);
  }

  // "minimaal 10 bronnen", "2.000-3.000 woorden", "max. 250 woorden", "2000 woorden (+/- 10%)"
  function limit(line, noun) {
    const pre = String.raw`(?<![\p{L}\d.,])`, end = String.raw`\s*(?:\p{L}+e\s+)?(?:${noun})(?![\p{L}])`;
    const rx = (s) => line.match(new RegExp(pre + s + end, 'iu'));
    let m = rx(String.raw`${N}\s*(?:-|–|tot(?: en met)?|t\/m|to|en|and)\s*${N}`);
    if (m) return { min: value(m[1]), max: value(m[2]) };
    m = rx(String.raw`(?:minimaal|min\.?|minstens|ten minste|tenminste|at least|a minimum of|minimum|≥|>)\s*(?:van\s*)?${N}`);
    if (m) return { min: value(m[1]) };
    m = rx(String.raw`(?:maximaal|max\.?|hoogstens|ten hoogste|niet meer dan|at most|no more than|a maximum of|maximum|up to|≤|<)\s*(?:van\s*)?${N}`);
    if (m) return { max: value(m[1]) };
    m = rx(N);
    if (!m) return null;
    const n = value(m[1]), after = line.slice(m.index + m[0].length), tol = after.match(/^\s*\(?\s*(?:\+\s*\/?\s*-|±|marge(?: van)?)\s*(\d+)\s*%/i);
    if (tol) return { min: Math.ceil(n * (1 - tol[1] / 100)), max: Math.floor(n * (1 + tol[1] / 100)) };
    if (/^\s*(?:of meer|or more)/i.test(after)) return { min: n };
    if (/^\s*(?:of minder|or fewer|or less)/i.test(after)) return { max: n };
    return { about: n };
  }
  const judge = (n, l) => l.about !== undefined ? null : (l.min === undefined || n >= l.min) && (l.max === undefined || n <= l.max);

  function run(text, blocks, list, stats, findings) {
    const heads = [];
    blocks.forEach((b, i) => { if (b.kind === 'heading' && b.text.trim()) heads.push({ i, level: b.level, text: b.text.trim(), s: b.text.indexOf(b.text.trim()) }); });
    const sectionOf = (id) => heads.find((h) => (HEADONLY[id]?.test(h.text)) || SECTIONS.find((s) => s[0] === id)[1].test(h.text));
    const appendix = heads.find((h) => /^(?:[\d.]+\s*)?(?:bijlage|appendi)/i.test(h.text));
    const ends = (h) => (heads.find((x) => x.i > h.i && x.level <= h.level) || { i: blocks.length }).i;
    const counted = (i) => { const b = blocks[i]; return !b.kind && !b.note && b.table === undefined && !b.seq && !(list && i >= list.from && i < list.to) && !(appendix && i >= appendix.i); };
    const words = (from, to) => { let n = 0; for (let i = from; i < to; i++) if (counted(i)) n += (blocks[i].text.match(/[\p{L}\d][\p{L}\p{M}\d'’.,/-]*/gu) || []).length; return n; };
    const search = (rx) => { const out = []; blocks.forEach((b, i) => { if (counted(i) || b.kind === 'heading') for (const m of b.text.matchAll(rx)) out.push({ b: i, s: m.index, e: m.index + m[0].length }); }); return out; };
    const open = (cat, keys) => findings.filter((f) => f.cat === cat && (!keys || keys.some((k) => f.key.startsWith(k)))).length;

    return parse(text).map(({ text: line, more }) => {
      const facts = [], add = (key, ok, v = {}, places = []) => facts.push({ key, ok, v, places });
      const named = SECTIONS.filter(([, rx]) => rx.test(line)).map(([id]) => id);
      const count = (key, noun, n, v = {}) => {
        const l = limit(line, noun);
        if (!l) return false;
        const range = l.about !== undefined ? 'about' : l.min === undefined ? 'max' : l.max === undefined ? 'min' : 'range';
        add(key, judge(n, l), { n, ...v, range, lo: l.min ?? l.about, hi: l.max });
        return true;
      };
      const only = named.length === 1 && !['refs', 'appendix'].includes(named[0]) ? sectionOf(named[0]) : null;
      if (limit(line, 'woorden|words')) {
        if (only) count('wordsIn', 'woorden|words', words(only.i + 1, ends(only)), { h: only.text });
        else if (!named.length || named.some((x) => ['refs', 'appendix'].includes(x))) count('words', 'woorden|words', words(0, blocks.length));
      }
      if (limit(line, String.raw`pagina['’]?s|pages|bladzijden|a4['’]?tjes?`)) add('pages', null);
      const bySources = count('sources', 'bronnen|sources|artikelen|references|referenties|publicaties', stats.refs);
      count('figures', 'figuren|figures|afbeeldingen|grafieken', stats.figures);
      count('tables', 'tabellen|tables', stats.tables);
      for (const id of named) {
        const h = sectionOf(id);
        if (h) add('section', true, { h: h.text }, [{ b: h.i, s: h.s, e: h.s + h.text.length }]);
        else if (id === 'refs' && list) add('section', true, { h: blocks[list.from].text.trim() || '…' }, [{ b: list.from, s: 0, e: blocks[list.from].text.length }]);
        else if (heads.length) add('noSection', false, { id });
      }
      const points = (key, cat, keys) => { const n = open(cat, keys); add(key, n ? false : null, { n }); };
      if (!bySources && /\bapa\b|vancouver|\bieee\b|bronvermelding|bronverwijzing|verwijzing|citat|geciteerd|\bbron(?:nen)?\b|\bsources?\b|referen/i.test(line) && !(named.length === 1 && named[0] === 'refs')) points('seeSrc', 'src');
      if (/\bfigu(?:ur|ren|res?)\b|\btabel(?:len)?\b|\btables?\b|bijschrift|caption/i.test(line)) points('seeFig', 'fig');
      if (/eenhe(?:id|den)|\bunits?\b|significante cijfers/i.test(line)) points('seeUnit', 'unit');
      if (/afkorting|abbreviation/i.test(line)) points('seeAbbr', 'abbr');
      if (/\bkop(?:pen|jes?)\b|headings?|hoofdstukindeling|paragraafindeling|\bstructuur\b|\bstructure\b/i.test(line)) points('seeHead', 'head', ['head']);
      if (/inhoudsopgave|table of contents/i.test(line)) stats.toc || blocks.some((b) => b.kind === 'toc') ? points('seeToc', 'head', ['toc']) : add('noToc', false);
      if (/onpersoonlijk|persoonlijke? voornaamwoord|ik-vorm|wij-vorm|derde persoon|impersonal|first person|third person|personal pronoun/i.test(line)) {
        const p = search(/(?<![\p{L}\d-])(?:ik|wij|we|ons|onze|mijn|mij|je|jij|jouw|jullie|I|my|our|us|you|your)(?![\p{L}\d'’-])/giu).filter((x) => { const w = blocks[x.b].text.slice(x.s, x.e); return !(/^i$/i.test(w) && w !== 'I') && !(w === 'US'); });
        add('person', p.length === 0 ? null : false, { n: p.length }, p);
      }
      for (const term of TERMS) if (new RegExp(`(?<!\\p{L})${term}`, 'iu').test(line)) {
        const p = search(new RegExp(`(?<!\\p{L})${term.replace(/(?:s|n)$/, '')}\\p{L}{0,2}(?!\\p{L})`, 'giu'));
        add(p.length ? 'term' : 'noTerm', p.length ? null : false, { term, n: p.length }, p.slice(0, 20));
        break;
      }
      return { cat: 'rub', level: facts.some((f) => f.ok === false) ? 'fix' : facts.length ? 'seen' : 'self', key: 'rubric', v: { text: line }, more, facts, places: facts.flatMap((f) => f.places.map((p) => ({ ...p, quiet: f.ok !== false }))) };
    });
  }
  return { run, parse };
})();
if (typeof module !== 'undefined') module.exports = Rubric;
