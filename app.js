'use strict';
// kit.js supplies $, el, t, lang, onFiles, seal and start. Opening a file calls seal(), after which the browser refuses every connection.
const fill = (s, v = {}) => s.replace(/\{(\w+)\}/g, (_, k) => v[k] ?? '');

let doc = null; // { name, example, blocks, image, findings, stats }
let state = null; // text key shown in the status line
let current = null, spot = 0, ticked = new Set(), urls = [];
const CATS = ['src', 'fig', 'unit', 'abbr', 'head', 'num', 'rub'];
let rubric = '', editing = true; // the pasted rubric stays in memory only
let sheets = [], sheetState = null, shown = false; // opened Excel files: { name, example, sheets }, in memory only
const idOf = (f) => f.cat + f.key + JSON.stringify({ ...f.v, n: 0 }); // a count may change while you work on the point
const SHEET = /\.(xlsx|xlsm|xls|xlsb|ods|csv|tsv|txt)$/i;
const exact = (v) => num(+v.toPrecision(7), 10);
function refOf(ref) { // where in Excel: "31,02 (Blad1, B2)" or "24,513 (gemiddelde van Blad1, B2:B4)"
  const at = [ref.where, ref.at].filter(Boolean).join(', ');
  return `${exact(ref.v)}${ref.pct ? '%' : ''} (${ref.stat ? t('stat_' + ref.stat, { at }) : at})`;
}
const varsOf = (v) => ({ ...v, ...(typeof v.ref === 'object' && { ref: refOf(v.ref) }), ...(v.list && { list: v.list.slice(0, 12).join('; ') + (v.list.length > 12 ? '; …' : '') }) }); // sources use ref too, for a text
const titleOf = (f) => fill(TEXT[lang][f.key][0], varsOf(f.v));
const moreOf = (f) => f.cat === 'rub' ? (f.facts.length ? f.facts.map(factOf).join(' ') : t('rubSelf')) : fill(TEXT[lang][f.key][1], varsOf(f.v));
function factOf({ key, v }) {
  const lim = v.range && t('lim_' + v.range, { lo: num(v.lo ?? 0), hi: num(v.hi ?? 0) });
  return t('fact_' + key, { ...v, n: num(v.n ?? 0), lim, id: v.id && t('part_' + v.id) });
}
function assess() { // the rubric looks at the other findings, so it goes last
  doc.numbers = sheets.length ? Numbers.run(sheets, doc.blocks, doc.list) : null;
  const own = doc.numbers ? [...doc.own, ...doc.numbers.findings] : doc.own;
  doc.findings = rubric.trim() ? [...own, ...Rubric.run(rubric, doc.blocks, doc.list, doc.stats, own)] : own;
}

async function open(bytes, name, example) {
  state = 'busy'; words();
  let next;
  try {
    const d = await Docx.read(bytes);
    const c = Check.run(d.blocks), s = Structure.run(d.blocks, c.list);
    next = { name, example, ...d, own: [...c.findings, ...s.findings], stats: { ...c.stats, ...s.stats }, list: c.list };
  } catch (e) {
    if (!e.code) console.error(e);
    state = TEXT.nl[e.code] ? e.code : 'unknown';
    words();
    return;
  }
  if (!doc || doc.name !== name) ticked = new Set();
  if (example && !rubric) { rubric = Example.rubric; editing = false; } else if (doc?.example && !example && rubric === Example.rubric) { rubric = ''; editing = true; }
  if (example && !sheets.length) sheets = [{ name: 'DNA-isolatie.xlsx', example: true, sheets: await Sheet.read(Example.sheet(), 'x.xlsx') }];
  else if (!example) sheets = sheets.filter((s) => !s.example);
  doc = next; assess(); state = sheetState = null; current = null;
  $('start').hidden = true; $('work').hidden = false; document.body.className = 'has';
  words(); paper();
  $('desk').scrollTop = 0; scrollTo(0, 0);
}

// Excel files can come before or after the report. The same name again replaces the earlier one.
async function openSheets(files) {
  const add = [];
  sheetState = null;
  for (const f of files) {
    try { add.push({ name: f.name, sheets: await Sheet.read(new Uint8Array(await f.arrayBuffer()), f.name) }); } catch (e) {
      if (!e.code) console.error(e);
      sheetState = { key: TEXT.nl[e.code] ? e.code : 'badSheet', name: f.name };
    }
  }
  if (add.length) sheets = [...sheets.filter((s) => !s.example && !add.some((a) => a.name === s.name)), ...add];
  if (!doc) { state = add.length ? 'sheetFirst' : sheetState.key; return words(); }
  changed();
}
function changed() { // the numbers to compare with are different now
  if (current && ['num', 'rub'].includes(current.cat)) current = null;
  assess(); state = null; words(); marks();
}

function render() { // called at the start and after a change of language
  if (doc) marks();
  words();
}

function words() {
  for (const e of document.querySelectorAll('[data-ta]')) e.setAttribute('aria-label', t(e.dataset.ta));
  $('sample').replaceChildren(...TEXT[lang].sample.map((x) => typeof x === 'string' ? x : el('mark', { className: x[0], textContent: x[1] })));
  $('openText').textContent = t(doc ? 'again' : 'open');
  $('status').textContent = state ? t(state) : '';
  $('status').className = state && !['busy', 'copied', 'sheetFirst'].includes(state) ? 'bad' : '';
  $('clear').hidden = !doc && !state;
  if (doc) { $('name').textContent = doc.example ? t('exampleName') : doc.name; points(); }
}

function points() {
  const focus = document.activeElement?.dataset?.focus;
  const all = doc.findings, open = all.filter((f) => !ticked.has(idOf(f)));
  $('left').textContent = !all.length ? t('leftNone') : open.length ? t('left', { n: open.length, all: all.length }) : t('allDone', { all: all.length });
  $('copy').hidden = !all.length; $('after').hidden = !all.length;
  $('jump').replaceChildren(...CATS.map((cat) => {
    const b = el('button', { type: 'button', className: cat }, `${t(cat)} `, el('b', {}, String(open.filter((f) => f.cat === cat).length)));
    b.onclick = () => $('g-' + cat).scrollIntoView({ block: 'start' });
    return b;
  }));
  $('groups').replaceChildren(...CATS.map((cat) => {
    const mine = all.filter((f) => f.cat === cat), read = cat === 'num' ? '' : t('read_' + cat, doc.stats);
    if (cat === 'rub') return rubricPart(mine, read, all);
    if (cat === 'num') return numberPart(mine, all);
    return el('section', { className: cat, id: 'g-' + cat },
      el('h2', {}, el('span', { textContent: t(cat) })), el('p', { className: 'read', textContent: read }),
      mine.length ? el('ul', {}, ...mine.map((f) => point(f, all.indexOf(f)))) : el('p', { className: 'none', textContent: t('none') }));
  }));
  if (focus) document.querySelector(`[data-focus="${focus}"]`)?.focus({ preventScroll: true });
}

function numberPart(mine, all) {
  const part = el('section', { className: 'num', id: 'g-num' }, el('h2', {}, el('span', { textContent: t('num') }))), say = (textContent, className = 'read') => part.append(el('p', { className, textContent }));
  const input = el('input', { type: 'file', id: 'sheetFile', accept: '.xlsx,.xlsm,.csv,.tsv', multiple: true }), row = el('div', { className: 'row' }, el('label', { className: 'file' }, el('span', { textContent: t(sheets.length ? 'sheetMore' : 'sheetOpen') }), input));
  input.dataset.focus = 'sheet';
  input.onchange = () => { const list = [...input.files]; if (list.length) { seal(); openSheets(list); } };
  if (sheets.length) {
    const drop = el('button', { type: 'button', textContent: t('sheetDrop') });
    drop.onclick = () => { sheets = []; sheetState = null; changed(); document.getElementById('sheetFile').focus(); };
    row.append(drop);
    const { stats, found } = doc.numbers;
    say(t('sheetNames', { names: sheets.map((s) => s.name).join(', ') }));
    say(t('read_num', stats) + (stats.skipped ? ' ' + t('numSkipped', { n: stats.skipped }) : ''));
    if (stats.empty) say(t('numEmpty', { n: stats.empty }), 'bad');
    if (!stats.compared) say(t('numNothing'), 'none');
    else if (mine.length) part.append(el('ul', {}, ...mine.map((f) => point(f, all.indexOf(f)))));
    else say(t('none'), 'none');
    if (found.length) {
      const list = el('details', { open: shown }, el('summary', { textContent: t('numFound', { n: found.length }) }), el('p', { className: 'read', textContent: t('numFoundHint') }),
        el('table', {}, ...found.map((x) => el('tr', {}, el('th', { scope: 'row', textContent: x.x }), el('td', { textContent: refOf(x.ref) + (x.n > 1 ? ' ' + t('numMore', { n: x.n - 1 }) : '') })))));
      list.ontoggle = () => { shown = list.open; };
      part.append(list);
    }
  } else say(t('sheetWhy'));
  if (sheetState) say(`${sheetState.name}: ${t(sheetState.key)}`, 'bad');
  part.append(row);
  return part;
}

function rubricPart(mine, read, all) {
  const part = el('section', { className: 'rub', id: 'g-rub' }, el('h2', {}, el('span', { textContent: t('rub') })), el('p', { className: 'read', textContent: read }));
  if (!editing && mine.length) {
    const change = el('button', { type: 'button', textContent: t('rubChange') });
    change.onclick = () => { editing = true; points(); document.querySelector('#rubricText').focus(); };
    part.append(el('ul', {}, ...mine.map((f) => point(f, all.indexOf(f)))), change);
    return part;
  }
  const area = el('textarea', { id: 'rubricText', rows: 7, value: rubric, spellcheck: false }), go = el('button', { type: 'button', className: 'act', textContent: t('rubGo') });
  const label = el('label', { htmlFor: 'rubricText', textContent: t('rubPaste') });
  area.oninput = () => { rubric = area.value; };
  go.onclick = () => {
    if (!doc.example) seal();
    editing = !Rubric.parse(rubric).length;
    if (current?.cat === 'rub') current = null;
    assess(); points(); marks();
  };
  part.append(label, area, go);
  return part;
}

function point(f, i) {
  const id = idOf(f), box = el('input', { type: 'checkbox', checked: ticked.has(id) }), on = f === current;
  box.setAttribute('aria-label', t('done', { x: titleOf(f) })); box.dataset.focus = 'c' + i;
  box.onchange = () => { box.checked ? ticked.add(id) : ticked.delete(id); points(); marks(); };
  const go = el('button', { type: 'button', className: 'go' }, el('b', { textContent: titleOf(f) }));
  if (f.cat !== 'rub') go.append(el('span', { textContent: moreOf(f) }));
  else {
    if (f.more) go.append(el('span', { textContent: f.more }));
    for (const x of f.facts) go.append(el('span', { className: x.ok === false ? 'no' : '', textContent: (x.ok === false ? '✗ ' : x.ok ? '✓ ' : '') + factOf(x) }));
    if (f.level !== 'fix') go.append(el('em', { textContent: t('rubSelf') }));
  }
  if (f.level === 'check') go.append(el('em', { textContent: t('check') }));
  if (on && f.places.length > 1) go.append(el('i', { textContent: t('next', { k: spot + 1, n: f.places.length }) }));
  go.dataset.focus = 'g' + i;
  if (on) go.setAttribute('aria-current', 'true');
  go.onclick = () => select(f, f === current ? (spot + 1) % (f.places.length || 1) : 0, true);
  return el('li', { className: ticked.has(id) ? 'ticked' : '' }, box, go);
}

function select(f, k, scroll) {
  current = f; spot = k;
  points(); marks();
  const quiet = matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (scroll) document.querySelector('mark.now')?.scrollIntoView({ block: 'center', behavior: quiet ? 'auto' : 'smooth' });
  else document.querySelector('.go[aria-current]')?.scrollIntoView({ block: 'nearest', behavior: quiet ? 'auto' : 'smooth' });
}

// ---------- the report ----------
function paper() {
  urls.forEach((u) => URL.revokeObjectURL(u)); urls = [];
  const out = [];
  let table = null, row = null, cell = null, notes = false;
  doc.blocks.forEach((b, i) => {
    const e = el(b.kind === 'heading' ? 'h' + Math.min(6, b.level + 1) : 'p', { className: b.kind || '' });
    e.dataset.b = i;
    const parts = [];
    for (const name of b.images || []) parts.push(picture(name));
    if (b.text.trim() || b.table !== undefined) parts.push(e);
    if (b.table === undefined) {
      table = null;
      if (b.note && !notes) { notes = true; out.push(el('h2', { id: 'notes' })); }
      out.push(...parts);
      return;
    }
    if (!table || table.id !== b.table) { table = { id: b.table, e: el('table') }; row = cell = null; out.push(el('div', { className: 'wide' }, table.e)); }
    if (!row || row.n !== b.row) { row = { n: b.row, e: el('tr') }; cell = null; table.e.append(row.e); }
    if (!cell || cell.n !== b.cell) { cell = { n: b.cell, e: el('td') }; row.e.append(cell.e); }
    cell.e.append(...parts);
  });
  $('paper').replaceChildren(...out);
  marks();
}

function picture(name) {
  const type = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' }[name.split('.').pop().toLowerCase()];
  const box = el('div', { className: 'pic', textContent: t('image') });
  if (type) doc.image(name).then((bytes) => {
    if (!bytes) return;
    const src = URL.createObjectURL(new Blob([bytes], { type }));
    urls.push(src);
    box.replaceChildren(el('img', { src, alt: '' }));
  }).catch(() => {});
  return box;
}

function marks() {
  const by = new Map();
  for (const f of doc.findings) f.places.forEach((p, k) => { if (p.quiet && f !== current) return; if (!by.has(p.b)) by.set(p.b, []); by.get(p.b).push({ ...p, f, k, now: f === current && k === spot, off: ticked.has(idOf(f)) }); });
  const notes = $('notes');
  if (notes) notes.textContent = t('notes');
  for (const e of $('paper').querySelectorAll('[data-b]')) {
    const text = doc.blocks[e.dataset.b].text, list = by.get(+e.dataset.b);
    if (!list) { if (!e.firstChild) e.textContent = text; continue; }
    const cuts = [...new Set([0, text.length, ...list.flatMap((p) => [p.s, p.e])])].sort((a, b) => a - b), kids = [];
    for (let c = 0; c + 1 < cuts.length; c++) {
      const piece = text.slice(cuts[c], cuts[c + 1]), over = list.filter((p) => p.s <= cuts[c] && p.e >= cuts[c + 1]);
      const top = over.find((p) => p.now) || over.find((p) => !p.off);
      if (!top) { kids.push(piece); continue; }
      const m = el('mark', { className: top.f.cat + (top.now ? ' now' : ''), textContent: piece, title: titleOf(top.f) });
      m.onclick = () => select(top.f, top.k, false);
      kids.push(m);
    }
    e.replaceChildren(...kids);
  }
}

// ---------- controls ----------
onFiles(async (files) => { // a report, Excel files, or both at once
  const tables = files.filter((f) => SHEET.test(f.name)), file = files.find((f) => !SHEET.test(f.name));
  if (file) await open(new Uint8Array(await file.arrayBuffer()), file.name);
  if (tables.length) await openSheets(tables);
});
$('example').onclick = () => open(Example.nl(), 'example', true);
$('back').onclick = () => (document.querySelector('.go[aria-current]') || $('side')).scrollIntoView({ block: 'center' });
$('copy').onclick = async () => {
  const lines = CATS.flatMap((cat) => { const m = doc.findings.filter((f) => f.cat === cat && !ticked.has(idOf(f))); return m.length ? [t(cat), ...m.map((f) => `- ${titleOf(f).replace(/([^?])$/, '$1.')} ${moreOf(f)}`), ''] : []; });
  try { await navigator.clipboard.writeText(lines.join('\n')); state = 'copied'; } catch { state = 'noCopy'; }
  words();
};
start();
