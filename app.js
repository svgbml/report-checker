'use strict';
// kit.js supplies $, el, t, lang, onFiles, seal and start. Opening a file calls seal(), after which the browser refuses every connection.
const fill = (s, v = {}) => s.replace(/\{(\w+)\}/g, (_, k) => v[k] ?? '');

let doc = null; // { name, example, blocks, image, findings, stats }
let state = null; // text key shown in the status line
let current = null, spot = 0, ticked = new Set(), urls = [];
const idOf = (f) => f.cat + f.key + JSON.stringify(f.v);
const titleOf = (f) => fill(TEXT[lang][f.key][0], f.v), moreOf = (f) => fill(TEXT[lang][f.key][1], f.v);

async function open(bytes, name, example) {
  state = 'busy'; words();
  let next;
  try {
    const d = await Docx.read(bytes);
    next = { name, example, ...d, ...Check.run(d.blocks) };
  } catch (e) {
    if (!e.code) console.error(e);
    state = TEXT.nl[e.code] ? e.code : 'unknown';
    words();
    return;
  }
  if (!doc || doc.name !== name) ticked = new Set();
  doc = next; state = null; current = null;
  $('start').hidden = true; $('work').hidden = false; document.body.className = 'has';
  words(); paper();
  $('desk').scrollTop = 0; scrollTo(0, 0);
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
  $('status').className = state && !['busy', 'copied'].includes(state) ? 'bad' : '';
  $('clear').hidden = !doc && !state;
  if (doc) { $('name').textContent = doc.example ? t('exampleName') : doc.name; points(); }
}

function points() {
  const focus = document.activeElement?.dataset?.focus;
  const all = doc.findings, open = all.filter((f) => !ticked.has(idOf(f)));
  $('left').textContent = !all.length ? t('leftNone') : open.length ? t('left', { n: open.length, all: all.length }) : t('allDone', { all: all.length });
  $('copy').hidden = !all.length; $('after').hidden = !all.length;
  $('groups').replaceChildren(...['src', 'fig', 'unit'].map((cat) => {
    const mine = all.filter((f) => f.cat === cat), read = t('read_' + cat, doc.stats);
    return el('section', { className: cat },
      el('h2', {}, el('span', { textContent: t(cat) })), el('p', { className: 'read', textContent: read }),
      mine.length ? el('ul', {}, ...mine.map((f) => point(f, all.indexOf(f)))) : el('p', { className: 'none', textContent: t('none') }));
  }));
  if (focus) document.querySelector(`[data-focus="${focus}"]`)?.focus({ preventScroll: true });
}

function point(f, i) {
  const id = idOf(f), box = el('input', { type: 'checkbox', checked: ticked.has(id) }), on = f === current;
  box.setAttribute('aria-label', t('done', { x: titleOf(f) })); box.dataset.focus = 'c' + i;
  box.onchange = () => { box.checked ? ticked.add(id) : ticked.delete(id); points(); marks(); };
  const go = el('button', { type: 'button', className: 'go' }, el('b', { textContent: titleOf(f) }), el('span', { textContent: moreOf(f) }));
  if (f.level === 'check') go.append(el('em', { textContent: t('check') }));
  if (on && f.places.length > 1) go.append(el('i', { textContent: t('next', { k: spot + 1, n: f.places.length }) }));
  go.dataset.focus = 'g' + i;
  if (on) go.setAttribute('aria-current', 'true');
  go.onclick = () => select(f, f === current ? (spot + 1) % f.places.length : 0, true);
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
  for (const f of doc.findings) f.places.forEach((p, k) => { if (!by.has(p.b)) by.set(p.b, []); by.get(p.b).push({ ...p, f, k, now: f === current && k === spot, off: ticked.has(idOf(f)) }); });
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
onFiles(async ([file]) => open(new Uint8Array(await file.arrayBuffer()), file.name));
$('example').onclick = () => open(Example.nl(), 'example', true);
$('back').onclick = () => (document.querySelector('.go[aria-current]') || $('side')).scrollIntoView({ block: 'center' });
$('copy').onclick = async () => {
  const lines = ['src', 'fig', 'unit'].flatMap((cat) => { const m = doc.findings.filter((f) => f.cat === cat && !ticked.has(idOf(f))); return m.length ? [t(cat), ...m.map((f) => `- ${titleOf(f)}. ${moreOf(f)}`), ''] : []; });
  try { await navigator.clipboard.writeText(lines.join('\n')); state = 'copied'; } catch { state = 'noCopy'; }
  words();
};
start();
