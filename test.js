'use strict';
const test = require('node:test'), assert = require('node:assert');
const fs = require('node:fs'), { execFileSync } = require('node:child_process');
const TOOL = require('./tool.js'), TEXT = require('./text.js');
for (const f of ['kit-text', 'kit']) require(`./${f}.js`);
const read = (f) => fs.readFileSync(`${__dirname}/${f}`, 'utf8');
const Docx = require('./docx.js'), Check = globalThis.Check = require('./check.js'), Structure = require('./structure.js'), Rubric = require('./rubric.js'), { docx, p, table, nl } = require('./example.js');

const check = async (...parts) => { const d = await Docx.read(docx(parts.join(''))); return { ...Check.run(d.blocks), blocks: d.blocks }; };
const brief = (r, cat) => r.findings.filter((f) => !cat || f.cat === cat).map((f) => [f.key, f.v.cite || f.v.ref || f.v.fig || f.v.b || f.v.u || f.v.n].join(' '));
const LIST = p('Literatuurlijst', 'Kop1');
const src = async (body, ...refs) => brief(await check(p(body), LIST, ...refs.map((r) => p(r))), 'src');

test('example: exactly the planted mistakes', async () => {
  const r = Check.run((await Docx.read(nl())).blocks);
  assert.deepEqual(brief(r), [
    'cite_missing Hendriks, 2018', 'cite_year Jansen, 2020', 'unused Mulder, K., & Visser, T. (2017)',
    'capUnused Figuur 2', 'figMissing Figuur 3',
    'unitWrong ul', 'litreMix µL', 'spaceMix 50ul', 'decimalMix 8.2 ng',
  ]);
});

test('citations that are fine give no finding', async () => {
  assert.deepEqual(await src(
    'Zie (Van den Berg, 2019, p. 12; NFI, 2020) en de Vries en Bakker (2021). Volgens Müller et al. (2018) klopt dit (Smit e.a., z.d.). Het Nederlands Forensisch Instituut (2020) ook. ' +
    'Dit bleek later (Kok, geciteerd in Smit et al., z.d.) en (Achterberg, 2010, in Berg, 2019, p. 21) en het Rijksinstituut voor Volksgezondheid en Milieu (RIVM, 2022), later het RIVM (2022) en (Voedsel- en Warenautoriteit (NVWA), 2021), en (eerder beschreven door Berg, 2019) en (P. Bos, persoonlijke communicatie, 3 maart 2024). Gemeten op (12 maart 2024) met n (n = 20, 2020). Zie ook (WHO, 2022a, 2022b) en ("Losse titel", 2015). Dat staat in Berg (2019) en (ISO, 2017), gemaakt in (Microsoft Excel 2019).',
    'Berg, J. van den. (2019). Titel. Uitgever.', 'Rijksinstituut voor Volksgezondheid en Milieu. (2022). Titel.', 'Voedsel- en Warenautoriteit. (2021). Titel.', 'Nederlands Forensisch Instituut. (2020). Titel. https://x.nl', 'Vries, H. de, & Bakker, M. (2021). Titel.',
    'Müller, A., Kok, B., & Smit, C. (2018, 3 mei). Titel.', 'Smit, L., Kok, R., & Bos, A. (z.d.). Titel.', 'World Health Organization. (2022a). Titel.', 'World Health Organization. (2022b). Titel.', 'Losse titel. (2015). Site.', 'International Organization for Standardization. (2017). ISO/IEC 17025.'), []);
});

test('citations with a problem', async () => {
  const refs = ['Jansen, P. (2019a). Een.', 'Jansen, P. (2019b). Twee.', 'Pietersen, K. (2020). Drie.', 'Bakker, A., & Smit, B. (2021). Vier.'];
  assert.deepEqual(await src('A (Jansen, 2019). B (Pieterson, 2020). C (Bakker & Visser, 2021). D (Onbekend, 2011). Volgens Nieman (2012) ook. (Jansen, 2019a; Jansen, 2019b)', ...refs),
    ['cite_letter Jansen, 2019', 'cite_spelling Pieterson, 2020', 'cite_coauthor Bakker & Visser, 2021', 'cite_missing Onbekend, 2011', 'cite_missing Nieman (2012)']);
});

test('no list, and a list nobody cites', async () => {
  assert.deepEqual(brief(await check(p('Dit klopt (Jansen, 2019).'))), ['noList 1']);
  assert.deepEqual(await src('Geen bronnen hier.', 'Jansen, P. (2019). Een.'), ['noCites 1']);
});

test('the list ends at the appendix', async () => {
  const r = await check(p('Dit klopt (Jansen, 2019).'), LIST, p('Jansen, P. (2019). Een.'), p('Bijlage 1', 'Kop1'), p('Ruwe data van 12 maart 2020 en nog veel meer tekst in de bijlage.'));
  assert.deepEqual(brief(r), []);
  assert.equal(r.stats.refs, 1);
});

test('numbered citations: square, round and superscript', async () => {
  const refs = ['1. Jansen P. Een. Blad. 2019;3:1.', '2. Bakker L. Twee. Blad. 2020;3:1.', '3. Smit K. Drie. Blad. 2021;3:1.'];
  assert.deepEqual(await src('Dit klopt [1] en dat [4].', ...refs), ['numMissing 4', 'unused [2] Bakker L. Twee. Blad. (2020)', 'unused [3] Smit K. Drie. Blad. (2021)']);
  assert.deepEqual(await src('Dit klopt [1-3].', ...refs), []);
  assert.deepEqual(await src('Dit klopt (1,2) en dat (3).', ...refs), []);
  const sup = (t) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>${t}</w:t></w:r>`;
  const r = await check(`<w:p><w:r><w:t>Het oppervlak was 5 cm</w:t></w:r>${sup('2')}<w:r><w:t>. Dit is bekend.</w:t></w:r>${sup('1,3')}</w:p>`, LIST, ...refs.map((x) => p(x)));
  assert.deepEqual(brief(r, 'src'), ['unused [2] Bakker L. Twee. Blad. (2020)']);
});

test('figure mentions: ranges, lists, panels, abbreviations', async () => {
  const caps = [1, 2, 3, 4, 5, 6].map((n) => p(`Figuur ${n}. Titel.`, 'Bijschrift'));
  assert.deepEqual(brief(await check(p('Zie figuren 1 t/m 3 en Fig. 4a en b. In Figuur 5 en 6 staat meer.'), ...caps)), []);
  assert.deepEqual(brief(await check(p('Zie figuren 1, 2 en 3, figuur 4-5.'), ...caps)), ['capUnused Figuur 6']);
  assert.deepEqual(brief(await check(p('Zie Figuur 3.1 en Tabel 2.'), p('Figuur 3-1 Titel', 'Bijschrift'), p('Tabel 2', 'Bijschrift'))), []);
});

test('a sentence that starts with Figuur 1 is not a caption', async () => {
  const img = '<w:p><w:r><w:drawing><a:blip r:embed="x"/></w:drawing></w:r></w:p>';
  assert.deepEqual(brief(await check(img, p('Figuur 1 Opstelling van de proef'), p('Figuur 1 laat zien dat het werkt.'))), []);
  assert.deepEqual(brief(await check(img, p('Figuur 1 Opstelling van de proef'), p('Meer tekst.'))), ['capUnused Figuur 1']);
});

test('table of figures and table of contents do not count as a mention', async () => {
  const toc = `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC \\c "Figuur"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Figuur 1. Titel 5</w:t></w:r></w:p><w:p><w:r><w:t>Figuur 2. Titel 6</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
  assert.deepEqual(brief(await check(toc, p('Zie Figuur 2.'), p('Figuur 1. Titel', 'Bijschrift'), p('Figuur 2. Titel', 'Bijschrift'))), ['capUnused Figuur 1']);
});

test('units: consistent text is left alone', async () => {
  assert.deepEqual(brief(await check(p('Voeg 5 mL toe aan 200 µL (2 mg/mL, 0,5 M, pH 7,4) bij 37 °C, 5% CO2. In de 1990s, 3M tape, IL-2 g, 1.000 mg en 10 km.'))), []);
});

test('units: mixed notation', async () => {
  assert.deepEqual(brief(await check(p('Voeg 5 ml, 6 ml en 7 mL toe.'))), ['litreMix mL']);
  assert.deepEqual(brief(await check(p('Eerst 5 min, dan 10 min, dan 3 minuten en 30 sec.'))), ['unitWrong sec', 'unitWord minuten']);
  assert.deepEqual(brief(await check(p('Los 5 % en 6% en 7% op bij 37 °C en 4°C.'))), ['spaceMix 4°C', 'pctMix 5 %']);
  assert.deepEqual(brief(await check(p('Weeg 1,5 g en 2.5 g en 3,5 g.'))), ['decimalMix 2.5 g']);
});

test('deleted text is skipped, inserted text is read', async () => {
  const r = await check('<w:p><w:del><w:r><w:delText>oud</w:delText><w:t>5 ml</w:t></w:r></w:del><w:ins><w:r><w:t>5 mL &amp; meer</w:t></w:r></w:ins></w:p>');
  assert.equal(r.blocks[0].text, '5 mL & meer');
});

test('files that are not a .docx', async () => {
  await assert.rejects(Docx.read(new Uint8Array(100)), { code: 'notDocx' });
  await assert.rejects(Docx.read(Uint8Array.of(0xD0, 0xCF, 0x11, 0xE0, ...new Uint8Array(50))), { code: 'oldDoc' });
  await assert.rejects(Docx.read(docx(p(''))), { code: 'empty' });
});

// ---------- abbreviations, headings, rubric ----------
const KOP3 = '<w:styles>' + [['Kop1', 'heading 1'], ['Kop2', 'heading 2'], ['Kop3', 'heading 3'], ['Inhopg1', 'toc 1'], ['Bijschrift', 'caption']].map(([id, n]) => `<w:style w:styleId="${id}"><w:name w:val="${n}"/></w:style>`).join('') + '</w:styles>';
const whole = async (...parts) => {
  const { blocks } = await Docx.read(docx(parts.join(''), { 'word/styles.xml': KOP3 })), c = Check.run(blocks), s = Structure.run(blocks, c.list);
  return { blocks, list: c.list, stats: { ...c.stats, ...s.stats }, findings: [...c.findings, ...s.findings], tell: s.findings.map((f) => [f.key, f.v.h || f.v.a || ''].join(' ').trim()) };
};

test('example: planted abbreviation, heading and rubric points', async () => {
  const { blocks } = await Docx.read(nl()), c = Check.run(blocks), s = Structure.run(blocks, c.list);
  assert.deepEqual(s.findings.map((f) => f.key + ' ' + (f.v.a || f.v.h)), ['abbrNone TE', 'abbrOnce PCR', 'headEmpty 4 Conclusie']);
  const r = Rubric.run(require('./example.js').rubric, blocks, c.list, { ...c.stats, ...s.stats }, [...c.findings, ...s.findings]);
  assert.deepEqual(r.map((x) => x.level), ['fix', 'fix', 'seen', 'seen', 'fix']);
});

test('abbreviations: explained ones are fine, also translated, plural and turned around', async () => {
  assert.deepEqual((await whole(p('De polymerasekettingreactie (PCR) werkt; PCR is snel. Short tandem repeats (STR’s) en STR-loci. ANOVA (analysis of variance) geeft p, ANOVA werkt. Het Nederlands Forensisch Instituut (NFI, 2020) en het NFI. Ook de World Health Organization (WHO, 2017).'),
    p('NaCl, MgCl2, KOH, DNA, D3S1358, GATTACA, hoofdstuk IV, 5 MHz, GraphPad en dit is NIET zo, niet echt. Zie https://x.nl/ABC.'))).tell, []);
});

test('abbreviations with a problem', async () => {
  assert.deepEqual((await whole(p('De RFU was hoog. Relative fluorescence units (RFU) zijn eenheden. In EDTA. Limit of detection (LOD).'), p('Weer relative fluorescence units (RFU).'))).tell, ['abbrLate RFU', 'abbrTwice RFU', 'abbrNone EDTA', 'abbrOnce LOD']);
});

test('list of abbreviations, as table and as lines', async () => {
  assert.deepEqual((await whole(p('Afkortingen', 'Kop1'), table([['PCR', 'polymerase chain reaction'], ['LOD', 'limit of detection']]), p('Tekst', 'Kop1'), p('Met PCR.'))).tell, ['abbrListed LOD']);
  assert.deepEqual((await whole(p('Lijst van afkortingen', 'Kop1'), p('PCR: polymerase chain reaction'), p('Tekst', 'Kop1'), p('Met PCR.'))).tell, []);
});

test('headings: a good outline gives nothing', async () => {
  assert.deepEqual((await whole(p('1 Inleiding\t3', 'Inhopg1'), p('2 Methode\t4', 'Inhopg1'), p('1 Inleiding', 'Kop1'), p('a'), p('2 Methode', 'Kop1'), p('2.1 Een', 'Kop2'), p('a'), p('2.2 Twee', 'Kop2'), p('a'))).tell, []);
});

test('headings with a problem', async () => {
  assert.deepEqual((await whole(p('1 Inleiding\t3', 'Inhopg1'), p('2 Werkwijze\t4', 'Inhopg1'), p('1 Inleiding', 'Kop1'), p('a'), p('2 Methode', 'Kop1'), p('2.1 Een:', 'Kop2'), p('a'), p('2.3 Drie', 'Kop2'), p('a'), p('3 Resultaten', 'Kop1'), p('Diep', 'Kop3'), p('a'), p('4 Slot', 'Kop1'), p('4.1 Een', 'Kop2'), p('a'), p('5 Leeg', 'Kop1'))).tell,
    ['headDot 2.1 Een:', 'headSkip Diep', 'headLone 4.1 Een', 'headEmpty 5 Leeg', 'headNumber 2.3 Drie', 'tocOld 2 Werkwijze', 'tocMissing 2 Methode']);
});

test('rubric: a table from Word, limits, and never more than what was counted', async () => {
  const w = await whole(p('Samenvatting', 'Kop1'), p('een twee drie vier vijf zes'), p('Methode', 'Kop1'), p('Wij deden dit met een hypothese.'), p('Literatuurlijst', 'Kop1'), p('Jansen, P. (2019). Een titel van tien woorden telt hier dus niet mee.'));
  const look = (text) => Rubric.run(text, w.blocks, w.list, w.stats, []).map((r) => [r.v.text, r.level, ...r.facts.map((f) => `${f.key} ${f.ok} ${f.v.n ?? ''}`.trim())]);
  assert.deepEqual(look('Criterium\tOnvoldoende\tGoed\n1. Samenvatting van maximaal 5 woorden\tte lang\tkort\n\n'), [['Samenvatting van maximaal 5 woorden', 'fix', 'wordsIn false 6', 'section true']]);
  assert.deepEqual(look('10-20 woorden\nminimaal 2.000 woorden\n12 woorden (± 10%)\n12 woorden'), [['10-20 woorden', 'seen', 'words true 12'], ['minimaal 2.000 woorden', 'fix', 'words false 12'], ['12 woorden (± 10%)', 'seen', 'words true 12'], ['12 woorden', 'seen', 'words null 12']]);
  assert.deepEqual(look('ten minste drie bronnen\nBevat een discussie\nGeen ik-vorm\nDe hypothese is helder\nGoed Nederlands').map((r) => r.slice(1)), [['fix', 'sources false 1'], ['fix', 'noSection false'], ['fix', 'person false 1'], ['seen', 'term null 1'], ['self']]);
});

test('every finding has a text', () => {
  const src = read('check.js');
  for (const [, k] of src.matchAll(/key: '(\w+[a-z])'/g)) assert.ok(TEXT.nl[k], k);
  for (const [, k] of read('structure.js').matchAll(/add\('(?:fix|check)', '(\w+)'/g)) assert.ok(TEXT.nl[k], k);
  for (const [, , k] of read('rubric.js').matchAll(/\b(add|count|points)\((?:p\.length \? )?'(\w+)'/g)) assert.ok(TEXT.nl['fact_' + k], k);
  for (const k of ['missing', 'year', 'letter', 'spelling', 'coauthor']) assert.ok(TEXT.nl['cite_' + k], k);
  for (const k of ['unitWrong', 'litreMix', 'unitMix', 'unitWord', 'spaceMix', 'spaceNone', 'pctMix', 'decimalMix']) assert.ok(TEXT.nl[k], k);
});

// ---------- the same in every tool: keep these ----------

test('tables: separators, quotes and numbers', () => {
  assert.deepEqual(Kit.parseCsv('\uFEFFa;b\r\n"x;1";"say ""hi"""\r\n\r\n'), [['a', 'b'], ['x;1', 'say "hi"']]);
  assert.deepEqual(Kit.parseCsv('a,b\n1,\n'), [['a', 'b'], ['1', '']]);
  assert.deepEqual(['12,4', '1.234,5', '1,234.5', '1.234.567', '-0.5', '1e-3', 'A1', '', '1,2,3'].map(Kit.number), [12.4, 1234.5, 1234.5, 1234567, -0.5, 0.001, null, null, null]);
  assert.equal(Kit.toCsv([['a;b', 1.5, '=1+1', '-3', null]], 'nl'), `\uFEFF"a;b";1,5;'=1+1;-3;\r\n`);
  assert.ok(Kit.isNewer('1.10.0', '1.9.3') && !Kit.isNewer('1.0.0', '1.0.0') && !Kit.isNewer('0.9.9', '1.0.0'));
});

test('Dutch and English have the same texts, and every text that is used exists', () => {
  const gaps = (s) => [...JSON.stringify(s).matchAll(/\{(\w+)\}/g)].map((m) => m[1]).sort();
  for (const T of [TEXT, KIT_TEXT]) {
    assert.deepEqual(Object.keys(T.nl).sort(), Object.keys(T.en).sort());
    for (const k of Object.keys(T.nl)) {
      assert.deepEqual(gaps(T.nl[k]), gaps(T.en[k]), k);
      assert.equal(Array.isArray(T.nl[k]) && T.nl[k].length, Array.isArray(T.en[k]) && T.en[k].length, k);
    }
  }
  const source = read('index.html') + read('app.js') + read('kit.js');
  for (const [, k] of source.matchAll(/(?:data-t="|\bt\(')(\w+)["']/g)) if (!k.endsWith('_')) assert.ok(k in TEXT.nl || k in KIT_TEXT.nl, k);
});

test('every element that the code asks for is on the page', () => {
  const html = read('index.html');
  for (const [, id] of (read('app.js') + read('kit.js')).replace("$('notes')", '').matchAll(/\$\('([\w-]+)'\)/g)) assert.ok(html.includes(`id="${id}"`), id);
});

test('the build is one file that loads nothing from elsewhere', () => {
  execFileSync(process.execPath, [`${__dirname}/build.js`]);
  const html = read(`dist/${TOOL.file}`);
  assert.match(html, /Content-Security-Policy" content="default-src 'none'/);
  assert.doesNotMatch(html, /<script[^>]+src=|<link[^>]+href="(?!data:)|@import/);
});
