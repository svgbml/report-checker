'use strict';
// An invented report with planted mistakes, built as a real .docx so it takes the same route as your own file.
const Example = (() => {
  const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const p = (text, style) => `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`;
  const table = (rows) => `<w:tbl>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc>${p(c)}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
  const STYLES = '<w:styles>' + [['Kop1', 'heading 1'], ['Kop2', 'heading 2'], ['Bijschrift', 'caption'], ['Inhopg1', 'toc 1'], ['Titel', 'Title']].map(([id, n]) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${n}"/></w:style>`).join('') + '</w:styles>';

  // Stored zip, no compression.
  function zip(files) {
    const enc = new TextEncoder(), parts = [], dir = [];
    let at = 0;
    const head = (sig, n) => { const b = new Uint8Array(n); new DataView(b.buffer).setUint32(0, sig, true); return [b, new DataView(b.buffer)]; };
    for (const [name, text] of Object.entries(files)) {
      const nm = enc.encode(name), data = typeof text === 'string' ? enc.encode(text) : text;
      const [l, lv] = head(0x04034b50, 30), [c, cv] = head(0x02014b50, 46);
      for (const [v, o] of [[lv, 18], [cv, 20]]) { v.setUint32(o, data.length, true); v.setUint32(o + 4, data.length, true); v.setUint16(o + 8, nm.length, true); }
      cv.setUint32(42, at, true);
      parts.push(l, nm, data); dir.push(c, nm);
      at += 30 + nm.length + data.length;
    }
    const [e, ev] = head(0x06054b50, 22), size = dir.reduce((n, b) => n + b.length, 0), n = Object.keys(files).length;
    ev.setUint16(8, n, true); ev.setUint16(10, n, true); ev.setUint32(12, size, true); ev.setUint32(16, at, true);
    const all = [...parts, ...dir, e], out = new Uint8Array(at + size + 22);
    let o = 0;
    for (const b of all) { out.set(b, o); o += b.length; }
    return out;
  }
  const docx = (body, extra = {}) => zip({ 'word/document.xml': `<w:document><w:body>${body}</w:body></w:document>`, 'word/styles.xml': STYLES, ...extra });

  const nl = () => docx([
    p('DNA-isolatie uit wangslijmvlies', 'Titel'),
    p('1 Inleiding', 'Kop1'),
    p('Wangslijmvlies is een bruikbare bron van DNA voor onderzoek (De Vries & Bakker, 2021). Het DNA kan daarna worden vermeerderd met een polymerase chain reaction (PCR). Volgens Smit et al. (2019) hangt de opbrengst vooral af van de lysis. Eerder onderzoek vond geen verschil tussen mannen en vrouwen (Hendriks, 2018).'),
    p('2 Materiaal en methode', 'Kop1'),
    p('Aan elk monster werd 200 µl lysisbuffer en 20 µl proteïnase K toegevoegd. De buizen stonden 10 min bij 56 °C. Daarna werd 200 µL ethanol toegevoegd en 1 min gecentrifugeerd bij 8000 rpm. Het DNA werd geëlueerd in 50ul TE-buffer. De opzet staat in Figuur 1.'),
    p('Figuur 1. Schema van de DNA-isolatie.', 'Bijschrift'),
    p('3 Resultaten', 'Kop1'),
    p('De gemiddelde concentratie was 24,5 ng/µl, zie Tabel 1. De A260/A280-verhouding was gemiddeld 1,87 en lag bij alle monsters boven de grens (Jansen, 2020). Monster 3 bleef met 8.2 ng/µl achter, zoals te zien is in Figuur 3.'),
    p('Tabel 1. DNA-concentratie per monster.', 'Bijschrift'),
    table([['Monster', 'Concentratie (ng/µl)'], ['1', '31,0'], ['2', '34,8'], ['3', '8,2']]),
    p('Figuur 2. Concentratie per monster.', 'Bijschrift'),
    p('4 Conclusie', 'Kop1'),
    p('Literatuurlijst', 'Kop1'),
    p('Jansen, P. (2021). Zuiverheid van DNA meten met UV-spectrofotometrie. Voorbeelduitgever.'),
    p('Mulder, K., & Visser, T. (2017). Werken met spin-kolommen. Voorbeelduitgever.'),
    p('Smit, L., Kok, R., & Meijer, A. (2019). Lysis van epitheelcellen. Voorbeeldtijdschrift, 4(2), 11–19.'),
    p('Vries, H. de, & Bakker, M. (2021). DNA uit wangslijmvlies. Voorbeelduitgever.'),
  ].join(''));
  const rubric = ['Het verslag heeft een inleiding, methode, resultaten, discussie en conclusie', 'Minimaal 5 bronnen', 'Het verslag telt maximaal 1.500 woorden', 'Onpersoonlijk geschreven', 'De conclusie geeft antwoord op de onderzoeksvraag'].join('\n');
  // The measurements behind that report: rows of numbers and texts become one worksheet.
  const xlsx = (rows, extra = {}) => zip({
    'xl/workbook.xml': '<workbook><sheets><sheet name="Metingen" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': `<worksheet><sheetData>${rows.map((r) => `<row>${r.map((c) => typeof c === 'number' ? `<c><v>${c}</v></c>` : `<c t="inlineStr"><is><t>${esc(c)}</t></is></c>`).join('')}</row>`).join('')}</sheetData></worksheet>`,
    ...extra,
  });
  const sheet = () => xlsx([['Monster', 'Concentratie (ng/µl)', 'A260/A280'], [1, 31.02, 1.8], [2, 34.28, 1.82], [3, 8.24, 1.72]]);
  return { nl, rubric, docx, p, table, zip, xlsx, sheet };
})();
if (typeof module !== 'undefined') module.exports = Example;
