'use strict';
// Reads an .xlsx (with the zip reader from docx.js) or a .csv into sheets:
// { name, cells: [{ r, c, v: number, pct } | { r, c, t: text }], empty }   empty = formulas saved without a result
const Sheet = (() => {
  const fail = (code) => Object.assign(new Error(code), { code });
  const letters = (c) => { let s = ''; for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + (c - 1) % 26) + s; return s; };
  const at = (r, c) => letters(c) + (r + 1);
  const DATES = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);

  const walk = (xml, on) => { // tag names without a prefix: some programs write x:row
    const bare = (f) => f && ((n, a) => f(n.slice(n.indexOf(':') + 1), a));
    Docx.walk(xml, { open: bare(on.open) || (() => {}), close: bare(on.close) || (() => {}), ...(on.text && { text: on.text }) });
  };

  function text(s) { // a cell with text; a number typed as text counts as a number
    s = s.trim();
    const pct = /%$/.test(s), v = Kit.number(s.replace(/\s*%$/, ''));
    return !s ? null : v === null ? { t: s } : { v: pct ? v / 100 : v, pct, raw: s };
  }

  function formats(xml) { // per cell style: is it a date, is it a percentage?
    const codes = new Map(), out = [];
    let inXfs = false;
    walk(xml, {
      open(n, a) {
        if (n === 'numFmt') codes.set(+Docx.attr(a, 'numFmtId'), (Docx.attr(a, 'formatCode') || '').replace(/"[^"]*"|\\.|\[(?!h+\]|m+\]|s+\])[^\]]*\]|[_*]./gi, ''));
        else if (n === 'cellXfs') inXfs = true;
        else if (n === 'xf' && inXfs) {
          const id = +Docx.attr(a, 'numFmtId'), code = codes.get(id);
          out.push({ date: code === undefined ? DATES.has(id) : code !== 'General' && /[dmyhs]/i.test(code), pct: code === undefined ? id === 9 || id === 10 : code.includes('%') });
        }
      },
      close(n) { if (n === 'cellXfs') inXfs = false; },
    });
    return out;
  }

  async function xlsx(bytes) {
    const zip = Docx.entries(bytes), book = await zip.text('xl/workbook.xml');
    if (!book) throw fail('notSheet');
    const rels = new Map(), strings = [], names = [], out = [];
    walk(await zip.text('xl/_rels/workbook.xml.rels'), { open(n, a) { if (n === 'Relationship') { const to = Docx.attr(a, 'Target') || ''; rels.set(Docx.attr(a, 'Id'), to[0] === '/' ? to.slice(1) : 'xl/' + to); } } });
    walk(book, { open(n, a) { if (n === 'sheet') names.push([Docx.attr(a, 'name'), rels.get(Docx.attr(a, 'r:id') || a.match(/:id\s*=\s*"([^"]*)"/)?.[1])]); } });
    let inT = false, skip = false;
    walk(await zip.text('xl/sharedStrings.xml'), {
      open(n) { if (n === 'si') strings.push(''); else if (n === 't') inT = true; else if (n === 'rPh') skip = true; },
      close(n) { if (n === 't') inT = false; else if (n === 'rPh') skip = false; },
      text(s) { if (inT && !skip) strings[strings.length - 1] += Docx.unescape(s); },
    });
    const styles = formats(await zip.text('xl/styles.xml'));
    for (const [name, path] of names) {
      const xml = path && await zip.text(path);
      if (!xml) continue; // a chart sheet
      const sheet = { name, cells: [], empty: 0 };
      let r = -1, c = -1, cell = null, into = null;
      walk(xml, {
        open(n, a) {
          if (n === 'row') { r = Docx.attr(a, 'r') ? Docx.attr(a, 'r') - 1 : r + 1; c = -1; }
          else if (n === 'c') {
            const ref = (Docx.attr(a, 'r') || '').match(/^([A-Z]+)\d+$/);
            c = ref ? [...ref[1]].reduce((x, l) => x * 26 + l.charCodeAt(0) - 64, 0) - 1 : c + 1;
            cell = { type: Docx.attr(a, 't') || 'n', style: styles[+Docx.attr(a, 's') || 0] || {}, v: '', f: false };
          } else if (cell && n === 'f') cell.f = true;
          else if (cell && (n === 'v' || n === 't')) into = n;
        },
        close(n) {
          if (n === 'v' || n === 't') into = null;
          if (n !== 'c' || !cell) return;
          const { type, style, v, f } = cell;
          let x = null;
          if (type === 'n' && v !== '') x = style.date || !isFinite(+v) ? null : { v: +v, pct: !!style.pct };
          else if (type === 's') x = text(strings[+v] || '');
          else if (type === 'str' || type === 'inlineStr') x = text(v);
          if (x) sheet.cells.push({ r, c, ...x });
          if (f && v === '' && type !== 'str') sheet.empty++;
          cell = null;
        },
        text(s) { if (into && cell) cell.v += Docx.unescape(s); },
      });
      out.push(sheet);
    }
    return out;
  }

  async function read(bytes, name) {
    let sheets;
    if (/\.(csv|tsv|txt)$/i.test(name)) {
      let s;
      try { s = new TextDecoder(bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : 'utf-8', { fatal: true }).decode(bytes); } catch { s = new TextDecoder('windows-1252').decode(bytes); }
      const cells = [];
      Kit.parseCsv(s.replace(/^\uFEFF?sep=.\r?\n/i, '')).forEach((row, r) => row.forEach((x, c) => { const y = text(x); if (y) cells.push({ r, c, ...y }); }));
      sheets = [{ name: '', cells, empty: 0 }];
    } else {
      try { sheets = await xlsx(bytes); } catch (e) {
        throw fail(e.code === 'oldDoc' ? 'oldSheet' : e.code === 'notDocx' || e.code === 'notSheet' ? 'notSheet' : 'badSheet');
      }
    }
    if (!sheets.some((s) => s.cells.some((c) => 'v' in c))) throw fail(sheets.some((s) => s.empty) ? 'noResults' : 'noNumbers');
    return sheets;
  }
  return { read, at };
})();
if (typeof module !== 'undefined') module.exports = Sheet;
