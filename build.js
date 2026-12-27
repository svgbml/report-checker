// Makes dist/Report-Checker.html: the whole program in one file that opens with a double click.
// The policy line makes the browser itself refuse every network connection.
const fs = require('node:fs');
const CSP = `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src blob: data:; base-uri 'none'; form-action 'none'">`;
const html = fs.readFileSync('index.html', 'utf8')
  .replace('<meta charset="utf-8">', (m) => `${m}\n${CSP}`)
  .replace(/<script src="(.+?)"><\/script>/g, (_, f) => `<script>\n${fs.readFileSync(f, 'utf8')}</script>`);
fs.mkdirSync('dist', { recursive: true });
fs.writeFileSync('dist/Report-Checker.html', html);
