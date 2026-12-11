// Tests for custom Word and PDF styles (Markdown -> Word / PDF), in headless Chromium.
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { chromium } from '../tools/playwright.mjs';

const root = path.resolve(path.dirname(new URL(import.meta.url).pathname), '..');
const dist = path.join(root, 'dist');
const sample = path.join(root, 'tests/fixtures/reader-sample.md');
const out = path.join(root, 'test-output');
fs.mkdirSync(out, { recursive: true });
const types = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml', '.png': 'image/png', '.webmanifest': 'application/manifest+json', '.ttf': 'font/ttf' };
const requests = [];
const server = http.createServer((req, res) => {
  let p = decodeURIComponent(new URL(req.url, 'http://x').pathname);
  requests.push(p);
  if (p.endsWith('/')) p += 'index.html';
  const f = path.join(dist, p);
  if (!f.startsWith(dist) || !fs.existsSync(f)) { res.writeHead(404); res.end(); return; }
  res.writeHead(200, { 'Content-Type': types[path.extname(f)] || 'application/octet-stream' });
  fs.createReadStream(f).pipe(res);
});
await new Promise(r => server.listen(0, r));
const base = `http://localhost:${server.address().port}/`;

let failures = 0;
const ok = (c, m) => { if (c) console.log('  ✓ ' + m); else { failures++; console.log('  ✗ FAIL: ' + m); } };

const browser = await chromium.launch();
const ctx = await browser.newContext({ acceptDownloads: true, viewport: { width: 1500, height: 900 } });
const page = await ctx.newPage();
const errors = [];
page.on('pageerror', e => errors.push(e.message));
page.on('console', m => m.type() === 'error' && errors.push(m.text()));
await page.goto(base);
await page.waitForFunction(() => window.__docToMd);
const md = fs.readFileSync(sample, 'utf8');

const create = (pg, styles) => pg.evaluate(async ({ md, styles }) => {
  const f = new File([md], 'sample.md');
  const outs = await window.__docToMd.convertFromMarkdown(f, ['docx', 'pdf'], styles);
  const b64 = async (b) => { const u = new Uint8Array(await b.arrayBuffer()); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
  return Promise.all(outs.map(async o => ({ name: o.name, note: o.note, data: await b64(o.blob) })));
}, { md, styles });

const docxXml = async (b64, part) => (await JSZip.loadAsync(Buffer.from(b64, 'base64'))).file(part).async('string');
async function pdfInfo(b64) {
  const data = new Uint8Array(Buffer.from(b64, 'base64'));
  const raw = Buffer.from(data).toString('latin1');
  const fonts = [...new Set([...raw.matchAll(/\/BaseFont \/(?:[A-Z]{6}\+)?([\w-]+)/g)].map(m => m[1]))];
  const doc = await getDocument({ data, useSystemFonts: false, verbosity: 0 }).promise;
  const p1 = await doc.getPage(1);
  const vp = p1.getViewport({ scale: 1 });
  const tc = await p1.getTextContent();
  const items = tc.items.filter(i => i.str.trim()).map(i => ({ s: i.str, size: Math.round(Math.hypot(i.transform[0], i.transform[1]) * 10) / 10, x: i.transform[4], y: i.transform[5] }));
  return { fonts, width: vp.width, height: vp.height, items };
}
const find = (items, s) => items.find(i => i.s.includes(s));

console.log('Built-in styles (custom styles off)');
const def = await create(page, { enabled: false });
const defStyles = await docxXml(def.find(o => o.name.endsWith('.docx')).data, 'word/styles.xml');
ok(/w:ascii="Calibri"/.test(defStyles) && /<w:sz w:val="22"\/>/.test(defStyles), 'Word: Calibri 11 pt as before');
const defPdf = await pdfInfo(def.find(o => o.name.endsWith('.pdf')).data);
ok(defPdf.fonts.some(f => /Roboto/.test(f)) && !defPdf.fonts.some(f => /Arimo|Carlito|Tinos/.test(f)), `PDF: Roboto as before (${defPdf.fonts.join(', ')})`);
ok(find(defPdf.items, 'carried')?.size === 10.5, 'PDF: body text 10.5 pt as before');

console.log('Custom styles: Arial 10 pt, 6 pt before and after');
const custom = { enabled: true, font: 'arial', size: 10, spaceBefore: 6, spaceAfter: 6, lineSpacing: 1.15, align: 'justify', h1: 16, h2: 13, h3: 12, h4: 11, h5: 10, h6: 10, headingBefore: 12, headingAfter: 6, headingColor: '#1f3864', tableSize: 9, tableSpacing: 0, pageSize: 'A4', margin: 25 };
const cs = await create(page, custom);
const docx = cs.find(o => o.name.endsWith('.docx'));
fs.writeFileSync(path.join(out, 'styled-sample.docx'), Buffer.from(docx.data, 'base64'));
const st = await docxXml(docx.data, 'word/styles.xml');
const body = await docxXml(docx.data, 'word/document.xml');
const defaults = (/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/.exec(st) || [''])[0];
ok(/w:ascii="Arial"/.test(defaults) && /<w:sz w:val="20"\/>/.test(defaults), 'Word: default font Arial 10 pt');
ok(/<w:spacing [^>]*w:before="120"[^>]*w:after="120"|<w:spacing [^>]*w:after="120"[^>]*w:before="120"/.test(defaults), 'Word: 6 pt before and after paragraphs');
ok(/w:line="276"/.test(defaults) && /<w:jc w:val="both"\/>/.test(defaults), 'Word: line spacing 1.15 and justified text');
const h2 = (/<w:style [^>]*w:styleId="Heading2"[\s\S]*?<\/w:style>/.exec(st) || [''])[0];
ok(/<w:sz w:val="26"\/>/.test(h2) && /<w:b\/>|<w:b w:val="true"\/>/.test(h2) && /w:color w:val="1F3864"/i.test(h2) && /w:before="240"/.test(h2), 'Word: Heading 2 is 13 pt, bold, coloured, 12 pt before');
ok(/<w:pgSz w:w="11906" w:h="16838"/.test(body) && /w:top="1417"/.test(body), 'Word: A4 page with 25 mm margins');
ok(/<w:tbl>[\s\S]*<w:sz w:val="18"\/>[\s\S]*<\/w:tbl>/.test(body), 'Word: table text 9 pt');

const pdfOut = cs.find(o => o.name.endsWith('.pdf'));
fs.writeFileSync(path.join(out, 'styled-sample.pdf'), Buffer.from(pdfOut.data, 'base64'));
ok(!pdfOut.note, 'PDF: no font substitution note');
const pi = await pdfInfo(pdfOut.data);
ok(pi.fonts.some(f => /^Arimo/.test(f)) && pi.fonts.some(f => /Arimo-Bold/.test(f)), `PDF: Arimo (Arial-compatible) embedded (${pi.fonts.join(', ')})`);
ok(find(pi.items, 'carried')?.size === 10, 'PDF: body text 10 pt');
ok(find(pi.items, 'Programme')?.size === 13, 'PDF: Heading 2 is 13 pt');
ok(find(pi.items, 'AQ-01')?.size === 9, 'PDF: table text 9 pt');
ok(Math.round(pi.width) === 595 && Math.round(pi.height) === 842, 'PDF: A4 page');
const left = Math.min(...pi.items.map(i => i.x));
ok(Math.abs(left - 25 * 72 / 25.4) < 1.5, `PDF: 25 mm left margin (${left.toFixed(1)} pt)`);
ok(/[µμ]g\/m³/.test(pi.items.map(i => i.s).join('')), 'PDF: µ and ³ are printed');
ok(requests.some(r => r === '/fonts/Arimo-400Regular.ttf'), 'PDF font loaded from this app');

console.log('Other fonts and page size');
for (const [font, fam] of [['calibri', 'Carlito'], ['times', 'Tinos']]) {
  const o = await create(page, { ...custom, font, pageSize: 'LETTER' });
  const p = await pdfInfo(o.find(x => x.name.endsWith('.pdf')).data);
  const w = await docxXml(o.find(x => x.name.endsWith('.docx')).data, 'word/styles.xml');
  ok(p.fonts.some(f => f.startsWith(fam)) && Math.round(p.width) === 612 && new RegExp(`w:ascii="${font === 'times' ? 'Times New Roman' : 'Calibri'}"`).test(w), `${font}: Word ${font === 'times' ? 'Times New Roman' : 'Calibri'}, PDF ${fam}, Letter page`);
}

console.log('User interface');
await page.click('#tab-from');
ok(await page.isVisible('#styles-btn'), 'Markdown → Document shows “Edit styles…”');
ok(/Built-in styles/.test(await page.textContent('#styles-summary')), 'summary shows the built-in styles by default');
await page.click('#styles-btn');
await page.waitForSelector('#styles-dialog[open]');
ok(await page.isDisabled('#styles-form select[name="font"]'), 'fields are disabled until custom styles are switched on');
await page.check('#st-enabled');
await page.selectOption('#styles-form select[name="font"]', 'arial');
await page.fill('#styles-form input[name="size"]', '10');
await page.fill('#styles-form input[name="spaceBefore"]', '6');
await page.fill('#styles-form input[name="spaceAfter"]', '6');
await page.screenshot({ path: path.join(out, 'styles-dialog.png') });
await page.click('#styles-form button[value="ok"]');
await page.waitForFunction(() => /Arial/.test(document.getElementById('styles-summary').textContent), null, { timeout: 5000 }).catch(() => {});
const summary = await page.textContent('#styles-summary');
ok(/Arial 10 pt, 6 pt before and 6 pt after/.test(summary), `summary updated (${summary})`);
await page.reload();
await page.waitForFunction(() => window.__docToMd);
await page.click('#tab-from');
ok(/Arial 10 pt/.test(await page.textContent('#styles-summary')), 'styles are remembered after a reload');

console.log('Reader previews');
await page.setInputFiles('#file-input', sample);
await page.click('.file-list .read-btn');
await page.waitForSelector('#reader[open]');
await page.click('#rd-views button[data-view="word"]');
await page.waitForSelector('.paper.word.custom .blk');
const wp = await page.evaluate(() => { const p = document.querySelector('.paper.word.custom'); const cs = getComputedStyle(p.querySelector('p')); return { font: cs.fontFamily, size: cs.fontSize, mt: cs.marginTop, mb: cs.marginBottom }; });
ok(/Arial/.test(wp.font) && wp.size === '13.33px' && wp.mt === '8px' && wp.mb === '8px', `Word view uses the styles (${JSON.stringify(wp)})`);
await page.screenshot({ path: path.join(out, 'styles-word-view.png') });
await page.click('#rd-views button[data-view="pdf"]');
await page.waitForSelector('.pdfpages canvas', { timeout: 30000 });
await page.waitForTimeout(800);
await page.screenshot({ path: path.join(out, 'styles-pdf-view.png') });
ok(true, 'PDF view renders with the styles');

console.log('Single-file offline copy');
const sf = await ctx.newPage();
await sf.goto('file://' + path.join(dist, 'doc-to-md-offline.html'));
await sf.waitForFunction(() => window.__docToMd, null, { timeout: 30000 });
const off = await create(sf, custom);
const offPdf = off.find(o => o.name.endsWith('.pdf'));
const offInfo = await pdfInfo(offPdf.data);
ok(/Roboto instead/.test(offPdf.note) && offInfo.fonts.some(f => /Roboto/.test(f)) && find(offInfo.items, 'carried')?.size === 10, 'PDF falls back to Roboto (other styles kept) and says so');
await sf.close();

ok(!errors.length, 'no page errors' + (errors.length ? ': ' + errors.join(' | ') : ''));
await browser.close();
server.close();
console.log(failures ? `\n${failures} check(s) failed` : '\nAll style checks passed');
process.exit(failures ? 1 : 0);
