// Build: bundles the app into dist/ (PWA) and dist/doc-to-md-offline.html (single file).
import * as esbuild from 'esbuild';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { execSync } from 'node:child_process';
import { ensureOcriaModels, OCRIA_VERSION, OCRIA_FILES } from './tools/ocria-models.mjs';

const root = path.dirname(new URL(import.meta.url).pathname);
const src = path.join(root, 'src');
const dist = path.join(root, 'dist');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
let sha = '';
try { sha = execSync('git rev-parse --short HEAD', { cwd: root, stdio: ['ignore', 'pipe', 'ignore'] }).toString().trim(); } catch { /* not a git checkout */ }
const VERSION = `${pkg.version}${sha ? '+' + sha : ''} (${new Date().toISOString().slice(0, 10)})`;
const workerSrc = path.join(root, 'node_modules/pdfjs-dist/build/pdf.worker.min.mjs');

fs.rmSync(dist, { recursive: true, force: true });
fs.mkdirSync(dist, { recursive: true });

// OCRia-nano 1.5 (optional OCR engine): LiteParse WebAssembly build and Latin-script model files.
// Folder names carry the versions, so the service worker's long-lived OCR cache never mixes them.
const lpPkg = JSON.parse(fs.readFileSync(path.join(root, 'node_modules/@llamaindex/liteparse-wasm/package.json'), 'utf8'));
const ocriaDir = `ocr/ocria-nano-${OCRIA_VERSION}/`;
const ocriaModelsSrc = await ensureOcriaModels(root);
const ocriaOut = path.join(dist, ocriaDir);
fs.mkdirSync(path.join(ocriaOut, 'models'), { recursive: true });
const lpWasm = `liteparse-${lpPkg.version}.wasm`;
fs.copyFileSync(path.join(root, 'node_modules/@llamaindex/liteparse-wasm/pkg/liteparse_wasm_bg.wasm'), path.join(ocriaOut, lpWasm));
for (const f of Object.keys(OCRIA_FILES)) fs.copyFileSync(path.join(ocriaModelsSrc, f), path.join(ocriaOut, 'models', f));
const ocriaWorker = await esbuild.build({
  bundle: true, minify: true, format: 'esm', target: ['chrome109', 'edge109', 'firefox115', 'safari16'], legalComments: 'none', logLevel: 'warning',
  entryPoints: [path.join(src, 'lib/ocria-worker.js')], outdir: ocriaOut, entryNames: 'worker-[hash]', metafile: true,
});
const ocriaWorkerFile = Object.keys(ocriaWorker.metafile.outputs).find(f => f.endsWith('.js'));
// Fonts for PDFs with custom styles: free fonts with the same character widths as Arial,
// Calibri and Times New Roman (SIL Open Font License), served from "fonts/" and loaded on demand.
const PDF_FONTS = { Arimo: 'arimo', Carlito: 'carlito', Tinos: 'tinos' };
const PDF_FONT_FILES = {};
fs.mkdirSync(path.join(dist, 'fonts'), { recursive: true });
for (const [fam, pkgName] of Object.entries(PDF_FONTS)) {
  const dir = path.join(root, 'node_modules/@expo-google-fonts', pkgName);
  const styles = { normal: '400Regular', bold: '700Bold', italics: '400Regular_Italic', bolditalics: '700Bold_Italic' };
  PDF_FONT_FILES[fam] = {};
  for (const [style, v] of Object.entries(styles)) {
    const name = `${fam}-${v.replace('_', '')}.ttf`;
    fs.copyFileSync(path.join(dir, v, `${fam}_${v}.ttf`), path.join(dist, 'fonts', name));
    PDF_FONT_FILES[fam][style] = name;
  }
  fs.copyFileSync(path.join(dir, 'LICENSE_FONT'), path.join(dist, 'fonts', `${fam}-LICENSE.txt`));
}
const OCRIA_DEFINES = {
  __PDF_FONT_FILES__: JSON.stringify(PDF_FONT_FILES),
  __OCRIA_WORKER__: JSON.stringify(ocriaDir + path.basename(ocriaWorkerFile)),
  __OCRIA_WASM__: JSON.stringify(ocriaDir + lpWasm),
  __OCRIA_MODELS__: JSON.stringify(ocriaDir + 'models/'),
  __OCRIA_FILES__: JSON.stringify(Object.keys(OCRIA_FILES).filter(f => f !== 'LICENSE')),
};

const common = {
  bundle: true,
  minify: true,
  target: ['chrome109', 'edge109', 'firefox115', 'safari16'],
  define: { __APP_VERSION__: JSON.stringify(VERSION), ...OCRIA_DEFINES },
  legalComments: 'none',
  logLevel: 'warning',
  external: ['buffer'], // only used by the docx library outside browsers
};

// ---------- 1. PWA build (code split so large libraries load only when needed)
await esbuild.build({
  ...common,
  entryPoints: [path.join(src, 'app.js')],
  outdir: dist,
  format: 'esm',
  splitting: true,
  chunkNames: 'chunks/[name]-[hash]',
});
for (const f of ['index.html', 'styles.css', 'manifest.webmanifest']) fs.copyFileSync(path.join(src, f), path.join(dist, f));
fs.cpSync(path.join(src, 'icons'), path.join(dist, 'icons'), { recursive: true });
fs.copyFileSync(workerSrc, path.join(dist, 'pdf.worker.min.mjs'));

// OCR engine (English): copied next to the app and downloaded only when OCR is first used
const ocrOut = path.join(dist, 'ocr');
fs.mkdirSync(path.join(ocrOut, 'core'), { recursive: true });
fs.mkdirSync(path.join(ocrOut, 'lang'), { recursive: true });
fs.copyFileSync(path.join(root, 'node_modules/tesseract.js/dist/worker.min.js'), path.join(ocrOut, 'worker.min.js'));
for (const f of ['tesseract-core-relaxedsimd-lstm.wasm.js', 'tesseract-core-simd-lstm.wasm.js', 'tesseract-core-lstm.wasm.js']) {
  fs.copyFileSync(path.join(root, 'node_modules/tesseract.js-core', f), path.join(ocrOut, 'core', f));
}
fs.copyFileSync(path.join(root, 'node_modules/@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz'), path.join(ocrOut, 'lang/eng.traineddata.gz'));

const files = [];
const walk = (d) => { for (const f of fs.readdirSync(d)) { const p = path.join(d, f); if (fs.statSync(p).isDirectory()) walk(p); else files.push(path.relative(dist, p).split(path.sep).join('/')); } };
walk(dist);
const precache = ['./', ...files.filter(f => f !== 'index.html' && !f.startsWith('ocr/') && !f.startsWith('fonts/'))];
const hash = crypto.createHash('sha256');
for (const f of files.filter(x => !x.startsWith('ocr/') && !x.startsWith('fonts/')).sort()) hash.update(f).update(fs.readFileSync(path.join(dist, f)));
const cacheVersion = hash.digest('hex').slice(0, 12);
fs.writeFileSync(path.join(dist, 'sw.js'), fs.readFileSync(path.join(src, 'sw.js'), 'utf8')
  .replace('__VERSION__', cacheVersion)
  .replace('__PRECACHE__', JSON.stringify(precache)));

// ---------- 2. Single-file offline build
const one = await esbuild.build({
  ...common,
  entryPoints: [path.join(src, 'app.js')],
  format: 'esm',
  splitting: false,
  write: false,
  outdir: 'out',
});
const mainJs = one.outputFiles.find(f => f.path.endsWith('.js')).contents;
const b64 = (buf) => Buffer.from(buf).toString('base64');
const css = fs.readFileSync(path.join(src, 'styles.css'), 'utf8');
const iconData = 'data:image/svg+xml;base64,' + b64(fs.readFileSync(path.join(src, 'icons/icon.svg')));
const faviconData = 'data:image/svg+xml;base64,' + b64(fs.readFileSync(path.join(src, 'icons/favicon.svg')));
const bootstrap = "(function(){var d=function(id){var s=atob(document.getElementById(id).textContent.trim()),a=new Uint8Array(s.length);for(var i=0;i<s.length;i++)a[i]=s.charCodeAt(i);return URL.createObjectURL(new Blob([a],{type:'text/javascript'}));};window.__PDF_WORKER_URL__=d('pdfw');var m=document.createElement('script');m.type='module';m.src=d('appjs');document.body.appendChild(m);})();";
const shaB = crypto.createHash('sha256').update(bootstrap).digest('base64');
let html = fs.readFileSync(path.join(src, 'index.html'), 'utf8');
html = html
  .replace(/<meta http-equiv="Content-Security-Policy"[^>]*>/, `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'sha256-${shaB}' blob: 'wasm-unsafe-eval'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; worker-src blob:; connect-src blob: data:; object-src 'none'; base-uri 'none'; form-action 'none'">`)
  .replace(/<link rel="manifest"[^>]*>\n?/, '')
  .replace(/<link rel="apple-touch-icon"[^>]*>\n?/, '')
  .replace(/<link rel="icon" href="icons\/favicon\.ico"[^>]*>\n?/, '')
  .replace(/<link rel="icon"[^>]*>/, `<link rel="icon" href="${faviconData}" type="image/svg+xml">`)
  .replace(/<link rel="stylesheet"[^>]*>/, `<style>\n${css}\n</style>`)
  .replace(/<script type="module" src="app.js"><\/script>\n?/, '')
  .replace('src="icons/icon.svg"', `src="${iconData}"`)
  .replace('</body>', `<script type="application/octet-stream" id="pdfw">${b64(fs.readFileSync(workerSrc))}</script>\n<script type="application/octet-stream" id="appjs">${b64(mainJs)}</script>\n<script>${bootstrap}</script>\n</body>`);
fs.writeFileSync(path.join(dist, 'doc-to-md-offline.html'), html);

const size = (f) => (fs.statSync(path.join(dist, f)).size / 1048576).toFixed(2) + ' MB';
console.log(`Built ${VERSION}`);
console.log(`  PWA: ${files.length} files, app.js ${size('app.js')}`);
console.log(`  Offline single file: ${size('doc-to-md-offline.html')}`);
