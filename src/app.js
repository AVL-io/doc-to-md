// User interface.
import { convertToMarkdown, convertFromMarkdown, DEFAULT_OPTIONS, TO_MD_EXT, FROM_MD_EXT, extOf, mdName } from './lib/convert.js';
import { setPdfWorkerSrc } from './lib/pdf-reader.js';
import { ocrSupported } from './lib/scan.js';
import { el, download, mdBlob, sleep } from './lib/util.js';
import { loadStyles, saveStyles, normalizeStyles, describeStyles, DEFAULT_STYLES } from './lib/doc-styles.js';

const VERSION = typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : 'dev';
const $ = (id) => document.getElementById(id);
// files waiting to be converted and results are both kept per tab
const state = { mode: 'to', queues: { to: [], from: [] }, results: { to: [], from: [] } };
Object.defineProperty(state, 'files', {
  get: () => state.queues[state.mode],
  set: (v) => { state.queues[state.mode] = v; },
});
const MODE_NAME = { to: 'Document → Markdown', from: 'Markdown → Document' };

// The single-file offline build provides the PDF worker as a blob URL.
setPdfWorkerSrc(window.__PDF_WORKER_URL__ || './pdf.worker.min.mjs');

// ------------------------------------------------------------ storage (per-viewer preferences only)
const PREF_KEY = 'doc-to-md:options';
function loadPrefs() {
  try { return { ...DEFAULT_OPTIONS, autoDownload: true, downloadReports: false, ...JSON.parse(localStorage.getItem(PREF_KEY) || '{}') }; }
  catch { return { ...DEFAULT_OPTIONS, autoDownload: true, downloadReports: false }; }
}
function savePrefs(p) { try { localStorage.setItem(PREF_KEY, JSON.stringify(p)); } catch { /* storage unavailable */ } }

// ------------------------------------------------------------ helpers
function fmtSize(n) {
  if (n < 1024) return n + ' B';
  if (n < 1048576) return (n / 1024).toFixed(0) + ' KB';
  return (n / 1048576).toFixed(1) + ' MB';
}
// ------------------------------------------------------------ mode / tabs
function setMode(mode) {
  state.mode = mode;
  document.body.dataset.mode = mode;   // drives the colour theme of each mode
  $('tab-to').setAttribute('aria-selected', String(mode === 'to'));
  $('tab-from').setAttribute('aria-selected', String(mode === 'from'));
  const steps = mode === 'to'
    ? ['Add documents', 'Choose what to remove', 'Download .md + report']
    : ['Add .md files', 'Pick output formats', 'Download documents'];
  $('steps').replaceChildren(...steps.map((s, i) => el('li', {}, el('span', { class: 'n' }, String(i + 1)), s)));
  $('dz-icon').textContent = mode === 'to' ? '📄' : '📝';
  $('dz-title').textContent = mode === 'to' ? 'Drop Word, Excel or PDF documents' : 'Drop Markdown (.md) files';
  $('dz-sub').replaceChildren(...(mode === 'to' ? ['PDF', 'DOCX', 'XLSX'] : ['MD']).map(t => el('span', { class: 'chip' }, t)), el('span', {}, ' or click to choose'));
  $('file-input').accept = (mode === 'to' ? TO_MD_EXT : FROM_MD_EXT).map(e => '.' + e).join(',');
  $('formats').hidden = mode !== 'from';
  $('styles-row').hidden = mode !== 'from';
  $('styles-summary').textContent = describeStyles(loadStyles());
  $('convert-btn').textContent = mode === 'to' ? 'Convert to Markdown' : 'Create documents';
  $('progress').hidden = true;
  renderFiles();
  renderResults();
}

// ------------------------------------------------------------ file intake
/** Each file goes to the converter that handles its type, whichever tab is open. */
function addFiles(list) {
  const added = { to: [], from: [] };
  const rejected = [];
  for (const f of list) {
    const ext = extOf(f.name);
    const mode = TO_MD_EXT.includes(ext) ? 'to' : FROM_MD_EXT.includes(ext) ? 'from' : null;
    if (!mode) { rejected.push(f.name); continue; }
    const q = state.queues[mode];
    if (!q.some(x => x.name === f.name && x.size === f.size)) { q.push(f); added[mode].push(f.name); }
  }
  const here = state.mode, other = here === 'to' ? 'from' : 'to';
  if (!added[here].length && added[other].length) {
    // everything dropped belongs to the other converter: switch to it
    setMode(other);
    notify('info', `${plural(added[other].length, 'file')} moved to ${MODE_NAME[other]}`,
      `${typeLabel(other)} are converted here, so the app switched to this converter.`);
  } else if (added[other].length) {
    notify('info', `${plural(added[other].length, 'file')} added to ${MODE_NAME[other]}`,
      `${added[other].join(', ')}. ${typeLabel(other)} belong to the other converter.`,
      { label: `Go to ${MODE_NAME[other]}`, run: () => setMode(other) });
  }
  if (rejected.length) {
    notify('warn', `${plural(rejected.length, 'file')} not added`,
      `${rejected.join(', ')}. Supported: .pdf, .docx, .xlsx (to Markdown) and .md (to documents). Older .doc and .xls files must first be saved as .docx or .xlsx.`);
  }
  renderFiles();
}

const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
const typeLabel = (mode) => (mode === 'from' ? 'Markdown (.md) files' : 'Word, Excel and PDF files');

// ------------------------------------------------------------ in-app notices (replace browser pop-ups)
function notify(kind, title, text, action) {
  const box = $('notices');
  const close = () => { n.classList.add('leaving'); setTimeout(() => n.remove(), 200); };
  const n = el('div', { class: `notice ${kind}`, role: kind === 'warn' ? 'alert' : 'status' },
    el('span', { class: 'notice-icon', 'aria-hidden': 'true' }, kind === 'warn' ? '⚠️' : 'ℹ️'),
    el('div', { class: 'notice-body' }, el('b', {}, title), text ? el('p', {}, text) : null,
      action ? el('button', { class: 'btn small', onclick: () => { action.run(); close(); } }, action.label) : null),
    el('button', { class: 'icon-btn', 'aria-label': 'Dismiss', onclick: close }, '✕'));
  box.append(n);
  setTimeout(close, kind === 'warn' ? 12000 : 8000);
}

function askConfirm(title, text, okLabel = 'OK') {
  const dlg = $('confirm-dialog');
  $('confirm-title').textContent = title;
  $('confirm-text').textContent = text;
  $('confirm-ok').textContent = okLabel;
  return new Promise((resolve) => {
    dlg.addEventListener('close', () => resolve(dlg.returnValue === 'ok'), { once: true });
    dlg.returnValue = '';
    dlg.showModal();
  });
}

function renderFiles() {
  // show how many files are waiting in each converter on its card
  for (const m of ['to', 'from']) {
    const n = state.queues[m].length;
    const badge = $(`count-${m}`);
    badge.textContent = n ? String(n) : '';
    badge.hidden = !n;
    badge.title = n ? `${plural(n, 'file')} waiting` : '';
  }
  const ul = $('file-list');
  ul.replaceChildren(...state.files.map((f, i) => {
    const readable = state.mode === 'from';
    return el('li', {},
      el('span', { class: 'type-tag' }, extOf(f.name)),
      readable
        ? el('button', { class: 'name link', title: `Read ${f.name}`, onclick: () => openQueueReader(i) }, f.name)
        : el('span', { class: 'name', title: f.name }, f.name),
      f.edited ? el('span', { class: 'pill-n edited', title: 'Edited in the reader. The edited text is used for conversion.' }, 'Edited') : null,
      el('span', { class: 'meta' }, fmtSize(f.size)),
      readable ? el('button', { class: 'btn small read-btn', onclick: () => openQueueReader(i) }, '👁 Read') : null,
      el('button', { class: 'icon-btn', title: 'Remove', 'aria-label': `Remove ${f.name}`, onclick: () => { state.files.splice(i, 1); renderFiles(); } }, '✕'),
    );
  }));
  $('convert-btn').disabled = !state.files.length;
  $('clear-btn').hidden = !state.files.length;
}

function setupDropzone() {
  const dz = $('dropzone');
  const input = $('file-input');
  input.addEventListener('change', () => { addFiles([...input.files]); input.value = ''; });
  dz.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  ['dragenter', 'dragover'].forEach(t => dz.addEventListener(t, (e) => { e.preventDefault(); dz.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(t => dz.addEventListener(t, (e) => { e.preventDefault(); dz.classList.remove('over'); }));
  dz.addEventListener('drop', (e) => addFiles([...(e.dataTransfer?.files || [])]));
  // prevent the browser from opening files dropped outside the zone
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => e.preventDefault());
}

// ------------------------------------------------------------ options dialog
/** OCR choices: not available in the single-file offline copy; resolution only matters when OCR is on. */
function syncOcrOptions() {
  const box = $('opt-ocr');
  if (!ocrSupported()) {
    box.checked = false;
    box.disabled = true;
    $('ocr-note').textContent = 'OCR is not available in the single-file offline copy. Use the installed app or the web address to convert scanned pages.';
    $('ocr-prep').hidden = true;
    $('ocr-prep-status').textContent = '';
  }
  document.querySelectorAll('input[name="ocrDpi"], input[name="ocrEngine"]').forEach(r => { r.disabled = !box.checked; });
}

function askOptions() {
  const dlg = $('options-dialog');
  const form = $('options-form');
  const prefs = loadPrefs();
  const kinds = new Set(state.files.map(f => { const x = extOf(f.name); return x.startsWith('xls') ? 'xlsx' : x.startsWith('doc') ? 'docx' : x; }));
  for (const elx of form.querySelectorAll('[data-only]')) elx.hidden = !kinds.has(elx.dataset.only);
  for (const input of form.elements) {
    if (!input.name) continue;
    if (input.type === 'checkbox') input.checked = !!prefs[input.name];
    if (input.type === 'radio') input.checked = String(prefs[input.name]) === input.value;
  }
  syncOcrOptions();
  return new Promise((resolve) => {
    dlg.addEventListener('close', function onClose() {
      dlg.removeEventListener('close', onClose);
      if (dlg.returnValue !== 'ok') return resolve(null);
      const opts = { ...prefs };
      for (const input of form.elements) {
        if (!input.name) continue;
        if (input.type === 'checkbox') opts[input.name] = input.checked;
        if (input.type === 'radio' && input.checked) opts[input.name] = input.name === 'ocrDpi' ? +input.value : input.value;
      }
      savePrefs(opts);
      resolve(opts);
    });
    dlg.returnValue = '';
    dlg.showModal();
    $('proceed-btn').focus();
  });
}

// ------------------------------------------------------------ conversion
function setProgress(fraction, text) {
  $('progress').hidden = false;
  $('progress-bar').style.width = Math.round(Math.max(0, Math.min(1, fraction)) * 100) + '%';
  $('progress-text').textContent = text;
}

async function runToMarkdown() {
  const opts = await askOptions();
  if (!opts) return;
  const files = [...state.queues.to];
  $('convert-btn').disabled = true;
  const abort = new AbortController();
  let cancelled = false;
  const cancelBtn = $('cancel-btn');
  cancelBtn.hidden = false;
  cancelBtn.onclick = () => { abort.abort(); cancelBtn.hidden = true; setProgress(0, 'Cancelling…'); };
  const n = files.length;
  for (let i = 0; i < n; i++) {
    const f = files[i];
    const base = i / n;
    setProgress(base, `Converting ${f.name} (${i + 1} of ${n})…`);
    let result;
    try {
      const r = await convertToMarkdown(f, { ...opts, signal: abort.signal }, (p) => {
        if (p.stage === 'page' && p.ocr) setProgress(base + (0.1 + 0.7 * p.ocr.done / Math.max(1, p.ocr.total)) / n, `Recognising text on scanned pages (OCR) in ${f.name}: ${p.ocr.done} of ${p.ocr.total} done. This takes a few seconds per page.`);
        else if (p.stage === 'page' && p.note) setProgress(base + 0.1 / n, `${p.note} (${f.name})`);
        else if (p.stage === 'page') setProgress(base + (p.page / p.pages) * 0.1 / n, `Reading ${f.name}: page ${p.page} of ${p.pages}`);
        else if (p.stage === 'verifying') setProgress(base + 0.9 / n, `Verifying ${f.name}…`);
      });
      result = { file: f, ok: true, ...r, outName: mdName(f.name) };
      if (opts.autoDownload) { download(mdBlob(r.md), result.outName); await sleep(350); }
      if (opts.downloadReports) { download(mdBlob(r.reportMd), result.outName.replace(/\.md$/, '.verification.md')); await sleep(350); }
    } catch (e) {
      if (e && e.name === 'AbortError') {
        state.results.to.unshift({ file: f, ok: false, error: 'The conversion was cancelled.' });
        renderResults();
        cancelled = true;
        break;
      }
      console.error(e);
      result = { file: f, ok: false, error: e && e.message ? e.message : String(e) };
    }
    state.results.to.unshift(result);
    renderResults();
  }
  cancelBtn.hidden = true;
  if (cancelled) setProgress(0, 'Cancelled.');
  else setProgress(1, `Finished: ${n} file${n > 1 ? 's' : ''} processed.`);
  state.queues.to = state.queues.to.filter(f => !files.includes(f));
  renderFiles();
}

async function runFromMarkdown() {
  const formats = [...document.querySelectorAll('input[name="fmt"]:checked')].map(i => i.value);
  if (!formats.length) { notify('warn', 'No output format selected', 'Select at least one format (DOCX, XLSX, PDF or HTML).'); return; }
  const files = [...state.queues.from];
  $('convert-btn').disabled = true;
  for (let i = 0; i < files.length; i++) {
    const f = files[i];
    setProgress(i / files.length, `Converting ${f.name} (${i + 1} of ${files.length})…`);
    let result;
    try {
      const outputs = await convertFromMarkdown(f, formats, loadStyles());
      for (const o of outputs) { download(o.blob, o.name); await sleep(350); }
      notifyNotes(outputs);
      result = { file: f, ok: true, outputs, kind: 'md' };
    } catch (e) {
      console.error(e);
      result = { file: f, ok: false, error: e && e.message ? e.message : String(e) };
    }
    state.results.from.unshift(result);
    renderResults();
  }
  setProgress(1, 'Finished.');
  state.queues.from = state.queues.from.filter(f => !files.includes(f));
  renderFiles();
}

function notifyNotes(outputs) {
  for (const o of outputs) if (o.note) notify('warn', `${o.name}: font substituted`, o.note);
}

// ------------------------------------------------------------ Word and PDF styles
function setupStyles() {
  const dlg = $('styles-dialog'), form = $('styles-form');
  const fill = (st) => {
    for (const input of form.elements) {
      if (!input.name || !(input.name in st)) continue;
      if (input.type === 'checkbox') input.checked = !!st[input.name];
      else input.value = String(st[input.name]);
    }
    sync();
  };
  const read = () => {
    const o = {};
    for (const input of form.elements) {
      if (!input.name) continue;
      o[input.name] = input.type === 'checkbox' ? input.checked : (input.type === 'number' || input.name === 'lineSpacing' ? Number(input.value) : input.value);
    }
    return normalizeStyles(o);
  };
  const sync = () => {
    const on = $('st-enabled').checked;
    $('st-fields').setAttribute('aria-disabled', String(!on));
    for (const x of $('st-fields').querySelectorAll('input, select')) x.disabled = !on;
  };
  $('st-enabled').addEventListener('change', sync);
  $('st-reset').addEventListener('click', () => fill({ ...DEFAULT_STYLES, enabled: true }));
  $('styles-btn').addEventListener('click', () => {
    fill(loadStyles());
    dlg.returnValue = '';
    dlg.showModal();
  });
  dlg.addEventListener('close', () => {
    if (dlg.returnValue !== 'ok') return;
    saveStyles(read());
    $('styles-summary').textContent = describeStyles(loadStyles());
  });
}

// ------------------------------------------------------------ reader
const readerFormats = () => [...document.querySelectorAll('input[name="fmt"]:checked')].map(i => i.value);

async function createFromReader(name, text, formats) {
  const file = new File([text], name);
  try {
    const outputs = await convertFromMarkdown(file, formats, loadStyles());
    for (const o of outputs) { download(o.blob, o.name); await sleep(350); }
    notifyNotes(outputs);
    state.results.from.unshift({ file, ok: true, outputs, kind: 'md' });
    renderResults();
    notify('info', `${plural(outputs.length, 'document')} created`, outputs.map(o => o.name).join(', '));
  } catch (e) {
    console.error(e);
    notify('warn', 'The documents could not be created', e && e.message ? e.message : String(e));
  }
}

async function openQueueReader(i) {
  const q = state.queues.from;
  const f = q[i];
  if (!f) return;
  const text = await f.text();
  const base = f.original || f;
  const original = f.original ? await f.original.text() : text;
  const { openReader } = await import('./reader.js');
  openReader({
    name: base.name, text, original,
    nav: { index: i, total: q.length, go: (d) => { const n = i + d; if (n >= 0 && n < q.length) openQueueReader(n); } },
    formats: readerFormats,
    notify,
    create: (formats, t) => createFromReader(base.name, t, formats),
    onEdit: (t, reverted) => {
      const cur = state.queues.from.findIndex(x => (x.original || x) === base);
      if (cur < 0) return;
      if (reverted) state.queues.from[cur] = base;
      else {
        const nf = new File([t], base.name, { lastModified: base.lastModified });
        nf.original = base; nf.edited = true;
        state.queues.from[cur] = nf;
      }
      renderFiles();
    },
  });
}

async function openResultReader(r) {
  const { openReader } = await import('./reader.js');
  if (r.mdOriginal == null) r.mdOriginal = r.md;
  openReader({
    name: r.outName, text: r.md, original: r.mdOriginal,
    formats: readerFormats,
    notify,
    create: (formats, t) => createFromReader(r.outName, t, formats),
    onEdit: (t) => { r.md = t; r.edited = t !== r.mdOriginal; renderResults(); },
  });
}

// ------------------------------------------------------------ results
const VERDICT_LABEL = { complete: 'Complete', review: 'Review recommended', incomplete: 'Incomplete' };

function currentResults() {
  return state.results[state.mode];
}

function renderResults() {
  const list = currentResults();
  $('results').hidden = !list.length;
  $('result-list').replaceChildren(...list.map(resultCard));
}

async function clearResults() {
  const list = currentResults();
  if (!list.length) return;
  const n = list.length;
  if (!await askConfirm(`Remove ${plural(n, 'result')} from this list?`, 'Files you have already downloaded are not affected.', 'Clear results')) return;
  state.results[state.mode] = [];
  $('progress').hidden = true;
  renderResults();
}

// ---- "reviewed" ticks (kept in this browser only) ----
function reviewKey(r) {
  return `doc-to-md:reviewed:${r.file.name}|${r.file.size}|${r.file.lastModified}`;
}
function loadReviewed(r) {
  try { return new Set(JSON.parse(localStorage.getItem(reviewKey(r)) || '[]')); } catch { return new Set(); }
}
function saveReviewed(r, set) {
  try { localStorage.setItem(reviewKey(r), JSON.stringify([...set])); } catch { /* storage unavailable */ }
}

function reviewCounts(r) {
  const items = r.report.reviewItems || [];
  const done = loadReviewed(r);
  return {
    bad: items.filter(i => i.status === 'bad').length,
    warn: items.filter(i => i.status === 'warn').length,
    total: items.length,
    reviewed: items.filter(i => done.has(i.id)).length,
  };
}

function resultCard(r) {
  if (!r.ok) {
    return el('li', { class: 'result' },
      el('div', { class: 'result-top' }, el('span', { class: 'name' }, r.file.name), el('span', { class: 'verdict error' }, 'Failed')),
      el('p', { class: 'error-text' }, r.error));
  }
  if (r.kind === 'md') {
    return el('li', { class: 'result' },
      el('div', { class: 'result-top' }, el('span', { class: 'name' }, r.file.name), el('span', { class: 'verdict complete' }, 'Converted')),
      el('div', { class: 'result-actions' }, r.outputs.map(o => el('button', { class: 'btn small', onclick: () => download(o.blob, o.name) }, `Download ${o.name}`))));
  }
  const rep = r.report;
  const c = reviewCounts(r);
  return el('li', { class: 'result' },
    el('div', { class: 'result-top' },
      el('span', { class: 'name' }, `${r.file.name} → ${r.outName}`),
      r.edited ? el('span', { class: 'pill-n edited', title: 'The Markdown was edited after the verification report was created. The report describes the original conversion.' }, 'Markdown edited') : null,
      el('span', { class: `verdict ${rep.verdict}` }, VERDICT_LABEL[rep.verdict])),
    el('div', { class: 'stats' },
      el('span', {}, 'Text coverage: ', el('b', {}, rep.words.coverage.toFixed(2) + '%')),
      el('span', {}, 'Numbers missing: ', el('b', { class: rep.numbers.missing.length ? 'st-bad' : '' }, String(rep.numbers.missing.length))),
      el('span', {}, 'Words not found: ', el('b', { class: rep.words.missing ? 'st-bad' : '' }, String(rep.words.missing))),
      el('span', {}, 'Removed by options: ', el('b', {}, rep.words.excluded + ' words')),
      r.kind === 'pdf' ? el('span', {}, 'Tables: ', el('b', {}, String(r.log.stats.tables))) : null,
      r.kind === 'pdf' && rep.ocr && rep.ocr.pages ? el('span', {}, 'Scanned pages (OCR): ', el('b', {}, `${rep.ocr.pages} · confidence ${Math.round(rep.ocr.avgConf)}%`)) : null),
    c.total ? el('div', { class: 'review-summary' },
      el('span', { class: 'pill st-bad', hidden: !c.bad }, `${c.bad} missing / mismatched`),
      el('span', { class: 'pill st-warn', hidden: !c.warn }, `${c.warn} to check`),
      el('span', { class: 'muted' }, `${c.reviewed} of ${c.total} reviewed`))
      : el('div', { class: 'review-summary' }, el('span', { class: 'pill st-ok' }, 'Nothing requires review')),
    el('div', { class: 'result-actions' },
      el('button', { class: 'btn small primary', onclick: () => download(mdBlob(r.md), r.outName) }, 'Download .md'),
      el('button', { class: 'btn small read-btn', onclick: () => openResultReader(r) }, '👁 Read the .md'),
      el('button', { class: 'btn small', onclick: () => openViewer(r, 'report') }, c.total ? `Review checklist (${c.total})` : 'Verification report'),
      el('button', { class: 'btn small', onclick: () => openViewer(r, 'review') }, 'Side-by-side review'),
      el('button', { class: 'btn small', onclick: () => download(mdBlob(r.reportMd), r.outName.replace(/\.md$/, '.verification.md')) }, 'Download report')));
}

async function downloadZip() {
  const { default: JSZip } = await import('jszip');
  const zip = new JSZip();
  const used = new Set();
  const unique = (n) => { let x = n, k = 2; while (used.has(x)) x = n.replace(/(\.[^.]+)$/, ` (${k++})$1`); used.add(x); return x; };
  for (const r of currentResults()) {
    if (!r.ok) continue;
    if (r.kind === 'md') for (const o of r.outputs) zip.file(unique(o.name), o.blob);
    else { zip.file(unique(r.outName), r.md); zip.file(unique('verification/' + r.outName.replace(/\.md$/, '.verification.md')), r.reportMd); }
  }
  download(await zip.generateAsync({ type: 'blob' }), `doc-to-md-${new Date().toISOString().slice(0, 10)}.zip`);
}

// ------------------------------------------------------------ viewer
const STATUS_TEXT = { bad: 'Missing', warn: 'Check' };

async function openViewer(r, tab, ctx = {}) {
  const dlg = $('viewer');
  $('viewer-title').textContent = r.file.name;
  const tabs = [
    ['report', (r.report.reviewItems || []).length ? 'Review checklist & report' : 'Verification report'],
    ['review', 'Side-by-side review'],
    ['source', 'Markdown source'],
  ];
  const nav = $('viewer-tabs');
  const show = async (t, c = {}) => {
    nav.querySelectorAll('button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.tab === t)));
    const body = $('viewer-body');
    body.scrollTop = 0;
    body.replaceChildren(el('p', { class: 'muted' }, 'Loading…'));
    const { markdownToSafeHtml } = await import('./lib/html-writer.js');
    if (t === 'report') {
      body.replaceChildren(await reportPane(r, markdownToSafeHtml, (item) => show('review', { focus: item })));
    } else if (t === 'source') {
      body.replaceChildren(el('pre', { class: 'source' }, r.md));
    } else {
      body.replaceChildren(await reviewPane(r, markdownToSafeHtml, c.focus || null));
    }
  };
  nav.replaceChildren(...tabs.map(([k, label]) => el('button', { 'data-tab': k, onclick: () => show(k) }, label)));
  if (!dlg.open) dlg.showModal();
  dlg.onclose = () => renderResults();   // refresh the "reviewed" counts on the cards
  await show(tab, ctx);
}

/** Report tab: interactive checklist on top, then the colour-coded report. */
async function reportPane(r, toHtml, onShow) {
  const { reportToMarkdown } = await import('./lib/verify.js');
  const items = r.report.reviewItems || [];
  const done = loadReviewed(r);
  const wrap = el('div', { class: 'md-body report' });

  wrap.append(el('h2', {}, 'Items to review'));
  if (!items.length) {
    wrap.append(el('p', { class: 'st-ok' }, '🟢 Nothing requires review.'));
  } else {
    const progress = el('span', { class: 'muted' });
    const updateProgress = () => { progress.textContent = `${items.filter(i => done.has(i.id)).length} of ${items.length} reviewed`; };
    const onlyOpen = el('input', { type: 'checkbox', id: 'only-open' });
    const tbody = el('tbody');
    const renderRows = () => {
      tbody.replaceChildren(...items.filter(i => !onlyOpen.checked || !done.has(i.id)).map(i => {
        const box = el('input', { type: 'checkbox', 'aria-label': `Mark item ${i.n} as reviewed`, checked: done.has(i.id) });
        const tr = el('tr', { class: `st-${i.status}${done.has(i.id) ? ' reviewed' : ''}` },
          el('td', {}, String(i.n)),
          el('td', {}, el('span', { class: `pill st-${i.status}` }, `${i.status === 'bad' ? '🔴' : '🟠'} ${STATUS_TEXT[i.status]}`)),
          el('td', {}, i.location),
          el('td', {}, i.item),
          el('td', {}, i.reason),
          el('td', { class: 'nowrap' }, i.highlight ? el('button', { class: 'btn small', onclick: () => onShow(i) }, 'Show') : el('span', { class: 'muted' }, '—')),
          el('td', { class: 'center' }, box));
        box.addEventListener('change', () => {
          if (box.checked) done.add(i.id); else done.delete(i.id);
          saveReviewed(r, done);
          tr.classList.toggle('reviewed', box.checked);
          updateProgress();
          if (onlyOpen.checked) renderRows();
        });
        return tr;
      }));
    };
    onlyOpen.addEventListener('change', renderRows);
    renderRows();
    updateProgress();
    const bad = items.filter(i => i.status === 'bad').length, warn = items.length - bad;
    wrap.append(
      el('div', { class: 'checklist-head' },
        el('span', { class: 'pill st-bad', hidden: !bad }, `🔴 ${bad} missing / mismatched`),
        el('span', { class: 'pill st-warn', hidden: !warn }, `🟠 ${warn} to check`),
        progress,
        el('label', { class: 'only-open' }, onlyOpen, ' Show only items not yet reviewed')),
      el('div', { class: 'table-scroll' }, el('table', { class: 'checklist' },
        el('thead', {}, el('tr', {}, ['#', 'Status', 'Location', 'Item', 'Reason', '', 'Reviewed'].map(h => el('th', {}, h)))),
        tbody)),
      el('p', { class: 'muted small' }, 'Ticks are saved in this browser only. "Show" opens the side-by-side review at the item, with the area outlined on the original page.'));
  }

  const rest = el('div');
  rest.innerHTML = toHtml(reportToMarkdown(r.report, r.file.name, { checklist: false }));
  colourise(rest);
  wrap.append(rest);
  return wrap;
}

/** Give report rows and lines the colour of their status marker. */
function colourise(root) {
  const cls = (t) => {
    const marks = ['🔴', '🟠', '🟢'].filter(m => t.includes(m));
    if (marks.length !== 1) return null;   // e.g. the colour key line
    return { '🔴': 'st-bad', '🟠': 'st-warn', '🟢': 'st-ok' }[marks[0]];
  };
  for (const e of root.querySelectorAll('td, li, p')) {
    if (e.closest('li') && e.tagName !== 'LI') continue;
    const c = cls(e.textContent);
    if (!c) continue;
    if (e.tagName === 'TD') e.parentElement.classList.add(c); else e.classList.add(c);
  }
}

/** Top-level tables of a rendered fragment, in document order. */
function topTables(root) {
  return [...root.querySelectorAll('table')].filter(t => !t.parentElement.closest('table'));
}

async function reviewPane(r, toHtml, focus) {
  const items = r.report.reviewItems || [];
  const right = el('div', { class: 'md-body' });
  const legend = el('div', { class: 'legend' },
    el('span', {}, el('i', { class: 'sw warn' }), 'Check (e.g. table rebuilt without border lines)'),
    el('span', {}, el('i', { class: 'sw bad' }), 'Missing or mismatched'),
    el('span', {}, el('i', { class: 'sw focus' }), 'Selected item'));

  if (r.kind !== 'pdf') {
    right.innerHTML = toHtml(r.md);
    const tables = topTables(right);
    for (const i of items) {
      if (i.highlight?.kind !== 'table') continue;
      const t = tables[i.highlight.docIndex - 1];
      if (t) t.classList.add(i.status === 'bad' ? 'hl-bad' : 'hl-warn');
    }
    const note = el('div', {}, legend, el('p', { class: 'muted' }, r.kind === 'docx'
      ? 'Word documents have no fixed pages, so the original cannot be displayed here. Compare the rendered output on the right with the document open in Word. Outlined tables are those that differ from the source in the cell-by-cell check.'
      : 'Excel cells are compared value by value in the verification report. The rendered output is shown on the right.'),
      itemList(items.filter(i => i.highlight?.kind === 'table'), (i) => focusOutput(i)));
    const focusOutput = (i) => {
      const t = topTables(right)[i.highlight.docIndex - 1];
      right.querySelectorAll('.hl-focus').forEach(x => x.classList.remove('hl-focus'));
      if (t) { t.classList.add('hl-focus'); t.scrollIntoView({ block: 'center' }); }
    };
    if (focus) setTimeout(() => focusOutput(focus), 50);
    return el('div', { class: 'split' }, note, right);
  }

  // ---- PDF: original page with outlines on the left, converted output on the right ----
  const { renderPdfPage } = await import('./lib/pdf-reader.js');
  const { tokens } = await import('./lib/verify.js');
  const canvas = el('canvas', { class: 'page' });
  const input = el('input', { type: 'number', min: '1', value: '1', 'aria-label': 'Page number' });
  const total = el('span', { class: 'muted' });
  const pageItems = items.filter(i => i.highlight && i.highlight.page);
  const itemPages = [...new Set(pageItems.flatMap(i => i.highlight.boxes ? i.highlight.boxes.map(b => b.page) : [i.highlight.page]))].sort((a, b) => a - b);
  const left = el('div', {},
    el('div', { class: 'page-nav' },
      el('button', { class: 'btn small', title: 'Previous page', onclick: () => go(+input.value - 1) }, '◀'), 'Page ', input, total,
      el('button', { class: 'btn small', title: 'Next page', onclick: () => go(+input.value + 1) }, '▶'),
      itemPages.length ? el('button', { class: 'btn small', onclick: () => go(itemPages.filter(p => p < +input.value).pop() || itemPages[itemPages.length - 1]) }, '◀ Flagged page') : null,
      itemPages.length ? el('button', { class: 'btn small', onclick: () => go(itemPages.find(p => p > +input.value) || itemPages[0]) }, 'Flagged page ▶') : null),
    legend, canvas);
  const sections = splitByPage(r.md);
  const pageData = new Map((r.pages || []).map(p => [p.num, p]));
  let pages = (r.pages || []).length || 1;
  let current = focus;

  const draw = (p) => (ctx, scale, dpr) => {
    const rect = (x0, y0, x1, y1, kind, focused) => {
      const pad = 3;
      ctx.save();
      ctx.lineWidth = (focused ? 4 : 2) * dpr;
      const col = kind === 'bad' ? [200, 30, 40] : [230, 140, 0];
      ctx.fillStyle = `rgba(${col.join(',')},${focused ? 0.16 : 0.1})`;
      ctx.strokeStyle = focused ? 'rgb(30,100,220)' : `rgb(${col.join(',')})`;
      ctx.fillRect((x0 - pad) * scale, (y0 - pad) * scale, (x1 - x0 + 2 * pad) * scale, (y1 - y0 + 2 * pad) * scale);
      ctx.strokeRect((x0 - pad) * scale, (y0 - pad) * scale, (x1 - x0 + 2 * pad) * scale, (y1 - y0 + 2 * pad) * scale);
      ctx.restore();
    };
    let focusTop = null;
    for (const i of pageItems) {
      const h = i.highlight;
      const focused = current && current.id === i.id;
      if (h.kind === 'table') {
        for (const b of h.boxes || []) if (b.page === p) {
          rect(b.x0, b.top, b.x1, b.bottom, i.status, focused);
          if (focused && focusTop == null) focusTop = b.top;
        }
      } else if (h.kind === 'boxes' && h.page === p) {
        for (const b of h.boxes || []) {
          rect(b.x0, b.y0, b.x1, b.y1, i.status, focused);
          if (focused && focusTop == null) focusTop = b.y0;
        }
      } else if (h.kind === 'text' && h.page === p) {
        // outline only the text lines that best match the missing passage
        const want = new Set(h.words);
        const scored = (pageData.get(p)?.items || []).map(it => ({ it, score: new Set(tokens(it.s).filter(t => want.has(t))).size }));
        const best = Math.max(0, ...scored.map(x => x.score));
        for (const { it, score } of scored) {
          if (!best || score < best) continue;
          rect(it.x, it.y - it.h, it.x + it.w, it.y + it.h * 0.25, 'bad', focused);
          if (focused && focusTop == null) focusTop = it.y - it.h;
        }
      }
    }
    if (focusTop != null) setTimeout(() => { left.scrollTop = Math.max(0, canvas.offsetTop + focusTop * scale / dpr - 80); }, 0);
  };

  // page renders run one after another: two renders must never share the canvas
  let queue = Promise.resolve();
  const go = (p) => { queue = queue.then(() => draw1(p)).catch(() => {}); return queue; };
  async function draw1(p) {
    p = Math.max(1, Math.min(pages, p || 1));
    input.value = p;
    pages = await renderPdfPage(r.buf, p, canvas, Math.min(900, left.clientWidth - 24 || 700), draw(p));
    total.textContent = ` of ${pages}`;
    input.max = String(pages);
    const hasSections = sections.size > 0;
    right.innerHTML = toHtml(hasSections ? (sections.get(p) || '*(No converted content was marked for this page. The table or paragraph may continue from the previous page.)*') : r.md);
    // outline the matching tables in the output
    const tables = topTables(right);
    for (const i of pageItems) {
      const h = i.highlight;
      if (h.kind !== 'table') continue;
      const t = hasSections ? (h.page === p ? tables[h.indexOnPage - 1] : null) : tables[h.docIndex - 1];
      if (!t) continue;
      t.classList.add(i.status === 'bad' ? 'hl-bad' : 'hl-warn');
      if (current && current.id === i.id) { t.classList.add('hl-focus'); setTimeout(() => t.scrollIntoView({ block: 'start' }), 0); }
    }
    // missing text on this page cannot be shown in the output: list it instead
    const missing = pageItems.filter(i => i.highlight.kind === 'text' && i.highlight.page === p);
    if (missing.length) right.prepend(el('div', { class: 'missing-note' }, el('b', {}, '🔴 Not found in the converted output (outlined in red on the page):'),
      el('ul', {}, missing.map(i => el('li', {}, i.item)))));
  }
  input.addEventListener('change', () => go(+input.value));
  const start = focus ? (focus.highlight.boxes ? focus.highlight.boxes[0].page : focus.highlight.page) : 1;
  setTimeout(() => go(start), 0);
  return el('div', { class: 'split' }, left, right);
}

function itemList(items, onPick) {
  if (!items.length) return null;
  return el('ul', { class: 'item-list' }, items.map(i => el('li', { class: `st-${i.status}` },
    el('button', { class: 'btn small', onclick: () => onPick(i) }, 'Show'), ` ${i.n}. ${i.item}: ${i.reason}`)));
}

function splitByPage(md) {
  const map = new Map();
  const re = /<!-- Page (\d+) -->/g;
  let m, last = null, lastIdx = 0;
  while ((m = re.exec(md))) {
    if (last != null) map.set(last, md.slice(lastIdx, m.index));
    last = +m[1];
    lastIdx = m.index + m[0].length;
  }
  if (last != null) map.set(last, md.slice(lastIdx));
  return map;
}

// ------------------------------------------------------------ PWA: install, offline, updates
function setupPwa() {
  let deferred = null;
  window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); deferred = e; $('install-btn').hidden = false; });
  $('install-btn').addEventListener('click', async () => { if (!deferred) return; deferred.prompt(); await deferred.userChoice; deferred = null; $('install-btn').hidden = true; });
  window.addEventListener('appinstalled', () => { $('install-btn').hidden = true; });

  const status = $('offline-status');
  if (location.protocol === 'file:') {
    status.hidden = false; status.textContent = 'Offline copy';
    $('offline-link-wrap').hidden = true;
    return;
  }
  if (!('serviceWorker' in navigator)) return;
  // an update can only exist if this page was already controlled by an installed version
  const hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js').then((reg) => {
    const ready = () => { status.hidden = false; status.textContent = '✓ Works offline'; };
    if (reg.active) ready();
    navigator.serviceWorker.ready.then(ready);
    const showUpdate = (w) => {
      if (!hadController) { w.postMessage('skipWaiting'); return; }
      $('update-banner').hidden = false;
      $('update-btn').onclick = () => w.postMessage('skipWaiting');
    };
    if (reg.waiting && navigator.serviceWorker.controller) showUpdate(reg.waiting);
    reg.addEventListener('updatefound', () => {
      const w = reg.installing;
      w && w.addEventListener('statechange', () => { if (w.state === 'installed' && navigator.serviceWorker.controller) showUpdate(w); });
    });
    setInterval(() => reg.update().catch(() => {}), 60 * 60 * 1000);
  }).catch(() => {});
  // reload only when an updated version takes over (not on the very first install)
  let reloading = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (hadController && !reloading) { reloading = true; location.reload(); } });
}

// ------------------------------------------------------------ init
function init() {
  $('version').textContent = 'Version ' + VERSION;
  $('tab-to').addEventListener('click', () => setMode('to'));
  $('tab-from').addEventListener('click', () => setMode('from'));
  $('convert-btn').addEventListener('click', () => (state.mode === 'to' ? runToMarkdown() : runFromMarkdown()));
  $('clear-btn').addEventListener('click', () => { state.files = []; renderFiles(); });
  $('zip-btn').addEventListener('click', downloadZip);
  $('clear-results-btn').addEventListener('click', clearResults);
  $('opt-ocr').addEventListener('change', syncOcrOptions);
  $('ocr-prep').addEventListener('click', async () => {
    const st = $('ocr-prep-status'), btn = $('ocr-prep');
    btn.disabled = true;
    st.textContent = 'Downloading…';
    try {
      const ocria = document.querySelector('input[name="ocrEngine"][value="ocria"]').checked;
      const m = ocria ? await import('./lib/ocria.js') : await import('./lib/ocr.js');
      await m.warmUpOcr((t) => { st.textContent = t; });
      st.textContent = '✓ Ready. OCR now also works offline.';
    } catch (e) {
      st.textContent = 'Could not prepare OCR: ' + (e && e.message ? e.message : e);
    } finally { btn.disabled = false; }
  });
  $('viewer-close').addEventListener('click', () => $('viewer').close());
  setupDropzone();
  setupStyles();
  setMode('to');
  setupPwa();
  // "Open with" from the operating system once the app is installed
  if ('launchQueue' in window) {
    window.launchQueue.setConsumer(async (params) => {
      if (!params.files || !params.files.length) return;
      const files = await Promise.all(params.files.map(h => h.getFile()));
      setMode(files.every(f => FROM_MD_EXT.includes(extOf(f.name))) ? 'from' : 'to');
      addFiles(files);
    });
  }
  // test hook (used by the automated browser tests)
  window.__docToMd = { convertToMarkdown, convertFromMarkdown, state, analyze: async (t) => (await import('./lib/md-checks.js')).analyzeMarkdown(t) };
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
