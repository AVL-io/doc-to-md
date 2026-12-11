// Optional local OCR with OCRia-nano 1.5 (LlamaIndex), run by LiteParse compiled to
// WebAssembly. The engine and the Latin-script model files are part of the app (served
// from the same address, folder "ocr/"), so no document and no request ever leaves the
// computer. Same interface as ocr.js (Tesseract), so the PDF reader can use either.
/* global __OCRIA_WORKER__, __OCRIA_WASM__, __OCRIA_MODELS__, __OCRIA_FILES__ */

const IDLE_MS = 45000;
const url = (p) => new URL(p, document.baseURI).href;

let engine = null, starting = null, idleTimer = 0, users = 0;

export { ocrSupported as ocrAvailable } from './scan.js';
export const ENGINE_LABEL = 'OCRia-nano 1.5 (LiteParse, Latin script)';

function workerCount() {
  const c = navigator.hardwareConcurrency || 2;
  return Math.max(1, Math.min(2, Math.floor(c / 2)));
}

/** A Web Worker that answers one request at a time. */
function spawn() {
  const w = new Worker(url(__OCRIA_WORKER__), { type: 'module' });
  let seq = 0;
  const pending = new Map();
  const failAll = (msg) => { for (const p of pending.values()) p.reject(new Error(msg)); pending.clear(); };
  w.onmessage = (e) => {
    const p = pending.get(e.data.id);
    if (!p) return;
    pending.delete(e.data.id);
    if (e.data.ok) p.resolve(e.data); else p.reject(new Error(e.data.error));
  };
  w.onerror = (e) => { e.preventDefault(); failAll('The OCR engine stopped unexpectedly' + (e.message ? ': ' + e.message : '.')); };
  return {
    call(msg, transfer) {
      const id = ++seq;
      return new Promise((resolve, reject) => { pending.set(id, { resolve, reject }); w.postMessage({ ...msg, id }, transfer || []); });
    },
    terminate() { failAll('The OCR engine was stopped.'); w.terminate(); },
  };
}

async function start(dpi, onStatus) {
  if (onStatus) onStatus('Preparing the OCR engine (OCRia-nano)…');
  const workers = Array.from({ length: workerCount() }, spawn);
  try {
    await Promise.all(workers.map(w => w.call({ type: 'load', wasmUrl: url(__OCRIA_WASM__), modelUrl: url(__OCRIA_MODELS__), files: __OCRIA_FILES__ })));
  } catch (e) {
    workers.forEach(w => w.terminate());
    throw e;
  }
  const idle = [...workers];
  const waiters = [];
  const stoppedError = () => { const e = new Error('The OCR engine was stopped.'); e.name = 'AbortError'; return e; };
  return {
    dpi, workers, stopped: false,
    async setDpi(d) { this.dpi = d; },
    /** Run fn(worker) on the next free worker (at most one job per worker at a time). */
    async run(fn) {
      if (this.stopped) throw stoppedError();
      const w = idle.pop() || await new Promise((resolve, reject) => waiters.push({ resolve, reject }));
      if (this.stopped) throw stoppedError();
      try { return await fn(w); }
      finally { const next = waiters.shift(); if (next) next.resolve(w); else idle.push(w); }
    },
    async stop() {
      this.stopped = true;
      for (const x of waiters.splice(0)) x.reject(stoppedError());
      workers.forEach(w => w.terminate());
    },
  };
}

/** Get the shared engine (started on first use, stopped after a period of inactivity). */
export async function acquireOcr({ dpi = 200, onStatus } = {}) {
  clearTimeout(idleTimer);
  users++;
  try {
    if (engine && engine.stopped) engine = null;
    if (!engine) {
      if (!starting) starting = start(dpi, onStatus).finally(() => { starting = null; });
      engine = await starting;
    }
    await engine.setDpi(dpi);
    return engine;
  } catch (e) {
    users--;
    throw new Error('The OCR engine could not be started: ' + (e && e.message ? e.message : e));
  }
}

export function releaseOcr() {
  users = Math.max(0, users - 1);
  if (users === 0) {
    clearTimeout(idleTimer);
    idleTimer = setTimeout(async () => { const e = engine; engine = null; if (e) await e.stop(); }, IDLE_MS);
  }
}

/** Stop the engine at once (used when a conversion is cancelled). */
export async function abortOcr() {
  clearTimeout(idleTimer);
  const e = engine;
  engine = null; users = 0;
  if (e) await e.stop();
}

/** Download and cache the OCR files now (so that OCR also works offline later). */
export async function warmUpOcr(onStatus) {
  const e = await acquireOcr({ dpi: 200, onStatus });
  releaseOcr();
  return !!e;
}

const toPng = (canvas) => new Promise((resolve, reject) => canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('The page image could not be prepared for OCR.'))), 'image/png'));

/**
 * Recognise one page image. Returns lines of words with boxes in pixels, in the same
 * shape as the Tesseract module (confidence 0–100; OCRia-nano rates whole lines, so
 * each word carries the confidence of its line).
 */
export async function recogniseCanvas(worker, canvas) {
  const png = await (await toPng(canvas)).arrayBuffer();
  // An image without resolution metadata is read at 150 dpi; rendering it at 150 dpi
  // keeps every pixel of the page image.
  const r = await worker.call({ type: 'recognise', png, dpi: 150 }, [png]);
  const k = r.width ? canvas.width / r.width : 150 / 72; // page units -> pixels
  const lines = [];
  let text = '', sum = 0, n = 0;
  for (const it of r.items) {
    if (!it.text || !it.text.trim()) continue;
    const conf = Math.round((it.conf == null ? 1 : it.conf) * 1000) / 10;
    const boxes = it.words && it.words.length ? it.words : [{ text: it.text, x: it.x, y: it.y, w: it.w, h: it.h }];
    const words = boxes.filter(w => w.text && w.text.trim()).map(w => ({
      text: w.text.trim(), conf, x0: w.x * k, y0: w.y * k, x1: (w.x + w.w) * k, y1: (w.y + w.h) * k,
    }));
    if (!words.length) continue;
    const bbox = { x0: it.x * k, y0: it.y * k, x1: (it.x + it.w) * k, y1: (it.y + it.h) * k };
    lines.push({ words, bbox, baseline: null, conf, row: null });
    text += it.text + '\n';
    sum += conf * words.length; n += words.length;
  }
  return { lines, text, confidence: n ? sum / n : 0, estimateRowHeights: true };
}
