// Web Worker for the optional OCRia-nano 1.5 OCR engine (LiteParse, WebAssembly).
// The engine and the model files are served by the app itself (folder "ocr/"), so no
// document and no request ever leaves the computer. One worker reads one page at a time.
import init, { LiteParse, OcriaNano } from '@llamaindex/liteparse-wasm';

let parserFor = null; // (dpi) => LiteParse

async function load({ wasmUrl, modelUrl, files }) {
  await init({ module_or_path: wasmUrl });
  const get = async (name) => {
    const res = await fetch(modelUrl + name);
    if (!res.ok) throw new Error(`The OCR model file ${name} could not be loaded (HTTP ${res.status}).`);
    return new Uint8Array(await res.arrayBuffer());
  };
  const b = Object.fromEntries(await Promise.all(files.map(async (f) => [f, await get(f)])));
  const ocria = OcriaNano.load({
    det: b['det.onnx'], detMeta: b['det.meta.json'], router: b['router.onnx'],
    recLatin: { onnx: b['rec_latin.onnx'], charset: b['rec_latin.charset.json'], meta: b['rec_latin.meta.json'] },
  });
  const cache = new Map();
  parserFor = (dpi) => {
    if (!cache.has(dpi)) {
      cache.set(dpi, LiteParse.withOcriaNano({
        ocrEnabled: true, outputFormat: 'json', dpi, emitWordBoxes: true, quiet: true,
        keepHeadersFooters: true, preserveVerySmallText: true, imageMode: 'off', extractLinks: false,
      }, ocria));
    }
    return cache.get(dpi);
  };
}

self.onmessage = async (e) => {
  const { id, type } = e.data;
  try {
    if (type === 'load') { await load(e.data); self.postMessage({ id, ok: true }); return; }
    if (type === 'recognise') {
      const res = await parserFor(e.data.dpi).parse(new Uint8Array(e.data.png));
      const page = res.pages[0] || { textItems: [] };
      const items = page.textItems.map(t => ({
        text: t.text, x: t.x, y: t.y, w: t.width, h: t.height, conf: t.confidence,
        words: (t.words || []).map(w => ({ text: w.text, x: w.x, y: w.y, w: w.width, h: w.height })),
      }));
      self.postMessage({ id, ok: true, items, width: page.width, height: page.height });
    }
  } catch (err) {
    self.postMessage({ id, ok: false, error: err && err.message ? err.message : String(err) });
  }
};
