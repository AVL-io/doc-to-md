// Document styles for Markdown -> Word and PDF: font, sizes, paragraph and line spacing,
// headings, tables and page set-up. One set of settings is applied to both formats.
// When custom styles are off, both writers keep their original built-in look.

export const FONTS = {
  // Word uses the font itself (installed with Windows / Office). The PDF embeds a free font
  // with identical character widths (metric-compatible), so text breaks into lines alike.
  arial: { word: 'Arial', pdf: 'Arimo', css: 'Arial, Arimo, "Liberation Sans", sans-serif', label: 'Arial' },
  calibri: { word: 'Calibri', pdf: 'Carlito', css: 'Calibri, Carlito, sans-serif', label: 'Calibri' },
  times: { word: 'Times New Roman', pdf: 'Tinos', css: '"Times New Roman", Tinos, "Liberation Serif", serif', label: 'Times New Roman' },
};

export const DEFAULT_STYLES = {
  enabled: false,
  font: 'arial',
  size: 10,            // body text, pt
  spaceBefore: 6,      // pt
  spaceAfter: 6,       // pt
  lineSpacing: 1.15,   // multiple of single spacing
  align: 'left',       // 'left' | 'justify'
  h1: 16, h2: 14, h3: 12, h4: 11, h5: 10, h6: 10, // heading sizes, pt
  headingBefore: 12,   // pt
  headingAfter: 6,     // pt
  headingColor: '#000000',
  tableSize: 9,        // table text, pt
  tableSpacing: 0,     // space before and after paragraphs inside table cells, pt
  pageSize: 'A4',      // 'A4' | 'LETTER'
  margin: 25,          // page margins, mm
};

const KEY = 'doc-to-md.styles';
const num = (v, lo, hi, d) => { const n = Number(v); return Number.isFinite(n) ? Math.min(hi, Math.max(lo, n)) : d; };

/** Fill gaps and clamp every value to a sensible range. */
export function normalizeStyles(s = {}) {
  const d = DEFAULT_STYLES;
  const o = { ...d, ...s };
  return {
    enabled: !!o.enabled,
    font: FONTS[o.font] ? o.font : d.font,
    size: num(o.size, 6, 32, d.size),
    spaceBefore: num(o.spaceBefore, 0, 72, d.spaceBefore),
    spaceAfter: num(o.spaceAfter, 0, 72, d.spaceAfter),
    lineSpacing: num(o.lineSpacing, 0.8, 3, d.lineSpacing),
    align: o.align === 'justify' ? 'justify' : 'left',
    h1: num(o.h1, 6, 48, d.h1), h2: num(o.h2, 6, 48, d.h2), h3: num(o.h3, 6, 48, d.h3),
    h4: num(o.h4, 6, 48, d.h4), h5: num(o.h5, 6, 48, d.h5), h6: num(o.h6, 6, 48, d.h6),
    headingBefore: num(o.headingBefore, 0, 72, d.headingBefore),
    headingAfter: num(o.headingAfter, 0, 72, d.headingAfter),
    headingColor: /^#[0-9a-f]{6}$/i.test(o.headingColor) ? o.headingColor.toLowerCase() : d.headingColor,
    tableSize: num(o.tableSize, 6, 24, d.tableSize),
    tableSpacing: num(o.tableSpacing, 0, 24, d.tableSpacing),
    pageSize: o.pageSize === 'LETTER' ? 'LETTER' : 'A4',
    margin: num(o.margin, 5, 60, d.margin),
  };
}

export function loadStyles() {
  try { return normalizeStyles(JSON.parse(localStorage.getItem(KEY) || '{}')); } catch { return normalizeStyles(); }
}
export function saveStyles(s) {
  try { localStorage.setItem(KEY, JSON.stringify(normalizeStyles(s))); } catch { /* storage unavailable */ }
}

export const headingSize = (s, level) => s['h' + Math.min(6, Math.max(1, level))];

/** One-line summary for the interface and the reader. */
export function describeStyles(s) {
  s = normalizeStyles(s);
  if (!s.enabled) return 'Built-in styles (Word: Calibri 11 pt; PDF: Roboto 10.5 pt).';
  const fmt = (n) => String(+n.toFixed(2));
  return `${FONTS[s.font].label} ${fmt(s.size)} pt, ${fmt(s.spaceBefore)} pt before and ${fmt(s.spaceAfter)} pt after, line spacing ${fmt(s.lineSpacing)}, ` +
    `${s.align === 'justify' ? 'justified' : 'left-aligned'}; headings ${[1, 2, 3].map(l => fmt(headingSize(s, l))).join('/')} pt; tables ${fmt(s.tableSize)} pt; ${s.pageSize === 'A4' ? 'A4' : 'Letter'}, ${fmt(s.margin)} mm margins.`;
}

// ---------------------------------------------------------------- PDF fonts
// The font files are served by the app (folder "fonts/") and loaded only when a PDF uses them.
/* global __PDF_FONT_FILES__ */
const loaded = new Map();
export async function loadPdfFont(key) {
  const f = FONTS[key];
  if (!f) throw new Error('Unknown font.');
  if (loaded.has(key)) return loaded.get(key);
  const p = (async () => {
    const files = __PDF_FONT_FILES__[f.pdf];
    const vfs = {};
    for (const name of Object.values(files)) {
      const res = await fetch(new URL('fonts/' + name, document.baseURI));
      if (!res.ok) throw new Error(`The font file ${name} could not be loaded (HTTP ${res.status}).`);
      const buf = new Uint8Array(await res.arrayBuffer());
      let bin = '';
      for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
      vfs[name] = btoa(bin);
    }
    return { name: f.pdf, vfs, def: { normal: files.normal, bold: files.bold, italics: files.italics, bolditalics: files.bolditalics } };
  })();
  loaded.set(key, p);
  p.catch(() => loaded.delete(key));
  return p;
}
