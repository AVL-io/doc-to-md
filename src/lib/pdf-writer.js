// Document model -> PDF, using pdfmake (runs entirely in the browser).
import pdfMake from 'pdfmake/build/pdfmake';
import pdfFonts from 'pdfmake/build/vfs_fonts';
import { tableGrid, normalizeTable } from './ast.js';
import { normalizeStyles, headingSize, loadPdfFont, FONTS } from './doc-styles.js';

const vfs = (pdfFonts && (pdfFonts.pdfMake?.vfs || pdfFonts.vfs)) || pdfFonts;
pdfMake.vfs = vfs;
const ROBOTO = { normal: 'Roboto-Regular.ttf', bold: 'Roboto-Medium.ttf', italics: 'Roboto-Italic.ttf', bolditalics: 'Roboto-MediumItalic.ttf' };

const SIZES = [20, 16, 14, 12.5, 11.5, 11];

const PT_PER_MM = 72 / 25.4;

export async function writePdf(doc, { title = 'Document', styles } = {}) {
  const st = normalizeStyles(styles);
  const custom = st.enabled;
  let note = '', fontVfs, fontDefs;
  if (custom) {
    try {
      const f = await loadPdfFont(st.font);
      fontVfs = { ...vfs, ...f.vfs };
      fontDefs = { Roboto: ROBOTO, [f.name]: f.def };
    } catch (e) {
      note = `The ${FONTS[st.font].label}-compatible font could not be loaded, so the PDF uses Roboto instead (${e && e.message ? e.message : e}).`;
    }
  }
  const fontName = custom && !note ? FONTS[st.font].pdf : 'Roboto';
  // paragraph margins: [left, top, right, bottom] in points
  const paraMargin = (left = 0) => (custom ? [left, st.spaceBefore, 0, st.spaceAfter] : [left, 0, 0, 6]);
  const blockMargin = () => (custom ? [0, st.spaceBefore, 0, st.spaceAfter] : [0, 0, 0, 6]);
  const align = custom && st.align === 'justify' ? 'justify' : undefined;
  const inl = (inlines, extra = {}) => (inlines || []).map(r => {
    if (r.type === 'break') return { text: '\n' };
    if (r.type === 'footref') return { text: `[${r.id}]`, sup: true };
    if (r.type !== 'text') return { text: '' };
    const o = { text: r.text };
    if (r.bold || extra.bold) o.bold = true;
    if (r.italic || extra.italic) o.italics = true;
    if (r.strike) o.decoration = 'lineThrough';
    if (r.sup) o.sup = true;
    if (r.sub) o.sub = true;
    if (r.code) o.background = '#f2f2f2';
    if (r.href && /^(https?:|mailto:)/i.test(r.href)) { o.link = r.href; o.color = '#1a5fb4'; }
    return o;
  });

  const conv = (blocks) => {
    const out = [];
    for (const b of blocks) {
      switch (b.type) {
        case 'heading':
          if (custom) out.push({ text: inl(b.inlines), fontSize: headingSize(st, b.level), bold: true, color: st.headingColor, margin: [0, st.headingBefore, 0, st.headingAfter], headlineLevel: b.level });
          else out.push({ text: inl(b.inlines), fontSize: SIZES[Math.min(5, b.level - 1)], bold: true, margin: [0, b.level <= 2 ? 12 : 8, 0, 4], headlineLevel: b.level });
          break;
        case 'paragraph':
          out.push({ text: inl(b.inlines, b.style === 'caption' ? { italic: true } : {}), margin: paraMargin(b.style === 'quote' ? 18 : 0), alignment: align });
          break;
        case 'list': out.push(list(b)); break;
        case 'table': out.push(table(b)); break;
        case 'code': out.push({ text: b.text, background: '#f2f2f2', fontSize: 9, margin: blockMargin(), preserveLeadingSpaces: true }); break;
        case 'hr': out.push({ canvas: [{ type: 'line', x1: 0, y1: 0, x2: 515, y2: 0, lineWidth: 0.5, lineColor: '#999999' }], margin: [0, 6, 0, 6] }); break;
        case 'image': out.push({ text: `(Image${b.alt ? ': ' + b.alt : ''})`, italics: true, color: '#666666', margin: blockMargin() }); break;
        default: break;
      }
    }
    return out;
  };

  const list = (b) => {
    const items = b.items.map(it => {
      const parts = conv(it.blocks);
      if (b.ordered && it.label && !/^\d+[.)]?$/.test(it.label) && parts[0] && parts[0].text) parts[0] = { ...parts[0], text: [{ text: it.label + ' ' }, ...[].concat(parts[0].text)] };
      parts.forEach(p => { if (p.margin) p.margin = custom ? [p.margin[0], st.spaceBefore, 0, st.spaceAfter] : [p.margin[0], 0, 0, 2]; });
      return parts.length === 1 ? parts[0] : { stack: parts };
    });
    const m = custom ? [0, 0, 0, 0] : [0, 0, 0, 6];
    return b.ordered ? { ol: items, start: b.start || 1, margin: m } : { ul: items, margin: m };
  };

  const table = (t) => {
    const norm = normalizeTable(t);
    const { grid, nRows, nCols } = tableGrid(norm);
    const body = [];
    for (let r = 0; r < nRows; r++) {
      const row = [];
      for (let c = 0; c < nCols; c++) {
        const ref = grid[r][c];
        if (ref.r !== r || ref.c !== c) { row.push({}); continue; }
        const content = conv(ref.cell.blocks || []);
        content.forEach(p => { if (p.margin) p.margin = custom ? [0, st.tableSpacing, 0, st.tableSpacing] : [0, 0, 0, 2]; if (custom) p.alignment = undefined; });
        const cell = content.length === 1 ? { ...content[0] } : { stack: content.length ? content : [{ text: '' }] };
        if ((ref.cell.rowspan || 1) > 1) cell.rowSpan = ref.cell.rowspan;
        if ((ref.cell.colspan || 1) > 1) cell.colSpan = ref.cell.colspan;
        if (ref.cell.header) { cell.fillColor = '#e7ecf2'; cell.bold = true; }
        row.push(cell);
      }
      body.push(row);
    }
    let headerRows = 0;
    while (headerRows < norm.rows.length && norm.rows[headerRows].length && norm.rows[headerRows].every(c => c.header)) headerRows++;
    if (!body.length) return { text: '' };
    return { table: { headerRows, widths: Array(nCols).fill('*'), body, dontBreakRows: false }, layout: { hLineColor: () => '#999999', vLineColor: () => '#999999', hLineWidth: () => 0.5, vLineWidth: () => 0.5 }, fontSize: custom ? st.tableSize : 9, margin: custom ? [0, st.spaceBefore, 0, st.spaceAfter] : [0, 2, 0, 10] };
  };

  const content = conv(doc.blocks.filter(b => b.type !== 'pagebreak'));
  if (doc.footnotes && doc.footnotes.length) {
    content.push({ canvas: [{ type: 'line', x1: 0, y1: 0, x2: 150, y2: 0, lineWidth: 0.5 }], margin: [0, 12, 0, 4] });
    for (const fn of doc.footnotes) content.push({ text: [{ text: `[${fn.id}] `, bold: true }, ...fn.blocks.flatMap(b => inl(b.inlines))], fontSize: 8.5, margin: [0, 0, 0, 2] });
  }
  const dd = {
    info: { title, creator: 'doc-to-md' },
    pageSize: custom ? st.pageSize : 'A4',
    pageMargins: custom ? Array(4).fill(Math.round(st.margin * PT_PER_MM * 10) / 10) : [40, 48, 40, 48],
    defaultStyle: custom ? { font: fontName, fontSize: st.size, lineHeight: st.lineSpacing } : { fontSize: 10.5, lineHeight: 1.2 },
    content,
    footer: (page, pages) => ({ text: `${page} / ${pages}`, alignment: 'center', fontSize: 8, color: '#888888', margin: [0, 16, 0, 0] }),
  };
  const blob = await new Promise((resolve, reject) => {
    try { pdfMake.createPdf(dd, undefined, fontDefs, fontVfs).getBlob(resolve); } catch (e) { reject(e); }
  });
  if (note) blob.note = note;
  return blob;
}
