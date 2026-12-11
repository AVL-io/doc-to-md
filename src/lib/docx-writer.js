// Document model -> Word (.docx), using the "docx" library.
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType,
  ExternalHyperlink, AlignmentType, LevelFormat, BorderStyle, ShadingType, FootnoteReferenceRun,
} from 'docx';
import { normalizeTable, inlinesText } from './ast.js';
import { normalizeStyles, headingSize, FONTS } from './doc-styles.js';

const TWIP = 20;                 // twentieths of a point
const TWIP_PER_MM = 1440 / 25.4;
const PAGE = { A4: { width: 11906, height: 16838 }, LETTER: { width: 12240, height: 15840 } };

const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];

export async function writeDocx(doc, { title = 'Document', styles } = {}) {
  const st = normalizeStyles(styles);
  const custom = st.enabled;
  const tableRun = custom ? { size: Math.round(st.tableSize * 2) } : {};
  const tablePara = custom ? { spacing: { before: Math.round(st.tableSpacing * TWIP), after: Math.round(st.tableSpacing * TWIP) }, alignment: AlignmentType.LEFT } : {};
  let listInstance = 0;
  const footnoteIds = new Map();
  const footnotes = {};
  (doc.footnotes || []).forEach((fn, i) => {
    footnoteIds.set(String(fn.id), i + 1);
    footnotes[i + 1] = { children: fn.blocks.filter(b => b.inlines).map(b => new Paragraph({ children: runs(b.inlines) })) };
  });

  function runs(inlines, extra = {}) {
    const out = [];
    for (const r of inlines || []) {
      if (r.type === 'break') { out.push(new TextRun({ text: '', break: 1 })); continue; }
      if (r.type === 'footref') {
        const id = footnoteIds.get(String(r.id));
        out.push(id ? new FootnoteReferenceRun(id) : new TextRun({ text: `[${r.id}]`, superScript: true }));
        continue;
      }
      if (r.type !== 'text') continue;
      const opts = {
        text: r.text, bold: r.bold || extra.bold, italics: r.italic || extra.italic, strike: r.strike,
        superScript: r.sup, subScript: r.sub, font: r.code ? 'Consolas' : undefined, size: extra.size,
      };
      if (r.href && /^(https?:|mailto:)/i.test(r.href)) out.push(new ExternalHyperlink({ link: r.href, children: [new TextRun({ ...opts, style: 'Hyperlink' })] }));
      else out.push(new TextRun(opts));
    }
    return out;
  }

  function blocks(list, depth = 0, inTable = false) {
    const tr = inTable ? tableRun : {};
    const tp = inTable ? tablePara : {};
    const out = [];
    for (const b of list) {
      switch (b.type) {
        case 'heading':
          out.push(new Paragraph({ heading: HEADINGS[Math.min(5, b.level - 1)], children: runs(b.inlines, tr), ...tp }));
          break;
        case 'paragraph':
          out.push(new Paragraph({
            children: runs(b.inlines, { ...(b.style === 'caption' ? { italic: true } : {}), ...tr }),
            indent: b.style === 'quote' ? { left: 720 } : undefined,
            style: b.style === 'caption' ? 'Caption' : undefined,
            ...tp,
          }));
          break;
        case 'list': out.push(...listBlocks(b, depth, inTable)); break;
        case 'table': out.push(tableBlock(b), new Paragraph({ children: [] })); break;
        case 'code':
          for (const line of b.text.split('\n')) out.push(new Paragraph({ children: [new TextRun({ text: line, font: 'Consolas', size: 19 })], shading: { type: ShadingType.CLEAR, fill: 'F2F2F2', color: 'auto' }, spacing: { after: 0 } }));
          break;
        case 'hr':
          out.push(new Paragraph({ children: [], border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '999999', space: 1 } } }));
          break;
        case 'image':
          out.push(new Paragraph({ children: [new TextRun({ text: `(Image${b.alt ? ': ' + b.alt : ''})`, italics: true, color: '666666' })] }));
          break;
        default: break;
      }
    }
    return out;
  }

  function listBlocks(list, depth, inTable = false) {
    const tr = inTable ? tableRun : {};
    const tp = inTable ? tablePara : {};
    const out = [];
    const instance = ++listInstance;
    for (const item of list.items) {
      let first = true;
      for (const b of item.blocks) {
        if (b.type === 'list') { out.push(...listBlocks(b, depth + 1, inTable)); continue; }
        if (first && (b.type === 'paragraph' || b.type === 'heading')) {
          const label = list.ordered && item.label && !/^\d+[.)]?$/.test(item.label) ? [new TextRun({ text: item.label + ' ', size: tr.size })] : [];
          out.push(new Paragraph({
            numbering: { reference: list.ordered ? 'numbers' : 'bullets', level: Math.min(depth, 8), instance },
            children: [...label, ...runs(b.inlines, tr)],
            ...tp,
          }));
          first = false;
        } else {
          for (const p of blocks([b], depth, inTable)) out.push(p);
        }
      }
    }
    return out;
  }

  function tableBlock(t) {
    const table = normalizeTable(t);
    const nCols = Math.max(1, ...table.rows.map(r => r.reduce((s, c) => s + (c.colspan || 1), 0)));
    const headerRows = [];
    for (const r of table.rows) { if (r.length && r.every(c => c.header)) headerRows.push(r); else break; }
    const rows = table.rows.map((r, ri) => new TableRow({
      tableHeader: ri < headerRows.length,
      children: r.map(c => {
        const content = blocks(c.blocks || [], 0, true).filter(x => x instanceof Paragraph || x instanceof Table);
        return new TableCell({
          children: content.length ? content : [new Paragraph({ children: [] })],
          rowSpan: c.rowspan > 1 ? c.rowspan : undefined,
          columnSpan: c.colspan > 1 ? c.colspan : undefined,
          shading: c.header ? { type: ShadingType.CLEAR, fill: 'E7ECF2', color: 'auto' } : undefined,
        });
      }),
    }));
    return new Table({
      rows: rows.length ? rows : [new TableRow({ children: [new TableCell({ children: [new Paragraph({ children: [] })] })] })],
      width: { size: 100, type: WidthType.PERCENTAGE },
      columnWidths: Array(nCols).fill(Math.floor(9000 / nCols)),
    });
  }

  const levels = (fmt) => Array.from({ length: 9 }, (_, i) => ({
    level: i,
    format: fmt === 'bullet' ? LevelFormat.BULLET : [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][i % 3],
    text: fmt === 'bullet' ? ['•', '◦', '▪'][i % 3] : `%${i + 1}.`,
    alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 360 * (i + 1), hanging: 360 } } },
  }));

  const d = new Document({
    title,
    creator: 'doc-to-md',
    footnotes,
    styles: custom ? customStyles(st) : { default: { document: { run: { font: 'Calibri', size: 22 } } } },
    numbering: { config: [{ reference: 'bullets', levels: levels('bullet') }, { reference: 'numbers', levels: levels('number') }] },
    sections: [{
      properties: custom ? { page: { size: PAGE[st.pageSize], margin: Object.fromEntries(['top', 'right', 'bottom', 'left'].map(k => [k, Math.round(st.margin * TWIP_PER_MM)])) } } : undefined,
      children: blocks(doc.blocks.filter(b => b.type !== 'pagebreak')),
    }],
  });
  void inlinesText;
  return Packer.toBlob(d);
}

/** Word styles from the custom settings: the document defaults (Normal) and Heading 1–6. */
function customStyles(st) {
  const font = FONTS[st.font].word;
  const color = st.headingColor.slice(1).toUpperCase();
  const heading = (level) => ({
    run: { font, size: Math.round(headingSize(st, level) * 2), bold: true, italics: false, color },
    paragraph: { spacing: { before: Math.round(st.headingBefore * TWIP), after: Math.round(st.headingAfter * TWIP), line: 240, lineRule: 'auto' }, keepNext: true, keepLines: true },
  });
  return {
    default: {
      document: {
        run: { font, size: Math.round(st.size * 2) },
        paragraph: {
          spacing: { before: Math.round(st.spaceBefore * TWIP), after: Math.round(st.spaceAfter * TWIP), line: Math.round(st.lineSpacing * 240), lineRule: 'auto' },
          alignment: st.align === 'justify' ? AlignmentType.JUSTIFIED : AlignmentType.LEFT,
        },
      },
      heading1: heading(1), heading2: heading(2), heading3: heading(3),
      heading4: heading(4), heading5: heading(5), heading6: heading(6),
    },
  };
}
