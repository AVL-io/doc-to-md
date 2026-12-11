# Doc to Markdown

A browser-based converter between Word, Excel or PDF documents and Markdown. It
was designed for dense technical reports, such as Environmental Impact
Assessment (EIA) reports, whose Markdown output is intended for AI tools.

- **No installation and no cost.** The app is a static web page, hosted free on
  GitHub Pages. It can also be installed as a Progressive Web App (PWA) or used
  as a single downloaded HTML file.
- **Local processing.** Documents are read and converted inside the browser and
  are never uploaded. A Content Security Policy technically prevents the page
  from sending data to any other server.
- **Offline use.** After the first visit, the installed app works with no
  internet connection.

## Functions

| Direction | Input | Output |
| --- | --- | --- |
| Document → Markdown | `.pdf`, `.docx`, `.xlsx` (also `.docm`, `.xlsm`) | `.md` plus a verification report |
| Markdown → Document | `.md` | Word `.docx`, Excel `.xlsx`, PDF, standalone `.html` |

### Conversion to Markdown

- **Text structure.** Headings (including automatic numbering such as "6.1.1.5"),
  paragraphs, bulleted and numbered lists (nested), bold and italic text,
  hyperlinks, footnotes, sub- and superscripts.
- **Tables with merged cells.** Row and column spans are preserved. Two output
  styles are available:
  - *HTML tables* (recommended): a `<table>` with `rowspan`/`colspan` is
    embedded in the Markdown. The structure is exact, and both AI tools and
    Markdown viewers read it correctly. Tables without merged cells remain
    ordinary Markdown tables.
  - *Pure Markdown*: merged values are repeated in every cell they span.
- **Word.** The document's internal XML is read directly. Merged cells, list
  numbering, tracked changes, text boxes, footnotes and endnotes, comments,
  headers and footers, the table of contents and cover pages are all
  recognised. Single-column layout boxes are output as ordinary text.
- **Excel.** Every visible sheet becomes a section. Cells are shown as Excel
  displays them (number formats, percentages and dates as `yyyy-mm-dd`), and
  merged cells are kept. Blocks separated by empty rows become separate tables.
  Hidden sheets, rows and columns are optional.
- **PDF (digitally generated).** Text is extracted rather than recognised.
  Tables are rebuilt from the drawn border lines, which recovers merged cells.
  Tagged PDFs, such as Word's "Save as PDF", also provide headings, lists,
  figures and header/footer marks. Tables without borders are rebuilt from those
  tags. Tables that continue across pages are joined, with the repeated header
  row removed. Optional page markers (`<!-- Page 5 -->`) support traceability.
- **Scanned pages (OCR, English).** Pages that are only an image are found
  automatically (almost no text, and an image covering most of the page) and
  their text is recognised on the computer with Tesseract. Digital pages in the
  same file are read as usual. Headings, lists, header/footer removal and tables
  work as for digital PDFs: table borders are found in the page image, so merged
  cells are recovered. OCR takes a few seconds per page (high quality, 300 dpi,
  is the default; 200 dpi is faster). A **Cancel** button stops a long run.
  - OCR text can contain errors, such as 0 and O or 1 and l, which no automatic
    check can detect. Scanned pages are therefore never reported as "Complete":
    the report asks for review, lists each OCR page with its confidence, and
    outlines low-confidence words on the original page in the side-by-side review.
  - Not supported: rotated pages, handwriting, other languages, and badly skewed
    scans (tables may then be read as plain text).
  - The OCR files (about 7 MB) are downloaded the first time they are needed and
    then kept for offline use; **Download OCR files now** (in the options) does
    this in advance. OCR is not available in the single-file offline copy.
  - **Choice of OCR engine.** The options offer two engines, and the choice is
    remembered in the browser:
    - *Tesseract* (default): English, about 7 MB of files.
    - *OCRia-nano 1.5* (LlamaIndex, run by LiteParse in WebAssembly): Latin-script
      languages, about 30 MB of files. It runs entirely in the browser and fully
      offline, from files served by the app itself; nothing is downloaded from
      Hugging Face at run time. On the synthetic test scans it reads units and
      item numbers more exactly than Tesseract (for example `μg/m3` and `A.1`),
      including on the noisy, rotated scan. It is slower: about 4–6 seconds per
      page at 300 dpi. Only its text recognition is used; tables, headings and
      header/footer removal use the same page analysis as for Tesseract.
      OCRia-nano rates whole lines, so each word carries the confidence of its line.
    - The verification report states the app version and, for scanned pages, the
      OCR engine used.

### Word and PDF styles

In the Markdown → Document tab, **Edit styles…** sets the look of every Word and
PDF file created from Markdown. The settings are remembered in the browser and
are also used by the reader's Word and PDF views.

- **Body text:** font (Arial, Calibri or Times New Roman), size, space before and
  after each paragraph, line spacing, and left or justified alignment.
- **Headings:** size of Heading 1 to 6, space before and after, and colour
  (headings are bold).
- **Tables and page:** table text size, spacing inside cells, page size (A4 or
  Letter) and margins.

When **Use custom styles** is off, the built-in styles are used, as in earlier
versions (Word: Calibri 11 pt; PDF: Roboto 10.5 pt).

Word files use the font itself and set Word's own styles (Normal and Heading 1–6),
so the document can still be restyled in Word. A PDF cannot rely on installed
fonts, so it embeds a free font with the same character widths: Arimo for
Arial, Carlito for Calibri and Tinos for Times New Roman (SIL Open Font License).
Text therefore breaks into lines in the same places. These font files (1.3 to
2.5 MB per font) are downloaded the first time they are needed and then kept for
offline use. The single-file offline copy cannot load them, so its PDFs keep
Roboto (all other style settings still apply) and a notice says so.

### Removal before conversion

Before each conversion, the app asks which items to remove: images and charts,
headers and footers, page numbers, the table of contents (and lists of tables
and figures), footnotes, comments and the cover page. It also asks whether to
accept tracked changes. The choices are remembered in the browser. Every removed
item is listed in the verification report.

### Markdown reader

In the Markdown → Document tab, every queued file has a **Read** button (the file
name is also clickable). Converted Markdown from the Document → Markdown tab opens
in the same reader through **Read the .md**.

- **View as:** Markdown (editable source with line numbers and syntax colours),
  Word, PDF, Excel and Web page.
  - *PDF* is the real PDF that would be created, shown page by page with thumbnails.
  - *Excel* shows the sheets of the real `.xlsx`, with merged cells and sheet tabs.
  - *Web page* is the content of the `.html` file that would be created.
  - *Word* is an approximate page-style rendering of the same content (Word may
    break pages and apply fonts slightly differently).
- **Side by side:** source on the left, the converted look on the right. Scrolling
  is linked, and clicking a block in the preview selects it in the source.
- **Checks before converting:** problems that would affect the result, each with
  **Go to line**. Serious (🔴): footnote used but never defined, unclosed
  `<table>` or code block. Notes (🟠): images (not included), skipped heading
  levels, table rows with the wrong number of cells, links that cannot be followed,
  unsupported HTML tags, unused footnotes.
- **Editing:** the source can be edited. Edits update the outline, the checks and
  the previews, are kept in the queue (the edited text is the text that is
  converted), and can be saved as a new `.md` file or reverted.
- **Also:** outline (headings, tables, footnotes, images), search (`Ctrl+F`),
  text size, a light/dark switch, and arrows to move between queued files.
- Files of several megabytes open normally: syntax colours are switched off above
  about 400 KB, and long previews are drawn in chunks.

### Verification report

The app checks each conversion against an **independent inventory** of the
source file and produces a report with an overall result: *Complete*, *Review
recommended* or *Incomplete*.

1. **Text inventory check.** Every word in the source is looked for in the
   output. The result is a coverage percentage plus a list of any passages not
   found, with their location (section, page or cell).
2. **Numerical data check.** Every number (concentrations, limits, dates,
   coordinates and so on) is matched individually.
3. **Structural check.** Headings, list items, tables and sheets are counted in
   the source and the output and compared. For Word and Excel, every table is
   also compared **cell by cell**, including merged-cell positions.
4. **Deliberate exclusions.** Items removed on purpose are listed separately, so
   that they are not mistaken for losses.
5. **Duplication check.** Words that occur more often in the output than in the
   source are flagged.

**Items to review.** The top of each report lists only the items that need
attention, with colour coding: 🔴 missing or mismatched, 🟠 check
recommended (for example, a table rebuilt without border lines), 🟢 OK. The
same symbols are used throughout the downloaded report, so they remain visible
in any text editor or AI tool. Inside the app, the checklist provides:
- a **Show** button that opens the side-by-side review at the item;
- a **Reviewed** tick box (ticks are saved in the browser only);
- a filter that hides items already reviewed.

**Side-by-side review (PDF).** Each original page is shown next to its
converted output.
- Flagged tables are outlined in amber on the page and in the output.
- Text missing from the output is outlined in red on the page.
- The item selected from the checklist is outlined in blue.
- **Flagged page** buttons jump between pages that contain flagged items.

**Limitation.** The text check proves that every value is *present* in the
output. For PDFs, it cannot prove that every value sits in the *correct table
cell*, because a PDF stores no table structure. Critical PDF tables should
therefore be inspected visually in the side-by-side review. For Word and Excel,
cell positions are compared exactly.

## Use

### In the browser
Open the GitHub Pages address (for example `https://avl-io.github.io/doc-to-md/`).
Then:
1. Drag files onto the drop zone.
2. Click **Convert to Markdown**.
3. Confirm the options.

The two directions are shown as two cards at the top. Each has its own colour theme (navy for Document → Markdown, slate for Markdown → Document), with matching dark-mode versions, a three-step guide and its own drop zone. Files are routed automatically: a Markdown file dropped on Document → Markdown goes to Markdown → Document (and the reverse), and the card shows how many files are waiting. Messages appear as in-app notices rather than browser pop-ups. The `.md` files are downloaded automatically. Each tab (Document → Markdown,
Markdown → Document) keeps its own results list. **Clear results** empties that
list; files already downloaded are not affected.

### Installing as an app (PWA)
1. Open the address in Microsoft Edge or Google Chrome.
2. Click the **Install** icon in the address bar, or **Install app** in the page
   header.

The app then appears in the Start menu, opens in its own window and works
offline. Installation is per user and needs no administrator rights. Updates
are offered automatically when you are online. Some organisations disable PWA
installation; in that case, use the address directly or the offline file.

### Single-file offline version
Use the link at the bottom of the page to download `doc-to-md-offline.html`
(about 6 MB). It can be opened directly from disk, without hosting or internet
access. It does not update automatically.

## Development

Requirements: Node.js 20 or later.

```bash
npm install
```

```bash
npm run build
```

`npm run build` writes the app to `dist/`, including `dist/doc-to-md-offline.html`.

```bash
npm run serve
```

This serves `dist/` at http://localhost:8080/.

```bash
npm test
```

`npm test` builds the app, then converts every test file in a headless browser
with the real security policy. It writes the results to `test-output/`. Separate
scripts test the Markdown reader (`tests/run-reader-tests.mjs`), scanned pages
with OCR, including offline use (`tests/run-ocr-tests.mjs`), and Word and PDF
styles (`tests/run-style-tests.mjs`).

- `tests/fixtures/` contains synthetic test documents created by
  `tests/make-fixtures.py`. They hold no real data, so they can be committed.
  Expected results are listed in `tests/expectations.json`.
- `tests/private/` is excluded from git. Real documents placed there are
  converted by the test run but are never committed.
- Playwright is used only for tests. It is loaded from the global npm folder if
  it is not installed in the project.

### Source layout

| Path | Purpose |
| --- | --- |
| `src/app.js`, `src/index.html`, `src/styles.css` | User interface |
| `src/reader.js`, `src/lib/md-checks.js`, `src/lib/model-html.js`, `src/lib/preview.js` | Markdown reader (editor, checks, Word/PDF/Excel/Web previews) |
| `src/sw.js`, `src/manifest.webmanifest`, `src/icons/` | PWA (offline cache, install) |
| `src/lib/docx-reader.js`, `xlsx-reader.js`, `pdf-reader.js` | Readers that build the shared document model (`ast.js`) |
| `src/lib/ocr.js`, `src/lib/ocria.js`, `src/lib/ocria-worker.js`, `src/lib/scan.js` | Local OCR (Tesseract.js workers, or OCRia-nano 1.5 in LiteParse WebAssembly workers) and page-image analysis (table lines, line heights) |
| `src/lib/md-writer.js` | Document model → Markdown |
| `src/lib/md-reader.js`, `docx-writer.js`, `xlsx-writer.js`, `pdf-writer.js`, `html-writer.js` | Markdown → Word / Excel / PDF / HTML |
| `src/lib/doc-styles.js` | Word and PDF style settings and PDF font loading |
| `src/lib/verify.js` | Independent inventory and verification report |
| `build.mjs` | Build of the PWA and the single-file version |

### Deployment
`.github/workflows/pages.yml` builds the app and publishes it to GitHub Pages.
It runs on every push to `main`, and it can also be started manually from the
**Actions** tab. One-time setting: **Settings → Pages → Build and deployment →
Source: GitHub Actions**.

## Third-party components

All of the following are bundled into the app. None is loaded from the
internet at run time.

| Component | Use | Licence |
| --- | --- | --- |
| [pdf.js](https://github.com/mozilla/pdf.js) (`pdfjs-dist`) | Reading PDF files | Apache-2.0 |
| [JSZip](https://github.com/Stuk/jszip) | Reading and writing Office packages | MIT |
| [docx](https://github.com/dolanmiu/docx) | Writing Word files | MIT |
| [marked](https://github.com/markedjs/marked) | Reading Markdown | MIT |
| [pdfmake](https://github.com/bpampuch/pdfmake) (with Roboto font) | Writing PDF files | MIT (font: Apache-2.0) |
| [Tesseract.js](https://github.com/naptha/tesseract.js) and `tesseract.js-core` | OCR engine in the browser (WebAssembly) | Apache-2.0 |
| `@tesseract.js-data/eng` (English model, `4.0.0_best_int`) | OCR language data | MIT (package); the underlying Tesseract model files are published under Apache-2.0 |
| [LiteParse](https://github.com/run-llama/liteparse) WebAssembly build (`@llamaindex/liteparse-wasm` 2.23.3) | Runs the optional OCRia-nano engine in the browser | Apache-2.0 |
| Arimo, Carlito and Tinos fonts (`@expo-google-fonts/arimo`, `carlito`, `tinos`) | Embedded in PDFs with custom styles (Arial, Calibri and Times New Roman widths) | SIL Open Font License 1.1 (fonts); MIT (packages) |
| [OCRia-nano 1.5](https://huggingface.co/llamaindex/OCRia-nano) model files (detector, script router, Latin recognizer) | Optional OCR engine | OCRia-nano Model License (based on Open RAIL-M; shipped as `ocr/ocria-nano-1.5.0/models/LICENSE`). Free for personal, research and evaluation use, and for commercial use by organisations under USD 2 million annual revenue and under USD 2 million total funding; other commercial use, and products that compete with LlamaParse or LlamaCloud, need a commercial licence from LlamaIndex. |

The OCRia-nano model files are not stored in this repository. `npm run build`
downloads them once from the model's Hugging Face release (`v1.5.0`), checks
each file against a pinned SHA-256 hash (`tools/ocria-models.mjs`), and keeps
them in `.cache/` for later builds. To build without internet access, set
`OCRIA_DIR` to a folder that already holds the files.
