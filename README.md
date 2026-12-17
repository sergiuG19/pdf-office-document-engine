# pdf-office-document-engine

Client-side TypeScript/ESM engine for bidirectional document conversions (**PDF ⇄ Word `.docx`**, **PDF ⇄ Excel `.xlsx`/`.csv`**, **PDF ⇄ PowerPoint `.pptx`**, **PDF ⇄ JPG**, and **HTML → PDF Print-Shield**) with zero server uploads.

**Live Interactive Web Tool:** [PDF to Word, Excel, PPT & JPG Converter on ToolsMetrics](https://www.toolsmetrics.com/pdf-converter)

## Installation

```bash
npm install pdf-office-document-engine
# Optional peer dependency when extracting text from real PDF files:
npm install pdfjs-dist
```

> **Zero-CVE spreadsheets (`v1.1.0+`):** `pdf-office-document-engine` ships a built-in zero-CVE OOXML (`.xlsx`) & CSV codec built on `jszip` and `papaparse`, with no dependency on legacy `xlsx@0.18.5`.

## Features

- **Spatial X/Y Coordinate Table Clustering:** Groups raw positioned PDF text items into horizontal baselines (`clusterPositionedItemsIntoRows`) and aligns vertical columns (`alignRowsIntoColumns`).
- **Explicit Extraction Diagnostics (`v1.2.0+`):** Classifies each page as `'extracted' | 'partial' | 'needs-ocr'` with structured warnings (`ZERO_TEXT_LAYER`, `LOW_TEXT_DENSITY`, `SPARSE_MARGIN_COLUMN`) via `extractSpatialRowsWithDiagnostics` and `summarizeDocumentDiagnostics` so pipelines never silently index image-only scans as empty text.
- **PDF ⇄ Excel (`.xlsx` / `.csv`):** Generates multi-sheet or merged workbooks (`convertPdfPagesToExcelBlob`) and compiles wide spreadsheets back into auto-scaled Landscape PDFs (`convertExcelSheetsToPdfBytes`).
- **PDF ⇄ Word (`.docx`):** Synthesizes valid OpenXML `.docx` archives with heading/table reconstruction (`convertPdfRowsToWordDocxBlob`), parses `.docx` archives (`parseDocxArchive`), and writes vector PDFs (`convertWordBlocksToPdfBytes`) with full diacritic support.
- **PDF ⇄ PowerPoint (`.pptx`):** Generates 16:9 OpenXML slide decks (`convertPdfPagesToPptxBlob`), parses `.pptx` (`parsePptxArchive`), and compiles 3-Up Handout PDFs (`convertPptSlidesToPdfBytes`).
- **PDF ⇄ JPG & HTML Print-Shield:** Extracts embedded raw JPEG streams (`extractEmbeddedJpegsFromPdfBytes`), creates image-to-PDF storyboards (`convertJpgStoryboardToPdfBytes`), and injects anti-slicing `break-inside: avoid` CSS rules (`injectSmartPrintShieldCss`).

## Usage

### Convert Your Own PDF to Structured Table Rows / Excel (`pdfjs-dist`)

Pass any `pdfjs-dist` `PDFPageProxy` into `extractSpatialRowsFromPdfPage`, then align columns or export `.xlsx` / `.csv` / `.docx`:

```ts
import fs from 'node:fs/promises';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  extractSpatialRowsFromPdfPage,
  alignRowsIntoColumns,
  convertPdfPagesToExcelBlob,
} from 'pdf-office-document-engine';

const data = new Uint8Array(await fs.readFile('./invoice.pdf'));
const pdf = await getDocument({ data, useSystemFonts: true }).promise;

const pageRows = [];
for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
  const page = await pdf.getPage(pageNum);
  const rows = await extractSpatialRowsFromPdfPage(page, 3.5);
  pageRows.push(rows);
}
await pdf.destroy();

// 1) Column-aligned 2D table matrix per page
const page1Table = alignRowsIntoColumns(pageRows[0], 18);

// 2) Or synthesize a multi-sheet .xlsx workbook directly
const { blob: xlsxBlob } = await convertPdfPagesToExcelBlob(pageRows, {
  mergeIntoSingleSheet: false,
  outputFormat: 'xlsx',
  xColumnTolerance: 18,
});
```

### Per-Page Extraction Diagnostics (`extracted` | `partial` | `needs-ocr`)

In automated ingestion pipelines, an image-only scan returning 0 characters should be routed to OCR rather than silently indexed as empty:

```ts
import {
  extractSpatialRowsWithDiagnostics,
  summarizeDocumentDiagnostics,
} from 'pdf-office-document-engine';

const pageResults = [];
for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
  const page = await pdf.getPage(pageNum);
  const diag = await extractSpatialRowsWithDiagnostics(page, {
    yTolerance: 3.5,
    xColumnTolerance: 18,
    pageNumber: pageNum,
  });
  pageResults.push({ pageNumber: pageNum, ...diag });
}

const summary = summarizeDocumentDiagnostics(pageResults);
// summary.status -> 'extracted' | 'partial' | 'needs-ocr'
// summary.pagesNeedingOcr -> e.g. [2, 5] (route only scanned pages to OCR)
// summary.warnings -> ZERO_TEXT_LAYER / LOW_TEXT_DENSITY / SPARSE_MARGIN_COLUMN
```

### Quick Test With Built-In Sample Pages (No `pdfjs-dist` Required)

```ts
import {
  buildSamplePdfPages,
  convertPdfPagesToExcelBlob,
  convertPdfRowsToWordDocxBlob,
} from 'pdf-office-document-engine';

const pages = buildSamplePdfPages();
const pageRows = pages.map((p) => p.rows);

const { blob: xlsxBlob, previewGrid } = await convertPdfPagesToExcelBlob(pageRows, {
  mergeIntoSingleSheet: false,
  outputFormat: 'xlsx',
  xColumnTolerance: 18,
});

const { blob: docxBlob, tablesReconstructed } = await convertPdfRowsToWordDocxBlob(pageRows, {
  mode: 'editable',
  detectHeadings: true,
  reconstructTables: true,
  preservePageBreaks: true,
});

console.log({ xlsxSize: xlsxBlob.size, rows: previewGrid.length, docxSize: docxBlob.size, tablesReconstructed });
```

*(Note: Optional TrueType Unicode jsPDF helpers `convertWordBlocksToUnicodePdfBlob` and `convertExcelSheetsToUnicodePdfBlob` dynamically load `jspdf` / `jspdf-autotable` and expect `roboto-regular.txt` / `roboto-bold.txt` base64 font assets when used.)*

## Independent Benchmark (EvalMatch)

`pdf-office-document-engine` v1.0.0 (`yTolerance = 3.5`, `xColumnTolerance = 18` on top of `pdfjs-dist`) was independently evaluated by [EvalMatch](https://evalmatch.com/solvers/npm-pdf-office-document-engine) in the **Text-Only (No OCR)** category:

- **Live core score:** **6/10 (60%)** on EvalMatch's 10-document core Parse suite (which includes 3 image-only scans where text-only extractors do not run OCR) — clearing **6/7 core digital PDFs** plus **1/1 digital Brazilian DANFE invoice** (`5.8 ms` all-10 p50 / `14.8 ms` cleared digital median).
- **Where it differs from plain `pdfjs-dist`:** On EvalMatch's head-to-head page, plain `pdfjs-dist` scores higher overall (`78%`) on flat text checks because it emits unaligned raw text streams. `pdf-office-document-engine` trades flat-text permissiveness for **column-aligned table structure** (`| col | col |` rows / Excel sheets) — passing IRS Form 1040 (`16.0 ms`), 2-column arXiv paper (`13.5 ms`), dense KPI tables (`1.6 ms`), FDA clinical label (`32.5 ms`), and DANFE (`4.5 ms`), with one digital miss (`us-public-law-115-184-statute`, `3/4`) where side-margin legislative notes were bucketed into table columns.
- **Full results & comparison:** [Solver page](https://evalmatch.com/solvers/npm-pdf-office-document-engine) · [Head-to-head vs `pdfjs-dist`](https://evalmatch.com/compare/pdf-office-document-engine-vs-pdfjs-dist)

## Development

```bash
npm run build
npm test
```

## License

MIT — © 2026 [Sergiu Golub](https://www.toolsmetrics.com/about)
