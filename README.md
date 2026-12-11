# pdf-office-document-engine

Client-side TypeScript/ESM engine for bidirectional document conversions (**PDF ⇄ Word `.docx`**, **PDF ⇄ Excel `.xlsx`/`.csv`**, **PDF ⇄ PowerPoint `.pptx`**, **PDF ⇄ JPG**, and **HTML → PDF Print-Shield**) with zero server uploads.

**Live Interactive Web Tool:** [PDF to Word, Excel, PPT & JPG Converter on ToolsMetrics](https://www.toolsmetrics.com/pdf-converter)

## Installation

```bash
npm install pdf-office-document-engine
```

## Features

- **Spatial X/Y Coordinate Table Clustering:** Groups raw positioned PDF text items into horizontal baselines (`clusterPositionedItemsIntoRows`) and aligns vertical columns (`alignRowsIntoColumns`).
- **PDF ⇄ Excel (`.xlsx` / `.csv`):** Generates multi-sheet or merged workbooks (`convertPdfPagesToExcelBlob`) and compiles wide spreadsheets back into auto-scaled Landscape PDFs (`convertExcelSheetsToPdfBytes`).
- **PDF ⇄ Word (`.docx`):** Synthesizes valid OpenXML `.docx` archives with heading/table reconstruction (`convertPdfRowsToWordDocxBlob`), parses `.docx` archives (`parseDocxArchive`), and writes vector PDFs (`convertWordBlocksToPdfBytes`) with full diacritic support.
- **PDF ⇄ PowerPoint (`.pptx`):** Generates 16:9 OpenXML slide decks (`convertPdfPagesToPptxBlob`), parses `.pptx` (`parsePptxArchive`), and compiles 3-Up Handout PDFs (`convertPptSlidesToPdfBytes`).
- **PDF ⇄ JPG & HTML Print-Shield:** Extracts embedded raw JPEG streams (`extractEmbeddedJpegsFromPdfBytes`), creates image-to-PDF storyboards (`convertJpgStoryboardToPdfBytes`), and injects anti-slicing `break-inside: avoid` CSS rules (`injectSmartPrintShieldCss`).

## Usage

```ts
import {
  buildSamplePdfPages,
  convertPdfPagesToExcelBlob,
  convertPdfRowsToWordDocxBlob,
  convertExcelSheetsToPdfBytes,
} from 'pdf-office-document-engine';

const pages = buildSamplePdfPages();
const pageRows = pages.map((p) => p.rows);

const { blob: xlsxBlob, previewGrid } = await convertPdfPagesToExcelBlob(pageRows, {
  mergeIntoSingleSheet: true,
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

`pdf-office-document-engine` v1.0.0 (`yTolerance = 3.5`, `xColumnTolerance = 18` on top of `pdfjs-dist`) was independently benchmarked by [EvalMatch](https://evalmatch.com/solvers/npm-pdf-office-document-engine) in the **Text-Only (No OCR)** category:

- **Digital PDFs passed:** **6/7** core digital PDFs + **1/1** digital Brazilian DANFE invoice (**7/8 digital PDFs**, emitting structured Markdown table rows)
- **Latency:** **5.8 ms** overall p50 / **14.8 ms** cleared digital median (`1.6 ms` on dense quarterly KPI tables, `4.5 ms` on DANFE invoice, `13.5 ms` on 2-column arXiv paper, `16.0 ms` on IRS Form 1040, `32.5 ms` on FDA clinical label)
- **Full results & comparison:** [Solver page](https://evalmatch.com/solvers/npm-pdf-office-document-engine) · [Head-to-head vs `pdfjs-dist`](https://evalmatch.com/compare/pdf-office-document-engine-vs-pdfjs-dist)

## Development

```bash
npm run build
npm test
```

## License

MIT — © 2026 [Sergiu Golub](https://www.toolsmetrics.com/about)
