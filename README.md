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

## Development

```bash
npm run build
npm test
```

## License

MIT — © 2026 [Sergiu Golub](https://www.toolsmetrics.com/about)
