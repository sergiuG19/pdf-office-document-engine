import JSZip from 'jszip';
import {
  matrixToCsvString,
  parseXlsxOrCsvBuffer,
  writeXlsxBuffer,
  type SpreadsheetSheetInput,
} from './xlsxCodec.js';

// ══════════════════════════════════════════════════════════════════════════════
// TYPES & INTERFACES — 9-IN-1 OMNI-DIRECTIONAL PDF & OFFICE CONVERSION ENGINE
// ══════════════════════════════════════════════════════════════════════════════

export type ConversionPipelineId =
  | 'pdf-to-word'
  | 'word-to-pdf'
  | 'pdf-to-excel'
  | 'excel-to-pdf'
  | 'pdf-to-ppt'
  | 'ppt-to-pdf'
  | 'pdf-to-jpg'
  | 'jpg-to-pdf'
  | 'html-to-pdf';

export interface PositionedTextItem {
  text: string;
  x: number;
  y: number;
  width: number;
  fontSize: number;
  fontName: string;
  isBold?: boolean;
  isItalic?: boolean;
}

export interface ReconstructedRow {
  y: number;
  maxFontSize: number;
  cells: PositionedTextItem[];
}

export type PageExtractionStatus = 'extracted' | 'partial' | 'needs-ocr';

export type ExtractionWarningCode =
  | 'ZERO_TEXT_LAYER'
  | 'LOW_TEXT_DENSITY'
  | 'SPARSE_MARGIN_COLUMN';

export interface ExtractionWarning {
  code: ExtractionWarningCode;
  message: string;
  pageNumber?: number;
  columnIndex?: number;
}

export interface PageExtractionDiagnostics {
  status: PageExtractionStatus;
  rows: ReconstructedRow[];
  matrix: string[][];
  charCount: number;
  alphanumericCount: number;
  warnings: ExtractionWarning[];
  warningCount: number;
}

export interface DocumentExtractionDiagnostics {
  status: PageExtractionStatus;
  pages: (PageExtractionDiagnostics & { pageNumber: number })[];
  pagesNeedingOcr: number[];
  totalCharCount: number;
  warnings: ExtractionWarning[];
  warningCount: number;
}

/**
 * Minimal structural interface matching a pdfjs-dist `PDFPageProxy` instance.
 * Compatible with `pdfjs-dist` v4 / v5 / v6 without requiring a hard compile-time dependency.
 */
export interface PdfPageProxyLike {
  rotate?: number;
  getViewport(params: { scale: number; rotation?: number }): { width: number; height: number };
  getTextContent(): Promise<{
    items: Array<{
      str?: string;
      transform?: number[];
      width?: number;
      height?: number;
      fontName?: string;
    }>;
  }>;
  render?(params: {
    canvasContext: CanvasRenderingContext2D;
    viewport: { width: number; height: number };
  }): { promise: Promise<void> };
}

export interface PdfPageDescriptor {
  pageNumber: number; // 1-based
  widthPt: number;
  heightPt: number;
  selected: boolean;
  rotation: 0 | 90 | 180 | 270;
  thumbnailDataUrl?: string;
  rows: ReconstructedRow[];
}

export type PdfToWordMode = 'editable' | 'hybrid';

export interface PdfToWordOptions {
  mode: PdfToWordMode;
  detectHeadings: boolean;
  reconstructTables: boolean;
  preservePageBreaks: boolean;
}

export interface PdfToExcelOptions {
  mergeIntoSingleSheet: boolean;
  outputFormat: 'xlsx' | 'csv';
  yTolerance: number;
  xColumnTolerance: number;
}

export interface ExcelToPdfOptions {
  autoFitColumnsOnOnePage: boolean;
  orientation: 'auto' | 'portrait' | 'landscape';
  repeatHeaderOnEveryPage: boolean;
  pageSize: 'A4' | 'LETTER';
}

export interface PdfToPptOptions {
  slideRatio: '16:9' | '4:3';
  mode: 'editable' | 'crisp';
  dpi: 150 | 300;
}

export interface PptToPdfOptions {
  layoutMode: 'full-slide' | 'handout-3-up';
  includeSpeakerNotes: boolean;
  handoutHeader?: string;
  notesPrefix?: string;
}

export interface PdfToJpgOptions {
  dpi: 72 | 150 | 300;
  jpegQuality: number;
  extractionMode: 'render-pages' | 'extract-embedded';
}

export interface JpgToPdfItem {
  id: string;
  name: string;
  dataUrl: string;
  bytes: Uint8Array;
  mimeType: 'image/jpeg' | 'image/png';
  width: number;
  height: number;
  rotationDegrees: 0 | 90 | 180 | 270;
  originalByteSize: number;
}

export interface JpgToPdfOptions {
  pageFormat: 'A4' | 'LETTER' | 'FIT_IMAGE';
  orientation: 'auto' | 'portrait' | 'landscape';
  marginPt: 0 | 28 | 56;
  compressionQuality: number;
}

export interface HtmlToPdfOptions {
  pageSize: 'A4' | 'LETTER';
  orientation: 'portrait' | 'landscape';
  marginMm: 0 | 15 | 25;
  printShieldEnabled: boolean;
  includeBackgrounds: boolean;
  headerFooterPagination: boolean;
  documentTitle: string;
  pageWord?: string;
  ofWord?: string;
}

export interface ParsedWordBlock {
  type: 'heading1' | 'heading2' | 'heading3' | 'paragraph' | 'list-item' | 'table';
  text?: string;
  isBold?: boolean;
  isItalic?: boolean;
  rows?: string[][];
}

export interface ParsedPptSlide {
  slideNumber: number;
  title: string;
  bullets: string[];
  notes: string;
}

// ══════════════════════════════════════════════════════════════════════════════
// 1. PRE-CONVERSION PAGE RANGE PARSER & FORMATTER
// ══════════════════════════════════════════════════════════════════════════════

/**
 * Parses a human-friendly page range string (e.g., "1-3, 5, 8-12") into a sorted
 * array of unique 1-based page numbers bounded by [1, maxPages].
 */
export function parsePageRangeString(rangeStr: string, maxPages: number): number[] {
  if (!rangeStr || !rangeStr.trim() || maxPages <= 0) {
    return [];
  }
  const result = new Set<number>();
  const parts = rangeStr.split(/[,;]+/).map((p) => p.trim()).filter(Boolean);

  for (const part of parts) {
    const rangeMatch = part.match(/^(\d+)\s*-\s*(\d+)$/);
    if (rangeMatch) {
      const a = parseInt(rangeMatch[1], 10);
      const b = parseInt(rangeMatch[2], 10);
      const start = Math.max(1, Math.min(a, b));
      const end = Math.min(maxPages, Math.max(a, b));
      for (let p = start; p <= end; p++) {
        result.add(p);
      }
    } else if (/^\d+$/.test(part)) {
      const pageNum = parseInt(part, 10);
      if (pageNum >= 1 && pageNum <= maxPages) {
        result.add(pageNum);
      }
    }
  }

  return Array.from(result).sort((a, b) => a - b);
}

/**
 * Formats an array of 1-based page numbers (e.g., [1, 2, 3, 5, 8, 9, 10])
 * into compact range notation ("1-3, 5, 8-10").
 */
export function formatSelectedPagesToRange(selectedPages: number[]): string {
  const sorted = Array.from(new Set(selectedPages)).sort((a, b) => a - b);
  if (sorted.length === 0) return '';

  const ranges: string[] = [];
  let start = sorted[0];
  let prev = sorted[0];

  for (let i = 1; i < sorted.length; i++) {
    const curr = sorted[i];
    if (curr === prev + 1) {
      prev = curr;
    } else {
      ranges.push(start === prev ? `${start}` : `${start}-${prev}`);
      start = curr;
      prev = curr;
    }
  }
  ranges.push(start === prev ? `${start}` : `${start}-${prev}`);
  return ranges.join(', ');
}

/**
 * Formats byte size into human-readable KB / MB string.
 */
export function formatDocumentBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

// ══════════════════════════════════════════════════════════════════════════════
// 2. SPATIAL X/Y COORDINATE CLUSTERING ENGINE (PDF → EXCEL & PDF → WORD)
// ══════════════════════════════════════════════════════════════════════════════

/**
 * Groups positioned text items on a page into horizontal rows (within ±yTolerance)
 * and sorts cells strictly left-to-right (X ascending).
 */
export function clusterPositionedItemsIntoRows(
  rawItems: PositionedTextItem[],
  yTolerance: number = 3.5
): ReconstructedRow[] {
  const validItems = rawItems
    .filter((item) => item && typeof item.text === 'string' && item.text.trim().length > 0)
    .map((item) => ({
      ...item,
      text: item.text.trim(),
      x: Math.round(item.x * 10) / 10,
      y: Math.round(item.y * 10) / 10,
      width: item.width || Math.max(12, item.text.trim().length * (item.fontSize || 11) * 0.52),
      fontSize: item.fontSize || 11,
      fontName: item.fontName || 'Helvetica'
    }));

  // Sort top-to-bottom (Y ascending), then left-to-right (X ascending)
  validItems.sort((a, b) => (Math.abs(a.y - b.y) <= yTolerance ? a.x - b.x : a.y - b.y));

  const rows: ReconstructedRow[] = [];
  for (const item of validItems) {
    const existingRow = rows.find((r) => Math.abs(r.y - item.y) <= yTolerance);
    if (existingRow) {
      existingRow.cells.push(item);
      existingRow.maxFontSize = Math.max(existingRow.maxFontSize, item.fontSize);
    } else {
      rows.push({
        y: item.y,
        maxFontSize: item.fontSize,
        cells: [item]
      });
    }
  }

  // Sort cells strictly left-to-right within each row and merge adjacent word fragments
  for (const row of rows) {
    row.cells.sort((a, b) => a.x - b.x);
    const mergedCells: PositionedTextItem[] = [];
    for (const cell of row.cells) {
      const prev = mergedCells[mergedCells.length - 1];
      if (prev) {
        const prevRight = prev.x + prev.width;
        const gap = cell.x - prevRight;
        // If gap is small (< 14pt), treat as adjacent words in the same cell/phrase
        if (gap >= -4 && gap <= 14) {
          prev.text = `${prev.text} ${cell.text}`;
          prev.width = Math.max(prev.width, cell.x + cell.width - prev.x);
          prev.fontSize = Math.max(prev.fontSize, cell.fontSize);
          continue;
        }
      }
      mergedCells.push({ ...cell });
    }
    row.cells = mergedCells;
  }

  return rows;
}

/**
 * Extracts and spatially clusters text items from a `pdfjs-dist` PDFPageProxy object.
 */
export async function extractSpatialRowsFromPdfPage(
  pdfPage: PdfPageProxyLike,
  yTolerance: number = 3.5
): Promise<ReconstructedRow[]> {
  const textContent = await pdfPage.getTextContent();
  const viewport = pdfPage.getViewport({ scale: 1.0 });

  const items: PositionedTextItem[] = (textContent.items || [])
    .filter((item) => Boolean(item && typeof item.str === 'string' && item.str.trim().length > 0))
    .map((item) => {
      const transform = item.transform || [11, 0, 0, 11, 0, 0];
      const x = Math.round(transform[4] * 10) / 10;
      const y = Math.round((viewport.height - transform[5]) * 10) / 10;
      const fontSize = Math.round(Math.hypot(transform[0], transform[1]) * 10) / 10 || 11;
      const fontName = String(item.fontName || '');

      return {
        text: (item.str || '').trim(),
        x,
        y,
        width: item.width || 0,
        fontSize,
        fontName,
        isBold: /bold|black|heavy/i.test(fontName),
        isItalic: /italic|oblique/i.test(fontName)
      };
    });

  return clusterPositionedItemsIntoRows(items, yTolerance);
}

/**
 * Evaluates reconstructed spatial rows and column alignment to emit explicit per-page
 * production diagnostics (`extracted` | `partial` | `needs-ocr`) and structured warnings
 * so automated pipelines never treat image-only scans or margin-note splits as silent successes.
 */
export function analyzeSpatialRowsDiagnostics(
  rows: ReconstructedRow[],
  xColumnTolerance: number = 18,
  pageNumber?: number
): PageExtractionDiagnostics {
  const safeRows = Array.isArray(rows) ? rows : [];
  const matrix = alignRowsIntoColumns(safeRows, xColumnTolerance);
  const warnings: ExtractionWarning[] = [];

  let charCount = 0;
  let alphanumericCount = 0;

  for (const row of safeRows) {
    for (const cell of row.cells) {
      const trimmed = (cell.text || '').trim();
      charCount += trimmed.length;
      const alnum = trimmed.match(/[\p{L}\p{N}]/gu);
      if (alnum) alphanumericCount += alnum.length;
    }
  }

  if (safeRows.length === 0 || charCount === 0) {
    warnings.push({
      code: 'ZERO_TEXT_LAYER',
      message:
        'Page returned 0 extracted characters. This is likely an image-only scan or vector-outlined page that requires OCR.',
      ...(pageNumber !== undefined ? { pageNumber } : {})
    });
    return {
      status: 'needs-ocr',
      rows: safeRows,
      matrix,
      charCount: 0,
      alphanumericCount: 0,
      warnings,
      warningCount: warnings.length
    };
  }

  if (alphanumericCount === 0) {
    warnings.push({
      code: 'LOW_TEXT_DENSITY',
      message:
        'Page text stream contained only punctuation or symbols with zero alphanumeric characters; OCR is recommended.',
      ...(pageNumber !== undefined ? { pageNumber } : {})
    });
    return {
      status: 'needs-ocr',
      rows: safeRows,
      matrix,
      charCount,
      alphanumericCount: 0,
      warnings,
      warningCount: warnings.length
    };
  }

  // Flag outer edge columns populated on very few rows (typical signature of side-margin notes
  // or gutter annotations getting bucketed into table cells alongside body/title text).
  const rowCount = matrix.length;
  const colCount = matrix.reduce((max, r) => Math.max(max, r.length), 0);
  if (rowCount >= 5 && colCount >= 2) {
    const edgeCols = colCount === 2 ? [0, 1] : [0, colCount - 1];
    for (const colIdx of edgeCols) {
      const populatedCells = matrix
        .map((r) => (r[colIdx] || '').trim())
        .filter((val) => val.length > 0);
      const fillRatio = populatedCells.length / rowCount;
      const avgLen =
        populatedCells.length > 0
          ? populatedCells.reduce((sum, v) => sum + v.length, 0) / populatedCells.length
          : 0;
      if (populatedCells.length > 0 && populatedCells.length <= 2 && fillRatio <= 0.15 && avgLen <= 28) {
        warnings.push({
          code: 'SPARSE_MARGIN_COLUMN',
          message: `Outer column ${colIdx + 1} is populated on only ${populatedCells.length}/${rowCount} rows (avg ${Math.round(avgLen)} chars), which may indicate side-margin annotations split into table cells.`,
          ...(pageNumber !== undefined ? { pageNumber } : {}),
          columnIndex: colIdx
        });
      }
    }
  }

  return {
    status: warnings.length > 0 ? 'partial' : 'extracted',
    rows: safeRows,
    matrix,
    charCount,
    alphanumericCount,
    warnings,
    warningCount: warnings.length
  };
}

/**
 * Extracts spatial rows from a `pdfjs-dist` PDFPageProxy and returns explicit extraction
 * status (`extracted` | `partial` | `needs-ocr`), aligned column matrix, and warnings.
 */
export async function extractSpatialRowsWithDiagnostics(
  pdfPage: PdfPageProxyLike,
  options: {
    yTolerance?: number;
    xColumnTolerance?: number;
    pageNumber?: number;
  } = {}
): Promise<PageExtractionDiagnostics> {
  const { yTolerance = 3.5, xColumnTolerance = 18, pageNumber } = options;
  const rows = await extractSpatialRowsFromPdfPage(pdfPage, yTolerance);
  return analyzeSpatialRowsDiagnostics(rows, xColumnTolerance, pageNumber);
}

/**
 * Aggregates per-page extraction diagnostics into a single document-level routing summary
 * (`status`, `pagesNeedingOcr`, `warnings`, `warningCount`).
 */
export function summarizeDocumentDiagnostics(
  pages: (PageExtractionDiagnostics & { pageNumber: number })[]
): DocumentExtractionDiagnostics {
  const pagesNeedingOcr: number[] = [];
  const warnings: ExtractionWarning[] = [];
  let totalCharCount = 0;

  for (const page of pages) {
    totalCharCount += page.charCount;
    if (page.status === 'needs-ocr') {
      pagesNeedingOcr.push(page.pageNumber);
    }
    for (const w of page.warnings) {
      warnings.push(w.pageNumber !== undefined ? w : { ...w, pageNumber: page.pageNumber });
    }
  }

  let status: PageExtractionStatus = 'extracted';
  if (pages.length === 0 || pagesNeedingOcr.length === pages.length) {
    status = 'needs-ocr';
  } else if (pagesNeedingOcr.length > 0 || warnings.length > 0) {
    status = 'partial';
  }

  return {
    status,
    pages,
    pagesNeedingOcr,
    totalCharCount,
    warnings,
    warningCount: warnings.length
  };
}

/**
 * Renders a `pdfjs-dist` PDFPageProxy into a JPEG Data URL at the chosen DPI (72, 150, 300)
 * and rotation (0, 90, 180, 270).
 */
export async function renderPdfPageToJpgDataUrl(
  pdfPage: PdfPageProxyLike,
  dpi: 72 | 150 | 300 = 150,
  jpegQuality: number = 0.92,
  rotationDegrees: 0 | 90 | 180 | 270 = 0
): Promise<{ dataUrl: string; width: number; height: number }> {
  if (!pdfPage.render) {
    throw new Error('pdfPage.render is not available on this PdfPageProxyLike object.');
  }
  const scale = dpi / 72;
  const baseRotation = (pdfPage.rotate || 0) + rotationDegrees;
  const viewport = pdfPage.getViewport({ scale, rotation: baseRotation % 360 });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(viewport.width));
  canvas.height = Math.max(1, Math.round(viewport.height));

  const ctx = canvas.getContext('2d')!;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  await pdfPage.render({ canvasContext: ctx, viewport }).promise;
  return {
    dataUrl: canvas.toDataURL('image/jpeg', jpegQuality),
    width: canvas.width,
    height: canvas.height
  };
}

/**
 * Pure-TypeScript binary PDF stream parser fallback (extracts MediaBox dimensions and BT..ET text blocks
 * with Tm/Td coordinates and Tf font sizes). Works in Node.js unit tests and zero-worker environments.
 */
export function parsePdfBytesFallback(
  pdfBytes: Uint8Array,
  yTolerance: number = 3.5
): PdfPageDescriptor[] {
  const decoder = new TextDecoder('latin1');
  const rawStr = decoder.decode(pdfBytes);

  // Extract MediaBox dimensions per page object
  const pageMatches =
    rawStr.match(/<<\s*\/Type\s*\/Page\b[\s\S]*?>>/g) || [];
  const streamRegex = /stream\r?\n([\s\S]*?)\r?\nendstream/g;
  const streams: string[] = [];
  let m: RegExpExecArray | null;
  while ((m = streamRegex.exec(rawStr)) !== null) {
    if (m[1].includes('BT') && m[1].includes('ET')) {
      streams.push(m[1]);
    }
  }

  const pageCount = Math.max(1, streams.length, pageMatches.length);
  const descriptors: PdfPageDescriptor[] = [];

  for (let idx = 0; idx < pageCount; idx++) {
    let widthPt = 595.28;
    let heightPt = 841.89;
    const pObj = pageMatches[idx] || pageMatches[0] || '';
    const mbMatch = pObj.match(
      /\/MediaBox\s*\[\s*([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+([\d.]+)\s*\]/
    );
    if (mbMatch) {
      widthPt = parseFloat(mbMatch[3]) || 595.28;
      heightPt = parseFloat(mbMatch[4]) || 841.89;
    }

    const streamContent = streams[idx] || '';
    const items: PositionedTextItem[] = [];
    const btBlocks = streamContent.match(/BT[\s\S]*?ET/g) || [];

    for (const block of btBlocks) {
      let fontSize = 11;
      let isBold = false;
      const tfMatch = block.match(/\/(F\d+|\w+)\s+([\d.]+)\s+Tf/);
      if (tfMatch) {
        isBold = tfMatch[1] === 'F2' || /bold/i.test(tfMatch[1]);
        fontSize = parseFloat(tfMatch[2]) || 11;
      }

      let x = 48;
      let yPdf = heightPt - 72;
      const tmMatch = block.match(
        /([\d.-]+)\s+([\d.-]+)\s+([\d.-]+)\s+([\d.-]+)\s+([\d.-]+)\s+([\d.-]+)\s+Tm/
      );
      if (tmMatch) {
        x = parseFloat(tmMatch[5]) || 48;
        yPdf = parseFloat(tmMatch[6]) || heightPt - 72;
      } else {
        const tdMatch = block.match(/([\d.-]+)\s+([\d.-]+)\s+T[dD]/);
        if (tdMatch) {
          x = parseFloat(tdMatch[1]) || 48;
          yPdf = parseFloat(tdMatch[2]) || heightPt - 72;
        }
      }

      const tjMatches = block.match(/\((?:\\.|[^\\)])*\)\s*Tj/g) || [];
      const textParts = tjMatches.map((tj) =>
        tj
          .replace(/\)\s*Tj$/, '')
          .slice(1)
          .replace(/\\([0-7]{3})/g, (_, oct) => String.fromCharCode(parseInt(oct, 8)))
          .replace(/\\\(/g, '(')
          .replace(/\\\)/g, ')')
          .replace(/\\\\/g, '\\')
      );

      const fullText = textParts.join(' ').trim();
      if (fullText) {
        const yTop = Math.max(0, Math.round((heightPt - yPdf) * 10) / 10);
        items.push({
          text: fullText,
          x: Math.round(x * 10) / 10,
          y: yTop,
          width: Math.max(14, fullText.length * fontSize * 0.52),
          fontSize,
          fontName: isBold ? 'Helvetica-Bold' : 'Helvetica',
          isBold
        });
      }
    }

    descriptors.push({
      pageNumber: idx + 1,
      widthPt,
      heightPt,
      selected: true,
      rotation: 0,
      rows: clusterPositionedItemsIntoRows(items, yTolerance)
    });
  }

  return descriptors;
}


/**
 * Aligns reconstructed rows into vertical spreadsheet columns using X-Anchor Column Bucketing.
 */
export function alignRowsIntoColumns(
  rows: ReconstructedRow[],
  xColumnTolerance: number = 18
): string[][] {
  if (!rows || rows.length === 0) return [];

  const xAnchors: number[] = [];
  for (const r of rows) {
    for (const cell of r.cells) {
      const matchAnchor = xAnchors.find((ax) => Math.abs(ax - cell.x) <= xColumnTolerance);
      if (matchAnchor === undefined) {
        xAnchors.push(cell.x);
        xAnchors.sort((a, b) => a - b);
      }
    }
  }

  if (xAnchors.length === 0) return [];

  const rawMatrix = rows.map((r) => {
    const alignedRow = new Array<string>(xAnchors.length).fill('');
    for (const cell of r.cells) {
      let bestColIdx = 0;
      let minDistance = Infinity;
      xAnchors.forEach((anchorX, idx) => {
        const dist = Math.abs(anchorX - cell.x);
        if (dist < minDistance) {
          minDistance = dist;
          bestColIdx = idx;
        }
      });
      alignedRow[bestColIdx] = alignedRow[bestColIdx]
        ? `${alignedRow[bestColIdx]} ${cell.text}`
        : cell.text;
    }
    return alignedRow;
  });

  // Drop columns that are completely empty across all rows
  const nonEmptyColIndices: number[] = [];
  for (let col = 0; col < xAnchors.length; col++) {
    if (rawMatrix.some((row) => row[col] && row[col].trim().length > 0)) {
      nonEmptyColIndices.push(col);
    }
  }
  if (nonEmptyColIndices.length === xAnchors.length) {
    return rawMatrix;
  }
  return rawMatrix.map((row) => nonEmptyColIndices.map((col) => row[col]));
}

/**
 * Converts PDF page rows into an Excel (.xlsx) or CSV Blob and returns a live preview grid.
 */
export async function convertPdfPagesToExcelBlob(
  pagesRows: ReconstructedRow[][],
  options: Partial<PdfToExcelOptions> = {}
): Promise<{
  blob: Blob;
  previewGrid: string[][];
  totalRowsCount: number;
  detectedColumnsCount: number;
  sheetNames: string[];
}> {
  const {
    mergeIntoSingleSheet = true,
    outputFormat = 'xlsx',
    xColumnTolerance = 18
  } = options;

  const sheetsToWrite: SpreadsheetSheetInput[] = [];
  let firstSheetPreview: string[][] = [];
  let totalRowsCount = 0;
  let detectedColumnsCount = 0;
  const sheetNames: string[] = [];

  if (mergeIntoSingleSheet || outputFormat === 'csv') {
    const allRows = pagesRows.flat();
    const matrix = alignRowsIntoColumns(allRows, xColumnTolerance);
    firstSheetPreview = matrix.slice(0, 50);
    totalRowsCount = matrix.length;
    detectedColumnsCount = matrix.reduce((max, r) => Math.max(max, r.length), 0);

    const sName = 'Extracted_Data';
    sheetsToWrite.push({ sheetName: sName, rows: matrix });
    sheetNames.push(sName);

    if (outputFormat === 'csv') {
      const csvString = matrixToCsvString(matrix);
      return {
        blob: new Blob(['\ufeff', csvString], { type: 'text/csv;charset=utf-8' }),
        previewGrid: firstSheetPreview,
        totalRowsCount,
        detectedColumnsCount,
        sheetNames
      };
    }
  } else {
    pagesRows.forEach((pageRows, pageIdx) => {
      const matrix = alignRowsIntoColumns(pageRows, xColumnTolerance);
      if (pageIdx === 0) {
        firstSheetPreview = matrix.slice(0, 50);
      }
      totalRowsCount += matrix.length;
      detectedColumnsCount = Math.max(
        detectedColumnsCount,
        matrix.reduce((max, r) => Math.max(max, r.length), 0)
      );
      const sName = `Page_${pageIdx + 1}`;
      sheetsToWrite.push({ sheetName: sName, rows: matrix });
      sheetNames.push(sName);
    });
  }

  const excelBytes = await writeXlsxBuffer(sheetsToWrite);
  const excelCopy = new Uint8Array(excelBytes.byteLength);
  excelCopy.set(excelBytes);
  return {
    blob: new Blob([excelCopy], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    }),
    previewGrid: firstSheetPreview,
    totalRowsCount,
    detectedColumnsCount,
    sheetNames
  };
}

// ══════════════════════════════════════════════════════════════════════════════
// 3. PDF → WORD (.DOCX) DUAL RECONSTRUCTION ENGINE (OPENXML VIA JSZIP)
// ══════════════════════════════════════════════════════════════════════════════

function escapeOpenXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Converts reconstructed PDF page rows into a genuine Microsoft Word OpenXML (.docx) Blob.
 * Supports:
 * - 'editable' mode: Reconstructs native H1/H2/H3 headings, paragraphs, and multi-column <w:tbl> tables.
 * - 'hybrid' mode: Embeds high-fidelity page snapshots alongside selectable text blocks.
 */
export async function convertPdfRowsToWordDocxBlob(
  pagesRows: ReconstructedRow[][],
  options: Partial<PdfToWordOptions> = {},
  pageImagesDataUrls?: string[]
): Promise<{
  blob: Blob;
  headingsDetected: number;
  tablesReconstructed: number;
  paragraphsCount: number;
}> {
  const {
    mode = 'editable',
    detectHeadings = true,
    reconstructTables = true,
    preservePageBreaks = true
  } = options;

  let headingsDetected = 0;
  let tablesReconstructed = 0;
  let paragraphsCount = 0;

  const bodyXmlParts: string[] = [];
  const mediaFiles: { fileName: string; bytes: Uint8Array; rId: string }[] = [];

  const dataUrlToBytes = (dataUrl: string): Uint8Array | null => {
    const base64Idx = dataUrl.indexOf(';base64,');
    if (base64Idx === -1) return null;
    const base64 = dataUrl.slice(base64Idx + 8);
    if (typeof Buffer !== 'undefined') {
      return new Uint8Array(Buffer.from(base64, 'base64'));
    }
    const bin = atob(base64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  };

  pagesRows.forEach((rows, pageIdx) => {
    // If Hybrid mode and a rendered page image exists, embed the visual reference image
    if (mode === 'hybrid' && pageImagesDataUrls && pageImagesDataUrls[pageIdx]) {
      const imgBytes = dataUrlToBytes(pageImagesDataUrls[pageIdx]);
      if (imgBytes) {
        const rId = `rIdImg${pageIdx + 1}`;
        const fileName = `page_${pageIdx + 1}.jpg`;
        mediaFiles.push({ fileName, bytes: imgBytes, rId });
        bodyXmlParts.push(
          `<w:p><w:pPr><w:spacing w:before="80" w:after="120"/></w:pPr><w:r><w:t xml:space="preserve">[Visual Page Layer ${pageIdx + 1}]</w:t></w:r></w:p>`
        );
      }
    }

    const avgFontSize =
      rows.reduce((acc, r) => acc + r.maxFontSize, 0) / Math.max(1, rows.length);

    // Group consecutive tabular rows into a single unified <w:tbl>
    let rowIdx = 0;
    while (rowIdx < rows.length) {
      const row = rows[rowIdx];
      const isTabularRow =
        reconstructTables &&
        row.cells.length >= 2 &&
        row.cells.some(
          (c, i) => i > 0 && c.x - (row.cells[i - 1].x + row.cells[i - 1].width) > 22
        );

      if (isTabularRow) {
        const tableRowsGroup: ReconstructedRow[] = [row];
        rowIdx++;
        while (rowIdx < rows.length) {
          const nextRow = rows[rowIdx];
          const nextIsTabular =
            nextRow.cells.length >= 2 &&
            nextRow.cells.some(
              (c, i) => i > 0 && c.x - (nextRow.cells[i - 1].x + nextRow.cells[i - 1].width) > 22
            );
          if (nextIsTabular) {
            tableRowsGroup.push(nextRow);
            rowIdx++;
          } else {
            break;
          }
        }

        const alignedMatrix = alignRowsIntoColumns(tableRowsGroup, 18);
        tablesReconstructed++;

        const trXml = alignedMatrix
          .map((cells, rIndex) => {
            const isHeader = rIndex === 0;
            const tcXml = cells
              .map((cellText) => {
                const shading = isHeader
                  ? '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>'
                  : '';
                const runPr = isHeader
                  ? '<w:rPr><w:b/><w:sz w:val="20"/><w:color w:val="0F172A"/></w:rPr>'
                  : '<w:rPr><w:sz w:val="20"/><w:color w:val="334155"/></w:rPr>';
                return (
                  `<w:tc><w:tcPr>${shading}<w:tcMar>` +
                  `<w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/>` +
                  `<w:left w:w="140" w:type="dxa"/><w:right w:w="140" w:type="dxa"/>` +
                  `</w:tcMar></w:tcPr><w:p><w:r>${runPr}<w:t xml:space="preserve">${escapeOpenXml(
                    cellText
                  )}</w:t></w:r></w:p></w:tc>`
                );
              })
              .join('');
            return `<w:tr>${tcXml}</w:tr>`;
          })
          .join('');

        bodyXmlParts.push(
          `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>` +
            `<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>` +
            `<w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>` +
            `<w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>` +
            `<w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>` +
            `<w:insideH w:val="single" w:sz="6" w:space="0" w:color="E2E8F0"/>` +
            `<w:insideV w:val="single" w:sz="6" w:space="0" w:color="E2E8F0"/>` +
            `</w:tblBorders></w:tblPr>${trXml}</w:tbl>`
        );
        continue;
      }

      // Standard Paragraph or Heading
      const lineText = row.cells.map((c) => c.text).join(' ');
      const isHeading1 = detectHeadings && row.maxFontSize >= avgFontSize * 1.42;
      const isHeading2 =
        detectHeadings && !isHeading1 && row.maxFontSize >= avgFontSize * 1.18;
      const isBoldRun =
        isHeading1 || isHeading2 || row.cells.some((c) => c.isBold);
      const isItalicRun = row.cells.some((c) => c.isItalic);

      if (isHeading1 || isHeading2) {
        headingsDetected++;
      } else {
        paragraphsCount++;
      }

      const halfPtSize = Math.max(18, Math.min(48, Math.round(row.maxFontSize * 2)));
      const pStyleXml = isHeading1
        ? '<w:pStyle w:val="Heading1"/>'
        : isHeading2
        ? '<w:pStyle w:val="Heading2"/>'
        : '';

      const rPrXml =
        `<w:rPr>` +
        (isBoldRun ? '<w:b/>' : '') +
        (isItalicRun ? '<w:i/>' : '') +
        `<w:sz w:val="${halfPtSize}"/>` +
        `<w:color w:val="${isHeading1 || isHeading2 ? '0F172A' : '1E293B'}"/>` +
        `</w:rPr>`;

      bodyXmlParts.push(
        `<w:p><w:pPr>${pStyleXml}<w:spacing w:before="${
          isHeading1 ? 240 : isHeading2 ? 180 : 60
        }" w:after="140"/></w:pPr><w:r>${rPrXml}<w:t xml:space="preserve">${escapeOpenXml(
          lineText
        )}</w:t></w:r></w:p>`
      );

      rowIdx++;
    }

    if (preservePageBreaks && pageIdx < pagesRows.length - 1) {
      bodyXmlParts.push(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`);
    }
  });

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;

  const docRelsItems = mediaFiles
    .map(
      (m) =>
        `  <Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.fileName}"/>`
    )
    .join('\n');

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${docRelsItems}
</Relationships>`;

  const corePropsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Converted Document</dc:title>
  <dc:creator>ToolsMetrics Document Conversion Studio</dc:creator>
</cp:coreProperties>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyXmlParts.join('\n    ')}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.folder('_rels')?.file('.rels', rootRelsXml);
  zip.folder('docProps')?.file('core.xml', corePropsXml);
  const wordFolder = zip.folder('word');
  wordFolder?.file('document.xml', documentXml);
  wordFolder?.folder('_rels')?.file('document.xml.rels', docRelsXml);

  if (mediaFiles.length > 0) {
    const mediaFolder = wordFolder?.folder('media');
    for (const m of mediaFiles) {
      mediaFolder?.file(m.fileName, m.bytes);
    }
  }

  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  });

  return {
    blob,
    headingsDetected,
    tablesReconstructed,
    paragraphsCount
  };
}

// ══════════════════════════════════════════════════════════════════════════════
// 4. WORD (.DOCX) → PDF ENGINE (OPENXML PARSER + VECTOR PDF SYNTHESIZER)
// ══════════════════════════════════════════════════════════════════════════════

const NAMED_HTML_ENTITIES: Record<string, string> = {
  nbsp: ' ',
  auml: 'ä', Auml: 'Ä', ouml: 'ö', Ouml: 'Ö', uuml: 'ü', Uuml: 'Ü', szlig: 'ß',
  acirc: 'â', Acirc: 'Â', icirc: 'î', Icirc: 'Î', eacute: 'é', Eacute: 'É',
  egrave: 'è', Egrave: 'È', ecirc: 'ê', Ecirc: 'Ê', euml: 'ë', Euml: 'Ë',
  agrave: 'à', Agrave: 'À', aacute: 'á', Aacute: 'Á', iacute: 'í', Iacute: 'Í',
  oacute: 'ó', Oacute: 'Ó', uacute: 'ú', Uacute: 'Ú', ugrave: 'ù', Ugrave: 'Ù',
  ucirc: 'û', Ucirc: 'Û', ntilde: 'ñ', Ntilde: 'Ñ', ccedil: 'ç', Ccedil: 'Ç',
  atilde: 'ã', Atilde: 'Ã', otilde: 'õ', Otilde: 'Õ', oslash: 'ø', Oslash: 'Ø',
  aring: 'å', Aring: 'Å', aelig: 'æ', AElig: 'Æ', oelig: 'œ', OElig: 'Œ',
  mdash: '—', ndash: '–', bull: '•', hellip: '…', euro: '€', copy: '©', reg: '®',
  trade: '™', laquo: '«', raquo: '»', bdquo: '„', ldquo: '“', rdquo: '”',
  lsquo: '‘', rsquo: '’', iquest: '¿', iexcl: '¡', deg: '°', plusmn: '±',
  times: '×', divide: '÷', sect: '§'
};

export function unescapeXmlEntities(str: string): string {
  return String(str ?? '')
    .replace(/&#(\d+);/g, (_, dec) => {
      const code = parseInt(dec, 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _;
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _;
    })
    .replace(/&([a-zA-Z]+);/g, (full, name) => {
      if (name === 'lt') return '<';
      if (name === 'gt') return '>';
      if (name === 'quot') return '"';
      if (name === 'apos') return "'";
      if (name === 'amp') return '&';
      return NAMED_HTML_ENTITIES[name] ?? full;
    });
}

/**
 * Unpacks a `.docx` file in memory and extracts structured blocks (headings, paragraphs, lists, tables).
 */
export async function parseDocxArchive(
  docxBytes: ArrayBuffer | Uint8Array
): Promise<ParsedWordBlock[]> {
  const zip = await JSZip.loadAsync(docxBytes);
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error('Invalid .docx archive: missing word/document.xml');
  }
  const xml = await docFile.async('string');
  const blocks: ParsedWordBlock[] = [];

  // Match top-level tables <w:tbl>...</w:tbl> or paragraphs <w:p ...>...</w:p>
  const tokenRegex = /<w:tbl[\s>][\s\S]*?<\/w:tbl>|<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;
  const matches = xml.match(tokenRegex) || [];

  for (const token of matches) {
    if (token.startsWith('<w:tbl')) {
      const trMatches = token.match(/<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/g) || [];
      const tableRows: string[][] = [];
      for (const tr of trMatches) {
        const tcMatches = tr.match(/<w:tc(?:\s[^>]*)?>[\s\S]*?<\/w:tc>/g) || [];
        const cells = tcMatches.map((tc) => {
          const tMatches = tc.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g) || [];
          return tMatches
            .map((tTag) => unescapeXmlEntities(tTag.replace(/<\/?w:t[^>]*>/g, '')))
            .join('')
            .trim();
        });
        if (cells.length > 0) tableRows.push(cells);
      }
      if (tableRows.length > 0) {
        blocks.push({ type: 'table', rows: tableRows });
      }
    } else {
      const textParts = token.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g) || [];
      const text = textParts
        .map((tTag) => unescapeXmlEntities(tTag.replace(/<\/?w:t[^>]*>/g, '')))
        .join('')
        .replace(/^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*/i, '$1: ')
        .trim();

      if (!text) continue;

      const isH1 =
        /w:val="Heading1"/i.test(token) || /w:sz w:val="(?:3[2-9]|4\d)"/.test(token);
      const isH2 =
        !isH1 &&
        (/w:val="Heading2"/i.test(token) || /w:sz w:val="(?:2[6-9]|30)"/.test(token));
      const isH3 =
        !isH1 && !isH2 && (/w:val="Heading3"/i.test(token) || /w:sz w:val="24"/.test(token));
      const isList = /<w:numPr>/.test(token) || /^[•\-*]\s+/.test(text);
      const isBold = /<w:b(?:\s|\/|>)/.test(token);
      const isItalic = /<w:i(?:\s|\/|>)/.test(token);

      if (isH1) {
        blocks.push({ type: 'heading1', text, isBold: true });
      } else if (isH2) {
        blocks.push({ type: 'heading2', text, isBold: true });
      } else if (isH3) {
        blocks.push({ type: 'heading3', text, isBold: true });
      } else if (isList) {
        blocks.push({
          type: 'list-item',
          text: text.replace(/^[•\-*]\s+/, ''),
          isBold,
          isItalic
        });
      } else {
        blocks.push({ type: 'paragraph', text, isBold, isItalic });
      }
    }
  }

  return blocks;
}

/**
 * Pure PDF 1.4 Vector Document Builder (zero external font network fetches, works identically in
 * browser and Node.js, supports multi-page vector text, shaded rectangles, tables, and embedded JPEGs).
 */
export class CleanPdfSynthesizer {
  pages: {
    width: number;
    height: number;
    commands: string[];
    images: { name: string; bytes: Uint8Array; width: number; height: number }[];
  }[] = [];

  addPage(width: number = 595.28, height: number = 841.89) {
    const page = { width, height, commands: [] as string[], images: [] as any[] };
    this.pages.push(page);
    return this.pages.length - 1;
  }

  static sanitizePdfText(str: string): string {
    // Map extended Latin characters not in ISO-8859-1 (such as Romanian ă, ș, ț) and typography symbols
    const map: Record<string, string> = {
      'ă': 'a', 'Ă': 'A', 'ș': 's', 'Ș': 'S', 'ț': 't', 'Ț': 'T',
      'ş': 's', 'Ş': 'S', 'ţ': 't', 'Ţ': 'T',
      '—': '-', '–': '-', '“': '"', '”': '"', '„': '"', '‘': "'", '’': "'",
      '•': '-', '…': '...', '€': 'EUR'
    };
    const normalized = String(str ?? '').replace(
      /[ăĂșȘțȚşŞţŢ—–“”„‘’•…€]/g,
      (ch) => map[ch] || ch
    );

    // Encode WinAnsi characters (0xA0..0xFF: ä, ö, ü, Ä, Ö, Ü, ß, â, î, é, è, ê, ñ, ç, etc.)
    // as 3-digit PDF octal escapes (\ddd) so UTF-8 TextEncoder never produces 2-byte Mojibake (e.g. Ã¤)!
    let out = '';
    for (let i = 0; i < normalized.length; i++) {
      const code = normalized.charCodeAt(i);
      if (code === 0x5c) {
        out += '\\\\';
      } else if (code === 0x28) {
        out += '\\(';
      } else if (code === 0x29) {
        out += '\\)';
      } else if (code >= 0x20 && code <= 0x7e) {
        out += normalized[i];
      } else if (code >= 0xa0 && code <= 0xff) {
        out += '\\' + code.toString(8).padStart(3, '0');
      }
    }
    return out;
  }

  drawRect(
    pageIdx: number,
    x: number,
    yBottom: number,
    w: number,
    h: number,
    options: {
      fillRgb?: [number, number, number];
      strokeRgb?: [number, number, number];
      lineWidth?: number;
    }
  ) {
    const p = this.pages[pageIdx];
    if (!p) return;
    const cmds: string[] = ['q'];
    if (options.lineWidth !== undefined) {
      cmds.push(`${options.lineWidth.toFixed(2)} w`);
    }
    if (options.fillRgb) {
      cmds.push(
        `${options.fillRgb[0].toFixed(3)} ${options.fillRgb[1].toFixed(3)} ${options.fillRgb[2].toFixed(3)} rg`
      );
    }
    if (options.strokeRgb) {
      cmds.push(
        `${options.strokeRgb[0].toFixed(3)} ${options.strokeRgb[1].toFixed(3)} ${options.strokeRgb[2].toFixed(3)} RG`
      );
    }
    const op =
      options.fillRgb && options.strokeRgb
        ? 'B'
        : options.fillRgb
        ? 'f'
        : 'S';
    cmds.push(`${x.toFixed(2)} ${yBottom.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re ${op}`);
    cmds.push('Q');
    p.commands.push(cmds.join('\n'));
  }

  drawText(
    pageIdx: number,
    text: string,
    x: number,
    yBaseline: number,
    options: {
      fontSize?: number;
      bold?: boolean;
      colorRgb?: [number, number, number];
    } = {}
  ) {
    const p = this.pages[pageIdx];
    if (!p) return;
    const fontSize = options.fontSize || 10;
    const fontRef = options.bold ? '/F2' : '/F1';
    const [r, g, b] = options.colorRgb || [0.1, 0.12, 0.16];
    const safeText = CleanPdfSynthesizer.sanitizePdfText(text);
    p.commands.push(
      `BT\n${fontRef} ${fontSize.toFixed(2)} Tf\n${r.toFixed(3)} ${g.toFixed(3)} ${b.toFixed(3)} rg\n1 0 0 1 ${x.toFixed(2)} ${yBaseline.toFixed(2)} Tm\n(${safeText}) Tj\nET`
    );
  }

  drawJpeg(
    pageIdx: number,
    jpegBytes: Uint8Array,
    imgPixelWidth: number,
    imgPixelHeight: number,
    x: number,
    yBottom: number,
    drawW: number,
    drawH: number
  ) {
    const p = this.pages[pageIdx];
    if (!p) return;
    const imgName = `Im${p.images.length + 1}`;
    p.images.push({
      name: imgName,
      bytes: jpegBytes,
      width: Math.max(1, Math.round(imgPixelWidth)),
      height: Math.max(1, Math.round(imgPixelHeight))
    });
    p.commands.push(
      `q\n${drawW.toFixed(2)} 0 0 ${drawH.toFixed(2)} ${x.toFixed(2)} ${yBottom.toFixed(2)} cm\n/${imgName} Do\nQ`
    );
  }

  toUint8Array(): Uint8Array {
    const encoder = new TextEncoder();
    const chunks: Uint8Array[] = [];
    const offsets: number[] = [0]; // 1-based object offsets
    let currentByteOffset = 0;

    const pushString = (s: string) => {
      const bytes = encoder.encode(s);
      chunks.push(bytes);
      currentByteOffset += bytes.length;
    };

    const pushBytes = (b: Uint8Array) => {
      chunks.push(b);
      currentByteOffset += b.length;
    };

    // Object ID allocation:
    // 1: Catalog
    // 2: Pages
    // 3: Font F1 (Helvetica)
    // 4: Font F2 (Helvetica-Bold)
    let nextObjId = 5;
    const pageMeta = this.pages.map((p) => {
      const pageObjId = nextObjId++;
      const contentObjId = nextObjId++;
      const imgObjIds = p.images.map(() => nextObjId++);
      return { pageObjId, contentObjId, imgObjIds, page: p };
    });

    pushString('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n');

    // 1: Catalog
    offsets[1] = currentByteOffset;
    pushString('1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');

    // 2: Pages
    offsets[2] = currentByteOffset;
    const kidsRefs = pageMeta.map((m) => `${m.pageObjId} 0 R`).join(' ');
    pushString(
      `2 0 obj\n<< /Type /Pages /Kids [ ${kidsRefs} ] /Count ${pageMeta.length} >>\nendobj\n`
    );

    // 3: Font F1
    offsets[3] = currentByteOffset;
    pushString(
      '3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n'
    );

    // 4: Font F2
    offsets[4] = currentByteOffset;
    pushString(
      '4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>\nendobj\n'
    );

    for (const meta of pageMeta) {
      const { pageObjId, contentObjId, imgObjIds, page } = meta;

      // XObject dictionary for page images
      let xObjDict = '';
      if (page.images.length > 0) {
        const entries = page.images
          .map((img, i) => `/${img.name} ${imgObjIds[i]} 0 R`)
          .join(' ');
        xObjDict = ` /XObject << ${entries} >>`;
      }

      offsets[pageObjId] = currentByteOffset;
      pushString(
        `${pageObjId} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [ 0 0 ${page.width.toFixed(
          2
        )} ${page.height.toFixed(
          2
        )} ] /Resources << /Font << /F1 3 0 R /F2 4 0 R >>${xObjDict} >> /Contents ${contentObjId} 0 R >>\nendobj\n`
      );

      const streamStr = page.commands.join('\n');
      const streamBytes = encoder.encode(streamStr);
      offsets[contentObjId] = currentByteOffset;
      pushString(`${contentObjId} 0 obj\n<< /Length ${streamBytes.length} >>\nstream\n`);
      pushBytes(streamBytes);
      pushString('\nendstream\nendobj\n');

      page.images.forEach((img, idx) => {
        const imgObjId = imgObjIds[idx];
        offsets[imgObjId] = currentByteOffset;
        pushString(
          `${imgObjId} 0 obj\n<< /Type /XObject /Subtype /Image /Width ${img.width} /Height ${img.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${img.bytes.length} >>\nstream\n`
        );
        pushBytes(img.bytes);
        pushString('\nendstream\nendobj\n');
      });
    }

    const totalObjects = nextObjId;
    const xrefOffset = currentByteOffset;
    pushString(`xref\n0 ${totalObjects}\n0000000000 65535 f \n`);
    for (let id = 1; id < totalObjects; id++) {
      const offStr = String(offsets[id] || 0).padStart(10, '0');
      pushString(`${offStr} 00000 n \n`);
    }
    pushString(
      `trailer\n<< /Size ${totalObjects} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`
    );

    const totalLength = chunks.reduce((acc, c) => acc + c.length, 0);
    const result = new Uint8Array(totalLength);
    let pos = 0;
    for (const c of chunks) {
      result.set(c, pos);
      pos += c.length;
    }
    return result;
  }
}

/**
 * Wraps long text into lines that fit within `maxWidthPt` at `fontSize`.
 */
function wrapTextLines(text: string, maxWidthPt: number, fontSize: number): string[] {
  const maxCharsPerLine = Math.max(12, Math.floor(maxWidthPt / (fontSize * 0.52)));
  const words = String(text ?? '').split(/\s+/).filter(Boolean);
  if (words.length === 0) return [''];

  const lines: string[] = [];
  let current = words[0];
  for (let i = 1; i < words.length; i++) {
    const candidate = `${current} ${words[i]}`;
    if (candidate.length <= maxCharsPerLine) {
      current = candidate;
    } else {
      lines.push(current);
      current = words[i];
    }
  }
  lines.push(current);
  return lines;
}

/**
 * Converts parsed Word blocks into a print-perfect A4 or US Letter vector PDF.
 */
export function convertWordBlocksToPdfBytes(
  blocks: ParsedWordBlock[],
  pageSize: 'A4' | 'LETTER' = 'A4'
): { pdfBytes: Uint8Array; pageCount: number } {
  const pageWidth = pageSize === 'A4' ? 595.28 : 612;
  const pageHeight = pageSize === 'A4' ? 841.89 : 792;
  const margin = 48;
  const usableWidth = pageWidth - margin * 2;

  const pdf = new CleanPdfSynthesizer();
  let pageIdx = pdf.addPage(pageWidth, pageHeight);
  let currentY = pageHeight - margin;

  const ensureSpace = (neededHeight: number) => {
    if (currentY - neededHeight < margin) {
      pageIdx = pdf.addPage(pageWidth, pageHeight);
      currentY = pageHeight - margin;
    }
  };

  for (const block of blocks) {
    if (block.type === 'table' && block.rows && block.rows.length > 0) {
      const colCount = Math.max(...block.rows.map((r) => r.length), 1);
      const colWidth = usableWidth / colCount;
      const rowHeight = 20;

      block.rows.forEach((row, rIdx) => {
        ensureSpace(rowHeight + 4);
        const isHeader = rIdx === 0;
        if (isHeader) {
          pdf.drawRect(pageIdx, margin, currentY - rowHeight, usableWidth, rowHeight, {
            fillRgb: [0.93, 0.95, 0.98]
          });
        }
        row.forEach((cellText, cIdx) => {
          const x = margin + cIdx * colWidth;
          pdf.drawRect(pageIdx, x, currentY - rowHeight, colWidth, rowHeight, {
            strokeRgb: [0.8, 0.84, 0.88],
            lineWidth: 0.5
          });
          const maxChars = Math.max(4, Math.floor((colWidth - 10) / 5.2));
          const truncated = String(cellText ?? '').slice(0, maxChars);
          pdf.drawText(pageIdx, truncated, x + 5, currentY - rowHeight + 6, {
            fontSize: 9.5,
            bold: isHeader,
            colorRgb: [0.1, 0.14, 0.2]
          });
        });
        currentY -= rowHeight;
      });
      currentY -= 10;
      continue;
    }

    const fontSize =
      block.type === 'heading1'
        ? 18
        : block.type === 'heading2'
        ? 14
        : block.type === 'heading3'
        ? 12
        : 10.5;
    const lineHeight = fontSize * 1.45;
    const prefix = block.type === 'list-item' ? '-  ' : '';
    const indent = block.type === 'list-item' ? 14 : 0;
    const lines = wrapTextLines(prefix + (block.text || ''), usableWidth - indent, fontSize);

    if (block.type.startsWith('heading')) {
      currentY -= 6;
    }

    for (const line of lines) {
      ensureSpace(lineHeight);
      pdf.drawText(pageIdx, line, margin + indent, currentY - fontSize, {
        fontSize,
        bold: Boolean(block.isBold || block.type.startsWith('heading')),
        colorRgb: block.type.startsWith('heading') ? [0.06, 0.09, 0.16] : [0.18, 0.22, 0.28]
      });
      currentY -= lineHeight;
    }
    currentY -= 6;
  }

  const pdfBytes = pdf.toUint8Array();
  return { pdfBytes, pageCount: pageIdx + 1 };
}

// ══════════════════════════════════════════════════════════════════════════════
// 5. EXCEL (.XLSX / .CSV) → PDF ENGINE WITH "AUTO-FIT ALL COLUMNS ON 1 PAGE WIDE"
// ══════════════════════════════════════════════════════════════════════════════

export interface ParsedExcelSheet {
  sheetName: string;
  rows: string[][];
}

/**
 * Parses an Excel (.xlsx) or CSV ArrayBuffer into sheets of string matrices.
 */
export async function parseExcelWorkbook(buffer: ArrayBuffer | Uint8Array): Promise<ParsedExcelSheet[]> {
  const parsed = await parseXlsxOrCsvBuffer(buffer);
  return parsed.map((sheet) => ({
    sheetName: sheet.sheetName,
    rows: sheet.rows
      .filter((r) => Array.isArray(r) && r.some((cell) => String(cell ?? '').trim().length > 0))
      .map((r) => r.map((cell) => String(cell ?? '').trim())),
  })).filter((s) => s.rows.length > 0);
}

/**
 * Converts parsed Excel sheets into a vector PDF with the Anti-Cut-Off Shield:
 * - "Smart Fit All Columns on 1 Page Wide" scales column widths proportionally
 * - Auto-switches to Landscape when a sheet has > 5 columns
 * - Repeats the header row at the top of every page
 */
export function convertExcelSheetsToPdfBytes(
  sheets: ParsedExcelSheet[],
  options: ExcelToPdfOptions
): {
  pdfBytes: Uint8Array;
  pageCount: number;
  usedLandscape: boolean;
  scaleFactorApplied: number;
} {
  const pdf = new CleanPdfSynthesizer();
  let totalPages = 0;
  let usedLandscape = false;
  let lastScaleFactor = 1;

  for (const { sheetName, rows } of sheets) {
    if (rows.length === 0) continue;
    const colCount = Math.max(...rows.map((r) => r.length), 1);

    const isLandscape =
      options.orientation === 'landscape' ||
      (options.orientation === 'auto' && colCount > 5);
    if (isLandscape) usedLandscape = true;

    const baseDims = options.pageSize === 'LETTER' ? [612, 792] : [595.28, 841.89];
    const pageWidth = isLandscape ? baseDims[1] : baseDims[0];
    const pageHeight = isLandscape ? baseDims[0] : baseDims[1];
    const margin = 32;
    const usableWidth = pageWidth - margin * 2;

    // Measure proportional width of each column from longest cell string
    const rawColWidths = new Array<number>(colCount).fill(45);
    rows.slice(0, 200).forEach((row) => {
      row.forEach((cellVal, colIdx) => {
        const strLen = String(cellVal ?? '').length;
        rawColWidths[colIdx] = Math.max(
          rawColWidths[colIdx],
          Math.min(220, strLen * 6.2 + 16)
        );
      });
    });

    const totalRawWidth = rawColWidths.reduce((a, b) => a + b, 0);
    const scaleFactor = options.autoFitColumnsOnOnePage
      ? usableWidth / Math.max(totalRawWidth, 1)
      : Math.min(1, usableWidth / Math.max(totalRawWidth, 1));
    lastScaleFactor = scaleFactor;

    const finalColWidths = rawColWidths.map((w) => w * scaleFactor);
    const fontSize = Math.max(6.5, Math.min(10, 9.5 * scaleFactor));
    const rowHeight = fontSize + 10;

    let pageIdx = pdf.addPage(pageWidth, pageHeight);
    totalPages++;
    let currentY = pageHeight - margin;

    // Draw sheet header title
    pdf.drawText(pageIdx, `Sheet: ${sheetName}`, margin, currentY - 11, {
      fontSize: 11,
      bold: true,
      colorRgb: [0.06, 0.45, 0.32]
    });
    currentY -= 20;

    const drawTableRow = (rowCells: string[], isHeader: boolean) => {
      let currentX = margin;
      if (isHeader) {
        pdf.drawRect(pageIdx, margin, currentY - rowHeight, usableWidth, rowHeight, {
          fillRgb: [0.93, 0.95, 0.98]
        });
      }

      for (let colIdx = 0; colIdx < colCount; colIdx++) {
        const cellText = rowCells[colIdx] ?? '';
        const w = finalColWidths[colIdx] || 50;
        const maxChars = Math.max(3, Math.floor((w - 8) / (fontSize * 0.55)));
        const cleanStr = String(cellText)
          .replace(/[\r\n]+/g, ' ')
          .slice(0, maxChars);

        pdf.drawRect(pageIdx, currentX, currentY - rowHeight, w, rowHeight, {
          strokeRgb: [0.82, 0.85, 0.89],
          lineWidth: 0.5
        });

        pdf.drawText(pageIdx, cleanStr, currentX + 4, currentY - rowHeight + 4, {
          fontSize,
          bold: isHeader,
          colorRgb: [0.1, 0.12, 0.16]
        });

        currentX += w;
      }

      currentY -= rowHeight;
    };

    const headerRow = rows[0].map(String);
    rows.forEach((row, rowIdx) => {
      if (currentY - rowHeight < margin) {
        pageIdx = pdf.addPage(pageWidth, pageHeight);
        totalPages++;
        currentY = pageHeight - margin;
        if (options.repeatHeaderOnEveryPage && rowIdx > 0) {
          drawTableRow(headerRow, true);
        }
      }
      drawTableRow(row.map(String), rowIdx === 0);
    });
  }

  if (totalPages === 0) {
    pdf.addPage();
    totalPages = 1;
  }

  return {
    pdfBytes: pdf.toUint8Array(),
    pageCount: totalPages,
    usedLandscape,
    scaleFactorApplied: Number(lastScaleFactor.toFixed(3))
  };
}

// ══════════════════════════════════════════════════════════════════════════════
// 6. PDF ⇄ POWERPOINT (.PPTX) 16:9 WIDESCREEN SYNTHESIZER & HANDOUT COMPILER
// ══════════════════════════════════════════════════════════════════════════════

/**
 * Synthesizes a genuine OpenXML `.pptx` presentation archive in memory using JSZip.
 * Supports 16:9 Widescreen (9144000 x 5143500 EMU) and 4:3 Standard (9144000 x 6858000 EMU),
 * in either 'editable' (native DrawingML text boxes) or 'crisp' (embedded slide images) mode.
 */
export async function convertPdfPagesToPptxBlob(
  pages: {
    rows: ReconstructedRow[];
    widthPt: number;
    heightPt: number;
    imageDataUrl?: string;
  }[],
  options: PdfToPptOptions = { slideRatio: '16:9', mode: 'editable', dpi: 150 }
): Promise<{ blob: Blob; slideCount: number }> {
  const zip = new JSZip();
  const isWidescreen = options.slideRatio === '16:9';
  const slideWidthEmu = 9144000; // 10 inches
  const slideHeightEmu = isWidescreen ? 5143500 : 6858000; // 5.625 in or 7.5 in

  const slideCount = Math.max(1, pages.length);

  // [Content_Types].xml
  const slideOverrides = Array.from({ length: slideCount }, (_, i) => {
    const n = i + 1;
    return `  <Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
  }).join('\n');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
${slideOverrides}
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

  const sldIdLstXml = Array.from({ length: slideCount }, (_, i) => {
    const n = i + 1;
    return `    <p:sldId id="${255 + n}" r:id="rIdSlide${n}"/>`;
  }).join('\n');

  const presentationXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
${sldIdLstXml}
  </p:sldIdLst>
  <p:sldSz cx="${slideWidthEmu}" cy="${slideHeightEmu}" type="${isWidescreen ? 'screen16x9' : 'screen4x3'}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

  const presRelsItems = Array.from({ length: slideCount }, (_, i) => {
    const n = i + 1;
    return `  <Relationship Id="rIdSlide${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`;
  }).join('\n');

  const presRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${presRelsItems}
</Relationships>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.folder('_rels')?.file('.rels', rootRelsXml);
  const pptFolder = zip.folder('ppt');
  pptFolder?.file('presentation.xml', presentationXml);
  pptFolder?.folder('_rels')?.file('presentation.xml.rels', presRelsXml);

  const slidesFolder = pptFolder?.folder('slides');
  const slidesRelsFolder = slidesFolder?.folder('_rels');
  const mediaFolder = pptFolder?.folder('media');

  for (let i = 0; i < slideCount; i++) {
    const page = pages[i] || { rows: [], widthPt: 595.28, heightPt: 841.89 };
    const slideNum = i + 1;
    const shapesXml: string[] = [];
    let slideRelsContent = '';

    // Embed background image if in 'crisp' mode and imageDataUrl is available
    if (options.mode === 'crisp' && page.imageDataUrl) {
      const base64Idx = page.imageDataUrl.indexOf(';base64,');
      if (base64Idx !== -1) {
        const b64 = page.imageDataUrl.slice(base64Idx + 8);
        const bytes =
          typeof Buffer !== 'undefined'
            ? new Uint8Array(Buffer.from(b64, 'base64'))
            : Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
        const mediaName = `slide_${slideNum}.jpg`;
        mediaFolder?.file(mediaName, bytes);
        slideRelsContent = `  <Relationship Id="rIdPic1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`;

        // Calculate proportional letterbox/pillarbox placement in EMU
        const imgRatio = (page.widthPt || 595.28) / (page.heightPt || 841.89);
        const slideRatio = slideWidthEmu / slideHeightEmu;
        let finalW = slideWidthEmu;
        let finalH = slideHeightEmu;
        if (imgRatio > slideRatio) {
          finalH = Math.round(slideWidthEmu / imgRatio);
        } else {
          finalW = Math.round(slideHeightEmu * imgRatio);
        }
        const offsetX = Math.round((slideWidthEmu - finalW) / 2);
        const offsetY = Math.round((slideHeightEmu - finalH) / 2);

        shapesXml.push(`<p:pic>
          <p:nvPicPr>
            <p:cNvPr id="900" name="SlideRaster_${slideNum}"/>
            <p:cNvPicPr/>
            <p:nvPr/>
          </p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="rIdPic1"/>
            <a:stretch><a:fillRect/></a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm>
              <a:off x="${offsetX}" y="${offsetY}"/>
              <a:ext cx="${finalW}" cy="${finalH}"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
        </p:pic>`);
      }
    }

    // Add editable DrawingML text shapes mapped proportionally to the slide
    if (options.mode === 'editable' || !page.imageDataUrl) {
      const pageW = Math.max(100, page.widthPt || 595.28);
      const pageH = Math.max(100, page.heightPt || 841.89);

      page.rows.forEach((row, rIdx) => {
        const lineText = row.cells.map((c) => c.text).join('   ');
        if (!lineText.trim()) return;

        const firstCell = row.cells[0];
        const xEmu = Math.max(
          360000,
          Math.min(slideWidthEmu - 1200000, Math.round(((firstCell?.x || 48) / pageW) * slideWidthEmu))
        );
        const yEmu = Math.max(
          240000,
          Math.min(slideHeightEmu - 400000, Math.round((row.y / pageH) * slideHeightEmu))
        );
        const cxEmu = Math.max(1800000, slideWidthEmu - xEmu - 360000);
        const cyEmu = 380000;
        const fontHundredthsPt = Math.max(1000, Math.min(3600, Math.round(row.maxFontSize * 100)));
        const isBold = rIdx === 0 || row.maxFontSize >= 14 ? ' b="1"' : '';

        shapesXml.push(`<p:sp>
          <p:nvSpPr>
            <p:cNvPr id="${rIdx + 2}" name="TextBox_${rIdx + 1}"/>
            <p:cNvSpPr txBox="1"/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="${xEmu}" y="${yEmu}"/>
              <a:ext cx="${cxEmu}" cy="${cyEmu}"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
          <p:txBody>
            <a:bodyPr wrap="square"/>
            <a:lstStyle/>
            <a:p>
              <a:r>
                <a:rPr lang="en-US" sz="${fontHundredthsPt}"${isBold}/>
                <a:t>${escapeOpenXml(lineText)}</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>`);
      });
    }

    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      ${shapesXml.join('\n      ')}
    </p:spTree>
  </p:cSld>
</p:sld>`;

    slidesFolder?.file(`slide${slideNum}.xml`, slideXml);
    slidesRelsFolder?.file(
      `slide${slideNum}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${slideRelsContent}
</Relationships>`
    );
  }

  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  });

  return { blob, slideCount };
}

/**
 * Unpacks a `.pptx` OpenXML archive in memory and extracts slide titles, bullet text shapes, and notes.
 */
export async function parsePptxArchive(
  pptxBytes: ArrayBuffer | Uint8Array
): Promise<ParsedPptSlide[]> {
  const zip = await JSZip.loadAsync(pptxBytes);
  const slideFiles = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/i.test(f))
    .sort((a, b) => {
      const na = parseInt(a.match(/\d+/)?.[0] || '0', 10);
      const nb = parseInt(b.match(/\d+/)?.[0] || '0', 10);
      return na - nb;
    });

  const slides: ParsedPptSlide[] = [];

  for (let i = 0; i < slideFiles.length; i++) {
    const slidePath = slideFiles[i];
    const slideNum = i + 1;
    const xml = await zip.file(slidePath)!.async('string');

    const pMatches = xml.match(/<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>/g) || [];
    const lines: string[] = [];
    for (const pBlock of pMatches) {
      const tMatches = pBlock.match(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g) || [];
      const line = tMatches
        .map((tTag) => unescapeXmlEntities(tTag.replace(/<\/?a:t[^>]*>/g, '')))
        .join('')
        .trim();
      if (line) lines.push(line);
    }

    // Check optional speaker notes
    let notes = '';
    const notesFile = zip.file(`ppt/notesSlides/notesSlide${slideNum}.xml`);
    if (notesFile) {
      const notesXml = await notesFile.async('string');
      const nMatches = notesXml.match(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g) || [];
      notes = nMatches
        .map((tTag) => unescapeXmlEntities(tTag.replace(/<\/?a:t[^>]*>/g, '')))
        .join(' ')
        .trim();
    }

    slides.push({
      slideNumber: slideNum,
      title: lines[0] || `Slide ${slideNum}`,
      bullets: lines.slice(1),
      notes
    });
  }

  return slides;
}

/**
 * Compiles parsed PowerPoint slides into a presentation PDF:
 * - 'full-slide': 1 Widescreen 16:9 Slide per PDF page
 * - 'handout-3-up': 3 Slides per A4 Portrait page with ruled note lines on the right!
 */
export function convertPptSlidesToPdfBytes(
  slides: ParsedPptSlide[],
  options: PptToPdfOptions
): { pdfBytes: Uint8Array; pageCount: number } {
  const pdf = new CleanPdfSynthesizer();
  let pageCount = 0;

  if (options.layoutMode === 'handout-3-up') {
    const pageW = 595.28;
    const pageH = 841.89;
    const slidesPerPage = 3;

    for (let i = 0; i < slides.length; i += slidesPerPage) {
      const pageIdx = pdf.addPage(pageW, pageH);
      pageCount++;
      const chunk = slides.slice(i, i + slidesPerPage);

      // Header
      pdf.drawText(pageIdx, 'Presentation Handout — Notes & Review', 36, pageH - 32, {
        fontSize: 11,
        bold: true,
        colorRgb: [0.15, 0.2, 0.3]
      });

      chunk.forEach((slide, slotIdx) => {
        const slotTop = pageH - 60 - slotIdx * 250;
        const thumbW = 240;
        const thumbH = 135; // 16:9 box
        const thumbX = 36;
        const thumbY = slotTop - thumbH;

        // Draw slide frame
        pdf.drawRect(pageIdx, thumbX, thumbY, thumbW, thumbH, {
          fillRgb: [0.98, 0.99, 1.0],
          strokeRgb: [0.2, 0.25, 0.35],
          lineWidth: 1
        });
        // Slide top accent bar
        pdf.drawRect(pageIdx, thumbX, slotTop - 22, thumbW, 22, {
          fillRgb: [0.92, 0.35, 0.05]
        });
        pdf.drawText(
          pageIdx,
          `${slide.slideNumber}. ${slide.title.slice(0, 34)}`,
          thumbX + 8,
          slotTop - 15,
          { fontSize: 8.5, bold: true, colorRgb: [1, 1, 1] }
        );

        slide.bullets.slice(0, 5).forEach((b, bIdx) => {
          pdf.drawText(
            pageIdx,
            `- ${b.slice(0, 40)}`,
            thumbX + 10,
            slotTop - 38 - bIdx * 16,
            { fontSize: 7.5, colorRgb: [0.2, 0.24, 0.3] }
          );
        });

        // Draw ruled notes lines to the right of the slide thumbnail
        const linesX = thumbX + thumbW + 24;
        const linesW = pageW - linesX - 36;
        for (let lineIdx = 0; lineIdx < 6; lineIdx++) {
          const lineY = slotTop - 16 - lineIdx * 22;
          pdf.drawRect(pageIdx, linesX, lineY, linesW, 0.5, {
            strokeRgb: [0.78, 0.82, 0.88],
            lineWidth: 0.5
          });
        }
      });
    }
  } else {
    // Full 16:9 Widescreen slide per page (792 x 445.5 pt)
    const slideW = 792;
    const slideH = 445.5;

    for (const slide of slides) {
      const pageIdx = pdf.addPage(slideW, slideH);
      pageCount++;

      // Executive top banner
      pdf.drawRect(pageIdx, 0, slideH - 64, slideW, 64, {
        fillRgb: [0.06, 0.09, 0.16]
      });
      pdf.drawText(pageIdx, slide.title.slice(0, 68), 42, slideH - 40, {
        fontSize: 18,
        bold: true,
        colorRgb: [1, 1, 1]
      });
      pdf.drawText(pageIdx, `Slide ${slide.slideNumber}`, slideW - 88, slideH - 38, {
        fontSize: 10,
        colorRgb: [0.95, 0.55, 0.2]
      });

      let curY = slideH - 105;
      for (const bullet of slide.bullets.slice(0, 10)) {
        const wrapped = wrapTextLines(`-  ${bullet}`, slideW - 84, 13);
        for (const wLine of wrapped) {
          if (curY < 48) break;
          pdf.drawText(pageIdx, wLine, 48, curY, {
            fontSize: 13,
            colorRgb: [0.15, 0.2, 0.28]
          });
          curY -= 22;
        }
        curY -= 6;
      }

      if (options.includeSpeakerNotes && slide.notes) {
        pdf.drawRect(pageIdx, 36, 16, slideW - 72, 28, {
          fillRgb: [0.96, 0.97, 0.99],
          strokeRgb: [0.85, 0.88, 0.92],
          lineWidth: 0.5
        });
        pdf.drawText(pageIdx, `Notes: ${slide.notes.slice(0, 95)}`, 44, 26, {
          fontSize: 8.5,
          colorRgb: [0.35, 0.4, 0.48]
        });
      }
    }
  }

  if (pageCount === 0) {
    pdf.addPage();
    pageCount = 1;
  }

  return { pdfBytes: pdf.toUint8Array(), pageCount };
}

// ══════════════════════════════════════════════════════════════════════════════
// 7. PDF ⇄ JPG DUAL ASSET EXTRACTOR & VISUAL STORYBOARD COMPOSER
// ══════════════════════════════════════════════════════════════════════════════

/**
 * Scans a raw PDF binary stream for embedded original JPEG streams (SOI 0xFF 0xD8 ... EOI 0xFF 0xD9)
 * so users can extract original embedded photos without re-rasterizing text pages.
 */
export function extractEmbeddedJpegsFromPdfBytes(pdfBytes: Uint8Array): Uint8Array[] {
  const extracted: Uint8Array[] = [];
  const len = pdfBytes.length;
  let i = 0;

  while (i < len - 4) {
    // Look for JPEG SOI marker: FF D8 FF (E0 | E1 | DB | C0 | EE)
    if (
      pdfBytes[i] === 0xff &&
      pdfBytes[i + 1] === 0xd8 &&
      pdfBytes[i + 2] === 0xff &&
      (pdfBytes[i + 3] === 0xe0 ||
        pdfBytes[i + 3] === 0xe1 ||
        pdfBytes[i + 3] === 0xdb ||
        pdfBytes[i + 3] === 0xc0 ||
        pdfBytes[i + 3] === 0xee)
    ) {
      const start = i;
      i += 4;
      let end = -1;
      while (i < len - 1) {
        if (pdfBytes[i] === 0xff && pdfBytes[i + 1] === 0xd9) {
          end = i + 2;
          break;
        }
        i++;
      }
      if (end !== -1 && end - start > 128) {
        extracted.push(pdfBytes.slice(start, end));
        i = end;
        continue;
      }
    }
    i++;
  }

  return extracted;
}

/**
 * Packages an array of JPEG/PNG files into a fast STORE `.zip` archive via JSZip.
 */
export async function packageImagesIntoZipBlob(
  files: { fileName: string; bytes: Uint8Array }[]
): Promise<Blob> {
  const zip = new JSZip();
  for (const f of files) {
    zip.file(f.fileName, f.bytes, { compression: 'STORE' });
  }
  return zip.generateAsync({ type: 'blob', mimeType: 'application/zip' });
}

/**
 * Visual Storyboard Composer: Combines multiple JPG images into a single PDF document
 * with per-image rotation, auto-orientation detection, and configurable margins.
 */
export function convertJpgStoryboardToPdfBytes(
  items: JpgToPdfItem[],
  options: JpgToPdfOptions
): { pdfBytes: Uint8Array; pageCount: number } {
  const pdf = new CleanPdfSynthesizer();
  const marginPt = options.marginPt;

  for (const item of items) {
    const isRotated90or270 =
      item.rotationDegrees === 90 || item.rotationDegrees === 270;
    const effectiveW = isRotated90or270 ? item.height : item.width;
    const effectiveH = isRotated90or270 ? item.width : item.height;

    if (options.pageFormat === 'FIT_IMAGE') {
      const pW = Math.max(72, effectiveW + marginPt * 2);
      const pH = Math.max(72, effectiveH + marginPt * 2);
      const pIdx = pdf.addPage(pW, pH);
      pdf.drawJpeg(
        pIdx,
        item.bytes,
        item.width,
        item.height,
        marginPt,
        marginPt,
        effectiveW,
        effectiveH
      );
      continue;
    }

    const baseDims = options.pageFormat === 'LETTER' ? [612, 792] : [595.28, 841.89];
    const useLandscape =
      options.orientation === 'landscape' ||
      (options.orientation === 'auto' && effectiveW > effectiveH);

    const pageW = useLandscape ? baseDims[1] : baseDims[0];
    const pageH = useLandscape ? baseDims[0] : baseDims[1];
    const pIdx = pdf.addPage(pageW, pageH);

    const availW = Math.max(36, pageW - marginPt * 2);
    const availH = Math.max(36, pageH - marginPt * 2);
    const scale = Math.min(availW / Math.max(1, effectiveW), availH / Math.max(1, effectiveH));
    const drawW = effectiveW * scale;
    const drawH = effectiveH * scale;
    const x = (pageW - drawW) / 2;
    const y = (pageH - drawH) / 2;

    pdf.drawJpeg(pIdx, item.bytes, item.width, item.height, x, y, drawW, drawH);
  }

  if (items.length === 0) {
    pdf.addPage();
  }

  return { pdfBytes: pdf.toUint8Array(), pageCount: Math.max(1, items.length) };
}

// ══════════════════════════════════════════════════════════════════════════════
// 8. HTML → PDF SMART PRINT-SHIELD & VIEWPORT STUDIO
// ══════════════════════════════════════════════════════════════════════════════

/**
 * Injects Smart Print-Shield CSS (`break-inside: avoid` on tables, cards, figures, code blocks,
 * and `break-after: avoid` on headings) into raw HTML so elements are never sliced across pages.
 */
export function injectSmartPrintShieldCss(
  rawHtml: string,
  options: HtmlToPdfOptions
): string {
  const pageSizeCss = `${options.pageSize} ${options.orientation}`;
  const marginCss = `${options.marginMm}mm`;

  const shieldRules = options.printShieldEnabled
    ? `
    /* ToolsMetrics Smart Print-Shield Anti-Slicing Rules */
    table, tr, pre, blockquote, figure, img, .card, .invoice-box, .avoid-break {
      break-inside: avoid !important;
      page-break-inside: avoid !important;
    }
    h1, h2, h3, h4, h5 {
      break-after: avoid !important;
      page-break-after: avoid !important;
    }
    thead {
      display: table-header-group !important;
    }
  `
    : '';

  const bgRules = options.includeBackgrounds
    ? `* { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }`
    : ``;

  const injectedStyle = `<style id="toolsmetrics-print-shield">
    @page {
      size: ${pageSizeCss};
      margin: ${marginCss};
    }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      color: #0f172a;
      line-height: 1.55;
      margin: 0;
      padding: 16px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      margin: 12px 0;
    }
    th, td {
      border: 1px solid #cbd5e1;
      padding: 8px 10px;
      text-align: left;
      font-size: 13px;
    }
    th {
      background-color: #f1f5f9;
      font-weight: 700;
    }
    ${shieldRules}
    ${bgRules}
  </style>`;

  if (/<\/head>/i.test(rawHtml)) {
    return rawHtml.replace(/<\/head>/i, `${injectedStyle}\n</head>`);
  }
  return `<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8" />
  <title>${escapeOpenXml(options.documentTitle || 'Document')}</title>
  ${injectedStyle}
</head>
<body>
${rawHtml}
</body>
</html>`;
}

/**
 * Parses HTML markup into structured blocks and compiles a downloadable vector PDF
 * with optional "Page X of Y" footer pagination.
 */
export function convertHtmlToPdfBytes(
  rawHtml: string,
  options: HtmlToPdfOptions
): { pdfBytes: Uint8Array; pageCount: number; protectedElementsCount: number } {
  const cleanHtml = rawHtml
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '');

  // Count elements protected by Print-Shield
  const protectedMatches =
    cleanHtml.match(/<(?:table|tr|pre|blockquote|figure|img|h1|h2|h3)\b/gi) || [];
  const protectedElementsCount = options.printShieldEnabled ? protectedMatches.length : 0;

  const blocks: ParsedWordBlock[] = [];
  const tokenRegex =
    /<table[\s\S]*?<\/table>|<h1[\s\S]*?<\/h1>|<h2[\s\S]*?<\/h2>|<h3[\s\S]*?<\/h3>|<li[\s\S]*?<\/li>|<p[\s\S]*?<\/p>|<div[^>]*class="[^"]*(?:summary|header|meta)[^"]*"[\s\S]*?<\/div>/gi;

  const stripTags = (s: string) =>
    unescapeXmlEntities(
      s
        .replace(/<br\s*\/?>/gi, ' ')
        .replace(/<[^>]+>/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
    );

  const tokens = cleanHtml.match(tokenRegex) || [];
  if (tokens.length === 0) {
    const plain = stripTags(cleanHtml);
    if (plain) blocks.push({ type: 'paragraph', text: plain });
  } else {
    for (const tok of tokens) {
      if (/^<table/i.test(tok)) {
        const trs = tok.match(/<tr[\s\S]*?<\/tr>/gi) || [];
        const rows: string[][] = [];
        for (const tr of trs) {
          const cells = (tr.match(/<t[hd][\s\S]*?<\/t[hd]>/gi) || []).map(stripTags);
          if (cells.length > 0) rows.push(cells);
        }
        if (rows.length > 0) blocks.push({ type: 'table', rows });
      } else if (/^<h1/i.test(tok)) {
        blocks.push({ type: 'heading1', text: stripTags(tok), isBold: true });
      } else if (/^<h2/i.test(tok)) {
        blocks.push({ type: 'heading2', text: stripTags(tok), isBold: true });
      } else if (/^<h3/i.test(tok)) {
        blocks.push({ type: 'heading3', text: stripTags(tok), isBold: true });
      } else if (/^<li/i.test(tok)) {
        blocks.push({ type: 'list-item', text: stripTags(tok) });
      } else {
        const txt = stripTags(tok);
        if (txt) blocks.push({ type: 'paragraph', text: txt });
      }
    }
  }

  const baseDims = options.pageSize === 'LETTER' ? [612, 792] : [595.28, 841.89];
  const pageW = options.orientation === 'landscape' ? baseDims[1] : baseDims[0];
  const pageH = options.orientation === 'landscape' ? baseDims[0] : baseDims[1];
  const marginPt = Math.max(24, Math.round(options.marginMm * 2.8346));
  const usableW = pageW - marginPt * 2;

  const pdf = new CleanPdfSynthesizer();
  let pageIdx = pdf.addPage(pageW, pageH);
  let currentY = pageH - marginPt;

  const ensureSpace = (needed: number) => {
    if (currentY - needed < marginPt + 24) {
      pageIdx = pdf.addPage(pageW, pageH);
      currentY = pageH - marginPt;
    }
  };

  for (const block of blocks) {
    if (block.type === 'table' && block.rows) {
      const colCount = Math.max(...block.rows.map((r) => r.length), 1);
      const colW = usableW / colCount;
      const rowH = 20;

      // Print-Shield: if entire table is compact and won't fit in remaining space, move table to next page
      const totalTableH = block.rows.length * rowH;
      if (
        options.printShieldEnabled &&
        totalTableH < pageH - marginPt * 2 - 40 &&
        currentY - totalTableH < marginPt + 24
      ) {
        pageIdx = pdf.addPage(pageW, pageH);
        currentY = pageH - marginPt;
      }

      block.rows.forEach((row, rIdx) => {
        ensureSpace(rowH + 4);
        const isHeader = rIdx === 0;
        if (isHeader && options.includeBackgrounds) {
          pdf.drawRect(pageIdx, marginPt, currentY - rowH, usableW, rowH, {
            fillRgb: [0.94, 0.96, 0.98]
          });
        }
        row.forEach((cell, cIdx) => {
          const x = marginPt + cIdx * colW;
          pdf.drawRect(pageIdx, x, currentY - rowH, colW, rowH, {
            strokeRgb: [0.78, 0.82, 0.88],
            lineWidth: 0.5
          });
          const maxChars = Math.max(4, Math.floor((colW - 8) / 5.2));
          pdf.drawText(pageIdx, cell.slice(0, maxChars), x + 4, currentY - rowH + 6, {
            fontSize: 9.5,
            bold: isHeader,
            colorRgb: [0.08, 0.12, 0.18]
          });
        });
        currentY -= rowH;
      });
      currentY -= 10;
    } else {
      const fontSize =
        block.type === 'heading1'
          ? 17
          : block.type === 'heading2'
          ? 13.5
          : block.type === 'heading3'
          ? 11.5
          : 10;
      const lineH = fontSize * 1.45;
      const prefix = block.type === 'list-item' ? '-  ' : '';
      const lines = wrapTextLines(prefix + (block.text || ''), usableW, fontSize);
      for (const l of lines) {
        ensureSpace(lineH);
        pdf.drawText(pageIdx, l, marginPt, currentY - fontSize, {
          fontSize,
          bold: Boolean(block.isBold),
          colorRgb: block.type.startsWith('heading') ? [0.06, 0.09, 0.16] : [0.18, 0.22, 0.28]
        });
        currentY -= lineH;
      }
      currentY -= 6;
    }
  }

  const totalPages = pageIdx + 1;
  if (options.headerFooterPagination) {
    for (let p = 0; p < totalPages; p++) {
      pdf.drawText(
        p,
        `${options.documentTitle || 'Document'}  |  Page ${p + 1} of ${totalPages}`,
        marginPt,
        16,
        { fontSize: 8.5, colorRgb: [0.45, 0.5, 0.58] }
      );
    }
  }

  return {
    pdfBytes: pdf.toUint8Array(),
    pageCount: totalPages,
    protectedElementsCount
  };
}

// ══════════════════════════════════════════════════════════════════════════════
// 9. BUILT-IN SAMPLE GENERATORS FOR INSTANT 1-CLICK DEMO WORKFLOWS
// ══════════════════════════════════════════════════════════════════════════════

/**
 * Generates a realistic 3-page sample PDF (with positioned headings, paragraphs, and financial tables)
 * so users can immediately inspect pages, test X/Y table clustering, and convert without uploading first.
 */
export function buildSamplePdfPages(): PdfPageDescriptor[] {
  const page1Items: PositionedTextItem[] = [
    { text: 'EXECUTIVE FINANCIAL & INFRASTRUCTURE REPORT Q4', x: 48, y: 56, width: 420, fontSize: 18, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Confidential Client-Side Audit — Zero-Trust Document Architecture', x: 48, y: 82, width: 340, fontSize: 11, fontName: 'Helvetica' },
    { text: '1. Quarterly Cloud & Operations Ledger', x: 48, y: 122, width: 260, fontSize: 14, fontName: 'Helvetica-Bold', isBold: true },
    // Table Header
    { text: 'Cost Center', x: 48, y: 155, width: 90, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Department', x: 175, y: 155, width: 95, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Q3 Spend', x: 310, y: 155, width: 70, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Q4 Budget', x: 410, y: 155, width: 70, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Status', x: 505, y: 155, width: 55, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    // Row 1
    { text: 'CC-104', x: 48, y: 178, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: 'Core Platform Eng', x: 175, y: 178, width: 110, fontSize: 10, fontName: 'Helvetica' },
    { text: '$142,800', x: 310, y: 178, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '$138,500', x: 410, y: 178, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: 'VERIFIED', x: 505, y: 178, width: 55, fontSize: 10, fontName: 'Helvetica' },
    // Row 2
    { text: 'CC-208', x: 48, y: 200, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: 'Zero-Trust Security', x: 175, y: 200, width: 110, fontSize: 10, fontName: 'Helvetica' },
    { text: '$84,200', x: 310, y: 200, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '$89,000', x: 410, y: 200, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: 'APPROVED', x: 505, y: 200, width: 55, fontSize: 10, fontName: 'Helvetica' },
    // Row 3
    { text: 'CC-312', x: 48, y: 222, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: 'Data Warehouse Ops', x: 175, y: 222, width: 110, fontSize: 10, fontName: 'Helvetica' },
    { text: '$67,450', x: 310, y: 222, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '$64,000', x: 410, y: 222, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: 'OPTIMIZED', x: 505, y: 222, width: 60, fontSize: 10, fontName: 'Helvetica' },
    // Row 4
    { text: 'CC-419', x: 48, y: 244, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: 'Edge CDN Network', x: 175, y: 244, width: 110, fontSize: 10, fontName: 'Helvetica' },
    { text: '$51,900', x: 310, y: 244, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '$49,200', x: 410, y: 244, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: 'VERIFIED', x: 505, y: 244, width: 55, fontSize: 10, fontName: 'Helvetica' },
    // Summary paragraph
    { text: 'All financial schedules are processed 100% locally in browser memory via WebAssembly and OpenXML streams.', x: 48, y: 290, width: 480, fontSize: 10.5, fontName: 'Helvetica' }
  ];

  const page2Items: PositionedTextItem[] = [
    { text: 'REGIONAL SLA & LATENCY BENCHMARKS', x: 48, y: 56, width: 380, fontSize: 17, fontName: 'Helvetica-Bold', isBold: true },
    { text: '2. Multi-Region Cluster Telemetry', x: 48, y: 92, width: 250, fontSize: 13.5, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Region Cluster', x: 48, y: 130, width: 95, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Uptime SLA', x: 185, y: 130, width: 80, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'P95 Latency', x: 305, y: 130, width: 80, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Throughput', x: 420, y: 130, width: 85, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'EU-Central-1', x: 48, y: 154, width: 90, fontSize: 10, fontName: 'Helvetica' },
    { text: '99.994%', x: 185, y: 154, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '11.4 ms', x: 305, y: 154, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: '48,200 req/s', x: 420, y: 154, width: 80, fontSize: 10, fontName: 'Helvetica' },
    { text: 'US-East-1', x: 48, y: 176, width: 90, fontSize: 10, fontName: 'Helvetica' },
    { text: '99.991%', x: 185, y: 176, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '14.2 ms', x: 305, y: 176, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: '62,500 req/s', x: 420, y: 176, width: 80, fontSize: 10, fontName: 'Helvetica' },
    { text: 'AP-Northeast-1', x: 48, y: 198, width: 95, fontSize: 10, fontName: 'Helvetica' },
    { text: '99.989%', x: 185, y: 198, width: 65, fontSize: 10, fontName: 'Helvetica' },
    { text: '16.8 ms', x: 305, y: 198, width: 60, fontSize: 10, fontName: 'Helvetica' },
    { text: '39,100 req/s', x: 420, y: 198, width: 80, fontSize: 10, fontName: 'Helvetica' }
  ];

  const page3Items: PositionedTextItem[] = [
    { text: 'APPENDIX & COMPLIANCE SIGN-OFF', x: 48, y: 56, width: 340, fontSize: 17, fontName: 'Helvetica-Bold', isBold: true },
    { text: '3. Executive Audit Certification', x: 48, y: 92, width: 250, fontSize: 13.5, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Document integrity verified using spatial X/Y coordinate clustering and deterministic OpenXML packaging.', x: 48, y: 126, width: 470, fontSize: 10.5, fontName: 'Helvetica' },
    { text: 'Audit Control ID', x: 48, y: 166, width: 100, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Verification Standard', x: 180, y: 166, width: 130, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'Compliance Result', x: 398, y: 166, width: 110, fontSize: 10, fontName: 'Helvetica-Bold', isBold: true },
    { text: 'ISO-27001-LOCAL', x: 48, y: 190, width: 100, fontSize: 10, fontName: 'Helvetica' },
    { text: 'Zero-Server Browser Sandbox', x: 180, y: 190, width: 150, fontSize: 10, fontName: 'Helvetica' },
    { text: 'PASSED (100%)', x: 398, y: 190, width: 95, fontSize: 10, fontName: 'Helvetica' }
  ];

  return [
    {
      pageNumber: 1,
      widthPt: 595.28,
      heightPt: 841.89,
      selected: true,
      rotation: 0,
      rows: clusterPositionedItemsIntoRows(page1Items, 3.5)
    },
    {
      pageNumber: 2,
      widthPt: 595.28,
      heightPt: 841.89,
      selected: true,
      rotation: 0,
      rows: clusterPositionedItemsIntoRows(page2Items, 3.5)
    },
    {
      pageNumber: 3,
      widthPt: 595.28,
      heightPt: 841.89,
      selected: true,
      rotation: 0,
      rows: clusterPositionedItemsIntoRows(page3Items, 3.5)
    }
  ];
}

export const SAMPLE_HTML_INVOICE_TEMPLATE = `<div class="invoice-box">
  <h1>EXECUTIVE ENTERPRISE INVOICE #INV-2026-884</h1>
  <p><strong>Issued By:</strong> ToolsMetrics Document Systems &nbsp;|&nbsp; <strong>Processing Mode:</strong> 100% Client-Side Print-Shield</p>
  <h2>1. Itemized Architecture &amp; Licensing Breakdown</h2>
  <table>
    <thead>
      <tr>
        <th>Service Code</th>
        <th>Deliverable Description</th>
        <th>Billing Tier</th>
        <th>Unit Rate</th>
        <th>Line Total</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td>DOC-WASM-01</td>
        <td>Spatial X/Y Table Reconstruction Engine</td>
        <td>Enterprise Annual</td>
        <td>$2,400.00</td>
        <td>$2,400.00</td>
      </tr>
      <tr>
        <td>DOC-OOXML-02</td>
        <td>Zero-Trust Client-Side OpenXML Synthesizer</td>
        <td>Unlimited Seats</td>
        <td>$1,850.00</td>
        <td>$1,850.00</td>
      </tr>
      <tr>
        <td>DOC-SHIELD-03</td>
        <td>Smart Anti-Cut-Off Landscape PDF Compiler</td>
        <td>Core Module</td>
        <td>$950.00</td>
        <td>$950.00</td>
      </tr>
    </tbody>
  </table>
  <h2>2. Payment &amp; Compliance Terms</h2>
  <p>All tables, cards, and headers in this document are protected by CSS Print-Shield (break-inside: avoid) so rows never slice across A4 page boundaries.</p>
</div>`;

// ══════════════════════════════════════════════════════════════════════════════
// 10. FULL TRUETYPE UNICODE PDF SYNTHESIZERS (JSPDF + EMBEDDED ROBOTO FONTS)
//     Supports 100% of Romanian (ă, â, î, ș, ț), German (ä, ö, ü, Ä, Ö, Ü, ß),
//     French, Spanish, Italian, Portuguese, Polish, Czech, and Cyrillic glyphs!
// ══════════════════════════════════════════════════════════════════════════════

let cachedRobotoFonts: {
  robotoRegularBase64: string;
  robotoBoldBase64: string;
} | null = null;

async function getRobotoFontsCached() {
  if (cachedRobotoFonts) return cachedRobotoFonts;
  if (typeof window !== 'undefined') {
    const [regRes, boldRes] = await Promise.all([
      fetch('/roboto-regular.txt'),
      fetch('/roboto-bold.txt')
    ]);
    if (!regRes.ok || !boldRes.ok) {
      throw new Error('Failed to load Unicode PDF fonts');
    }
    const [robotoRegularBase64, robotoBoldBase64] = await Promise.all([
      regRes.text(),
      boldRes.text()
    ]);
    cachedRobotoFonts = { robotoRegularBase64, robotoBoldBase64 };
  } else {
    const fsMod = (process as any).getBuiltinModule?.('fs');
    const pathMod = (process as any).getBuiltinModule?.('path');
    if (!fsMod || !pathMod) {
      throw new Error('Node fs/path unavailable for Roboto font loading');
    }
    const root = process.cwd();
    const robotoRegularBase64 = fsMod.readFileSync(
      pathMod.join(root, 'public', 'roboto-regular.txt'),
      'utf8'
    );
    const robotoBoldBase64 = fsMod.readFileSync(
      pathMod.join(root, 'public', 'roboto-bold.txt'),
      'utf8'
    );
    cachedRobotoFonts = { robotoRegularBase64, robotoBoldBase64 };
  }
  return cachedRobotoFonts;
}

async function createRobotoJsPdf(
  orientation: 'p' | 'l' = 'p',
  format: 'a4' | 'letter' | [number, number] = 'a4'
) {
  // Yield to browser UI frame so pointerdown/click handlers finish in < 5ms
  await new Promise((r) => setTimeout(r, 16));

  const [{ robotoRegularBase64, robotoBoldBase64 }, { jsPDF }, { default: autoTable }] =
    await Promise.all([
      getRobotoFontsCached(),
      import('jspdf'),
      import('jspdf-autotable')
    ]);

  const doc = new jsPDF({
    orientation,
    unit: 'pt',
    format
  });

  doc.addFileToVFS('Roboto-Regular.ttf', robotoRegularBase64);
  doc.addFont('Roboto-Regular.ttf', 'Roboto', 'normal');
  doc.addFileToVFS('Roboto-Bold.ttf', robotoBoldBase64);
  doc.addFont('Roboto-Bold.ttf', 'Roboto', 'bold');
  doc.setFont('Roboto', 'normal');

  return { doc, autoTable };
}

/**
 * Full TrueType Unicode Word (.docx) → PDF renderer with embedded Roboto fonts
 * and automatic multi-line table cell wrapping via jspdf-autotable.
 */
export async function convertWordBlocksToUnicodePdfBlob(
  blocks: ParsedWordBlock[],
  pageSize: 'A4' | 'LETTER' = 'A4'
): Promise<Blob> {
  const { doc, autoTable } = await createRobotoJsPdf(
    'p',
    pageSize === 'LETTER' ? 'letter' : 'a4'
  );
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 44;
  const usableWidth = pageWidth - margin * 2;
  let currentY = margin + 10;

  const ensureSpace = (neededPt: number) => {
    if (currentY + neededPt > pageHeight - margin) {
      doc.addPage();
      currentY = margin + 10;
    }
  };

  for (const block of blocks) {
    if (block.type === 'table' && block.rows && block.rows.length > 0) {
      const head = [block.rows[0]];
      const body = block.rows.slice(1);
      autoTable(doc, {
        startY: currentY,
        margin: { left: margin, right: margin },
        head,
        body,
        styles: {
          font: 'Roboto',
          fontSize: 9.5,
          cellPadding: 6,
          textColor: [30, 41, 59],
          lineColor: [203, 213, 225],
          lineWidth: 0.5,
          overflow: 'linebreak'
        },
        headStyles: {
          font: 'Roboto',
          fontStyle: 'bold',
          fillColor: [241, 245, 249],
          textColor: [15, 23, 42]
        }
      });
      currentY = ((doc as any).lastAutoTable?.finalY || currentY + 30) + 16;
      continue;
    }

    const isHeading = block.type.startsWith('heading');
    const fontSize =
      block.type === 'heading1'
        ? 18
        : block.type === 'heading2'
        ? 14
        : block.type === 'heading3'
        ? 12
        : 10.5;
    const lineHeight = fontSize * 1.42;

    if (isHeading) {
      currentY += 6;
    }

    doc.setFont('Roboto', block.isBold || isHeading ? 'bold' : 'normal');
    doc.setFontSize(fontSize);
    if (isHeading) {
      doc.setTextColor(15, 23, 42);
    } else {
      doc.setTextColor(40, 50, 65);
    }

    const prefix = block.type === 'list-item' ? '•  ' : '';
    const indent = block.type === 'list-item' ? 12 : 0;
    const rawText = prefix + (block.text || '');
    const wrappedLines: string[] = doc.splitTextToSize(rawText, usableWidth - indent);

    for (const line of wrappedLines) {
      ensureSpace(lineHeight);
      doc.text(line, margin + indent, currentY);
      currentY += lineHeight;
    }
    currentY += 5;
  }

  return doc.output('blob');
}

/**
 * Full TrueType Unicode Excel (.xlsx / .csv) → PDF renderer with Smart Auto-Fit All Columns
 * on 1 Page Wide and embedded Roboto fonts.
 */
export async function convertExcelSheetsToUnicodePdfBlob(
  sheets: ParsedExcelSheet[],
  options: ExcelToPdfOptions
): Promise<Blob> {
  const firstSheetCols =
    sheets[0]?.rows.reduce((m, r) => Math.max(m, r.length), 1) || 1;
  const firstLandscape =
    options.orientation === 'landscape' ||
    (options.orientation === 'auto' && firstSheetCols > 5);

  const { doc, autoTable } = await createRobotoJsPdf(
    firstLandscape ? 'l' : 'p',
    options.pageSize === 'LETTER' ? 'letter' : 'a4'
  );

  sheets.forEach((sheet, idx) => {
    if (sheet.rows.length === 0) return;
    const colCount = Math.max(...sheet.rows.map((r) => r.length), 1);
    const useLandscape =
      options.orientation === 'landscape' ||
      (options.orientation === 'auto' && colCount > 5);

    if (idx > 0) {
      doc.addPage(
        options.pageSize === 'LETTER' ? 'letter' : 'a4',
        useLandscape ? 'l' : 'p'
      );
    }

    doc.setFont('Roboto', 'bold');
    doc.setFontSize(12);
    doc.setTextColor(16, 185, 129);
    doc.text(sheet.sheetName, 32, 32);

    const fontSize = options.autoFitColumnsOnOnePage
      ? Math.max(6.5, Math.min(9.5, 68 / Math.max(colCount, 6)))
      : 9;

    autoTable(doc, {
      startY: 44,
      margin: { left: 32, right: 32 },
      head: [sheet.rows[0]],
      body: sheet.rows.slice(1),
      showHead: options.repeatHeaderOnEveryPage ? 'everyPage' : 'firstPage',
      styles: {
        font: 'Roboto',
        fontSize,
        cellPadding: options.autoFitColumnsOnOnePage ? 4 : 5,
        textColor: [20, 30, 45],
        lineColor: [203, 213, 225],
        lineWidth: 0.5,
        overflow: 'linebreak'
      },
      headStyles: {
        font: 'Roboto',
        fontStyle: 'bold',
        fillColor: [241, 245, 249],
        textColor: [15, 23, 42]
      }
    });
  });

  return doc.output('blob');
}

/**
 * Full TrueType Unicode PowerPoint (.pptx) → PDF renderer (Full Widescreen Slide or 3-Up Handout).
 */
export async function convertPptSlidesToUnicodePdfBlob(
  slides: ParsedPptSlide[],
  options: PptToPdfOptions
): Promise<Blob> {
  if (options.layoutMode === 'handout-3-up') {
    const { doc } = await createRobotoJsPdf('p', 'a4');
    const pageW = doc.internal.pageSize.getWidth();

    for (let i = 0; i < slides.length; i += 3) {
      if (i > 0) doc.addPage('a4', 'p');
      const chunk = slides.slice(i, i + 3);

      doc.setFont('Roboto', 'bold');
      doc.setFontSize(11);
      doc.setTextColor(30, 41, 59);
      doc.text(options.handoutHeader || 'Presentation Handout — Notes & Review', 36, 34);

      chunk.forEach((slide, slotIdx) => {
        const slotTop = 54 + slotIdx * 248;
        const thumbX = 36;
        const thumbW = 240;
        const thumbH = 135;

        doc.setFillColor(248, 250, 252);
        doc.setDrawColor(148, 163, 184);
        doc.rect(thumbX, slotTop, thumbW, thumbH, 'FD');

        doc.setFillColor(234, 88, 12);
        doc.rect(thumbX, slotTop, thumbW, 22, 'F');

        doc.setFont('Roboto', 'bold');
        doc.setFontSize(8.5);
        doc.setTextColor(255, 255, 255);
        doc.text(`${slide.slideNumber}. ${slide.title}`.slice(0, 38), thumbX + 8, slotTop + 14);

        doc.setFont('Roboto', 'normal');
        doc.setFontSize(7.5);
        doc.setTextColor(51, 65, 85);
        slide.bullets.slice(0, 4).forEach((b, bIdx) => {
          const wrapped = doc.splitTextToSize(`• ${b}`, thumbW - 16);
          doc.text(wrapped[0] || '', thumbX + 8, slotTop + 36 + bIdx * 18);
        });

        // Ruled notes lines on the right
        const linesX = thumbX + thumbW + 24;
        const linesEnd = pageW - 36;
        doc.setDrawColor(203, 213, 225);
        for (let l = 0; l < 6; l++) {
          const ly = slotTop + 18 + l * 22;
          doc.line(linesX, ly, linesEnd, ly);
        }
      });
    }
    return doc.output('blob');
  }

  // Full 16:9 Widescreen Slide per Page (792 x 445.5 pt)
  const { doc } = await createRobotoJsPdf('l', [792, 445.5]);
  slides.forEach((slide, idx) => {
    if (idx > 0) doc.addPage([792, 445.5], 'l');

    doc.setFillColor(15, 23, 42);
    doc.rect(0, 0, 792, 64, 'F');

    doc.setFont('Roboto', 'bold');
    doc.setFontSize(18);
    doc.setTextColor(255, 255, 255);
    doc.text(slide.title, 42, 38);

    doc.setFont('Roboto', 'normal');
    doc.setFontSize(13);
    doc.setTextColor(30, 41, 59);
    let curY = 104;
    for (const bullet of slide.bullets) {
      const lines = doc.splitTextToSize(`•  ${bullet}`, 708);
      for (const l of lines) {
        if (curY > 395) break;
        doc.text(l, 42, curY);
        curY += 20;
      }
      curY += 6;
    }

    if (options.includeSpeakerNotes && slide.notes) {
      doc.setFontSize(9);
      doc.setTextColor(100, 116, 139);
      doc.text(`${options.notesPrefix || 'Notes'}: ${slide.notes}`.slice(0, 110), 42, 428);
    }
  });

  return doc.output('blob');
}

/**
 * Full TrueType Unicode HTML → PDF renderer with Print-Shield table protection and "Page X of Y" footer.
 */
export async function convertHtmlToUnicodePdfBlob(
  rawHtml: string,
  options: HtmlToPdfOptions
): Promise<Blob> {
  const cleanHtml = rawHtml
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '');

  const stripTags = (s: string) =>
    unescapeXmlEntities(
      s
        .replace(/<br\s*\/?>/gi, ' ')
        .replace(/<[^>]+>/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
    );

  const blocks: ParsedWordBlock[] = [];
  const tokenRegex =
    /<table[\s\S]*?<\/table>|<h1[\s\S]*?<\/h1>|<h2[\s\S]*?<\/h2>|<h3[\s\S]*?<\/h3>|<li[\s\S]*?<\/li>|<p[\s\S]*?<\/p>|<div[^>]*class="[^"]*(?:summary|header|meta)[^"]*"[\s\S]*?<\/div>/gi;

  const tokens = cleanHtml.match(tokenRegex) || [];
  if (tokens.length === 0) {
    const plain = stripTags(cleanHtml);
    if (plain) blocks.push({ type: 'paragraph', text: plain });
  } else {
    for (const tok of tokens) {
      if (/^<table/i.test(tok)) {
        const trs = tok.match(/<tr[\s\S]*?<\/tr>/gi) || [];
        const rows: string[][] = [];
        for (const tr of trs) {
          const cells = (tr.match(/<t[hd][\s\S]*?<\/t[hd]>/gi) || []).map(stripTags);
          if (cells.length > 0) rows.push(cells);
        }
        if (rows.length > 0) blocks.push({ type: 'table', rows });
      } else if (/^<h1/i.test(tok)) {
        blocks.push({ type: 'heading1', text: stripTags(tok), isBold: true });
      } else if (/^<h2/i.test(tok)) {
        blocks.push({ type: 'heading2', text: stripTags(tok), isBold: true });
      } else if (/^<h3/i.test(tok)) {
        blocks.push({ type: 'heading3', text: stripTags(tok), isBold: true });
      } else if (/^<li/i.test(tok)) {
        blocks.push({ type: 'list-item', text: stripTags(tok) });
      } else {
        const txt = stripTags(tok);
        if (txt) blocks.push({ type: 'paragraph', text: txt });
      }
    }
  }

  const { doc, autoTable } = await createRobotoJsPdf(
    options.orientation === 'landscape' ? 'l' : 'p',
    options.pageSize === 'LETTER' ? 'letter' : 'a4'
  );
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const margin = Math.max(28, Math.round(options.marginMm * 2.8346));
  const usableW = pageW - margin * 2;
  let currentY = margin + 10;

  for (const block of blocks) {
    if (block.type === 'table' && block.rows && block.rows.length > 0) {
      autoTable(doc, {
        startY: currentY,
        margin: { left: margin, right: margin },
        head: [block.rows[0]],
        body: block.rows.slice(1),
        rowPageBreak: options.printShieldEnabled ? 'avoid' : 'auto',
        styles: {
          font: 'Roboto',
          fontSize: 9.5,
          cellPadding: 6,
          textColor: [20, 30, 45],
          lineColor: [203, 213, 225],
          lineWidth: 0.5
        },
        headStyles: {
          font: 'Roboto',
          fontStyle: 'bold',
          fillColor: options.includeBackgrounds ? [241, 245, 249] : [255, 255, 255],
          textColor: [15, 23, 42]
        }
      });
      currentY = ((doc as any).lastAutoTable?.finalY || currentY + 30) + 14;
      continue;
    }

    const isHeading = block.type.startsWith('heading');
    const fontSize =
      block.type === 'heading1'
        ? 17
        : block.type === 'heading2'
        ? 13.5
        : block.type === 'heading3'
        ? 11.5
        : 10;
    const lineH = fontSize * 1.42;

    doc.setFont('Roboto', block.isBold || isHeading ? 'bold' : 'normal');
    doc.setFontSize(fontSize);
    doc.setTextColor(isHeading ? 15 : 40, isHeading ? 23 : 50, isHeading ? 42 : 65);

    const prefix = block.type === 'list-item' ? '•  ' : '';
    const lines: string[] = doc.splitTextToSize(prefix + (block.text || ''), usableW);
    for (const l of lines) {
      if (currentY + lineH > pageH - margin - 20) {
        doc.addPage();
        currentY = margin + 10;
      }
      doc.text(l, margin, currentY);
      currentY += lineH;
    }
    currentY += 5;
  }

  if (options.headerFooterPagination) {
    const totalPages = doc.getNumberOfPages();
    const pageWord = options.pageWord || 'Page';
    const ofWord = options.ofWord || 'of';
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);
      doc.setFont('Roboto', 'normal');
      doc.setFontSize(8.5);
      doc.setTextColor(100, 116, 139);
      doc.text(
        `${options.documentTitle || 'Document'}  •  ${pageWord} ${p} ${ofWord} ${totalPages}`,
        margin,
        pageH - 16
      );
    }
  }

  return doc.output('blob');
}

