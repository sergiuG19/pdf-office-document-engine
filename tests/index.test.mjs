import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';

import {
  parsePageRangeString,
  formatSelectedPagesToRange,
  clusterPositionedItemsIntoRows,
  alignRowsIntoColumns,
  analyzeSpatialRowsDiagnostics,
  extractSpatialRowsWithDiagnostics,
  summarizeDocumentDiagnostics,
  convertPdfPagesToExcelBlob,
  convertPdfRowsToWordDocxBlob,
  parseDocxArchive,
  convertWordBlocksToPdfBytes,
  convertExcelSheetsToPdfBytes,
  convertPdfPagesToPptxBlob,
  parsePptxArchive,
  convertPptSlidesToPdfBytes,
  extractEmbeddedJpegsFromPdfBytes,
  packageImagesIntoZipBlob,
  convertJpgStoryboardToPdfBytes,
  injectSmartPrintShieldCss,
  convertHtmlToPdfBytes,
  parsePdfBytesFallback,
  parseExcelWorkbook,
  buildSamplePdfPages,
  SAMPLE_HTML_INVOICE_TEMPLATE,
} from '../dist/index.js';

describe('pdf-office-document-engine core suite', () => {
  test('parses and formats page ranges cleanly', () => {
    const pages = parsePageRangeString('1-3, 5, 8-10, 99', 12);
    assert.deepEqual(pages, [1, 2, 3, 5, 8, 9, 10]);
    assert.equal(formatSelectedPagesToRange(pages), '1-3, 5, 8-10');
  });

  test('clusters X/Y coordinates into rows and aligned columns', () => {
    const rawItems = [
      { text: 'Invoice_ID', x: 50, y: 100, width: 60, fontSize: 11, fontName: 'Helvetica-Bold' },
      { text: 'Amount', x: 220, y: 101.2, width: 50, fontSize: 11, fontName: 'Helvetica-Bold' },
      { text: 'Status', x: 380, y: 99.4, width: 45, fontSize: 11, fontName: 'Helvetica-Bold' },
      { text: 'INV-001', x: 52, y: 125, width: 55, fontSize: 10, fontName: 'Helvetica' },
      { text: '$1,450.00', x: 218, y: 124.5, width: 60, fontSize: 10, fontName: 'Helvetica' },
      { text: 'PAID', x: 382, y: 125.8, width: 35, fontSize: 10, fontName: 'Helvetica' },
    ];
    const rows = clusterPositionedItemsIntoRows(rawItems, 3.5);
    assert.equal(rows.length, 2);
    assert.deepEqual(alignRowsIntoColumns(rows, 18), [
      ['Invoice_ID', 'Amount', 'Status'],
      ['INV-001', '$1,450.00', 'PAID'],
    ]);
  });

  test('converts PDF pages to .xlsx and .csv workbooks', async () => {
    const pagesRows = buildSamplePdfPages().map((p) => p.rows);
    const xlsxRes = await convertPdfPagesToExcelBlob(pagesRows, {
      mergeIntoSingleSheet: true,
      outputFormat: 'xlsx',
      xColumnTolerance: 18,
    });
    assert.ok(xlsxRes.blob.size > 1000);
    assert.ok(xlsxRes.detectedColumnsCount >= 3);

    const csvRes = await convertPdfPagesToExcelBlob(pagesRows, {
      mergeIntoSingleSheet: true,
      outputFormat: 'csv',
      xColumnTolerance: 18,
    });
    assert.ok((await csvRes.blob.text()).includes('CC-104'));
  });

  test('round-trips PDF -> Word (.docx) -> vector PDF with diacritics', async () => {
    const pagesRows = buildSamplePdfPages().map((p) => p.rows);
    const { blob, headingsDetected, tablesReconstructed } = await convertPdfRowsToWordDocxBlob(pagesRows, {
      mode: 'editable',
      detectHeadings: true,
      reconstructTables: true,
      preservePageBreaks: true,
    });
    assert.ok(blob.size > 500 && headingsDetected >= 1 && tablesReconstructed >= 1);

    const buf = await blob.arrayBuffer();
    const zip = await JSZip.loadAsync(buf);
    assert.ok(zip.file('word/document.xml'));
    const parsed = await parseDocxArchive(buf);
    assert.ok(parsed.some((b) => b.type === 'table'));

    const multiLang = [
      { type: 'heading1', text: 'Änderungen gemäß Hinzugefügt Layout-Stabilität veröffentlichen', isBold: true },
      { type: 'paragraph', text: 'Română: Balanță, Încasări, Plăți, Șantier, Țară' },
    ];
    const pdf = convertWordBlocksToPdfBytes(multiLang, 'A4');
    assert.equal(pdf.pageCount, 1);
    const roundTrip = parsePdfBytesFallback(pdf.pdfBytes)[0].rows
      .map((r) => r.cells.map((c) => c.text).join(' '))
      .join(' ');
    assert.ok(roundTrip.includes('Änderungen gemäß Hinzugefügt Layout-Stabilität veröffentlichen'));

    const utf8Csv = new TextEncoder().encode('Kategorie,Änderung,Balanță\nPrüfung,Hinzugefügt,Încasări și Plăți');
    const sheets = await parseExcelWorkbook(utf8Csv);
    assert.equal(sheets[0].rows[0][2], 'Balanță');

    // Verify native zero-CVE .xlsx round-trip
    const xlsxBytes = new Uint8Array(await (await convertPdfPagesToExcelBlob(pagesRows, {
      mergeIntoSingleSheet: false,
      outputFormat: 'xlsx',
      xColumnTolerance: 18,
    })).blob.arrayBuffer());
    const parsedXlsxSheets = await parseExcelWorkbook(xlsxBytes);
    assert.equal(parsedXlsxSheets.length, 3);
    assert.equal(parsedXlsxSheets[0].sheetName, 'Page_1');
  });

  test('auto-switches wide Excel sheets to Landscape PDF', () => {
    const res = convertExcelSheetsToPdfBytes(
      [
        {
          sheetName: 'Wide_Financials',
          rows: [
            ['C1', 'C2', 'C3', 'C4', 'C5', 'C6', 'C7', 'C8'],
            ['V1', 'V2', 'V3', 'V4', 'V5', 'V6', 'V7', 'V8'],
          ],
        },
      ],
      { autoFitColumnsOnOnePage: true, orientation: 'auto', repeatHeaderOnEveryPage: true, pageSize: 'A4' }
    );
    assert.equal(res.usedLandscape, true);
    assert.equal(res.pageCount, 1);
  });

  test('synthesizes PowerPoint (.pptx) and 3-Up Handout PDF', async () => {
    const { blob, slideCount } = await convertPdfPagesToPptxBlob(buildSamplePdfPages(), {
      slideRatio: '16:9',
      mode: 'editable',
      dpi: 150,
    });
    assert.equal(slideCount, 3);
    const slides = await parsePptxArchive(await blob.arrayBuffer());
    assert.equal(slides.length, 3);
    const handout = convertPptSlidesToPdfBytes(slides, { layoutMode: 'handout-3-up', includeSpeakerNotes: true });
    assert.equal(handout.pageCount, 1);
  });

  test('handles PDF <-> JPG extraction and HTML Print-Shield CSS', async () => {
    const sampleJpg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, ...new Array(200).fill(0x11), 0xff, 0xd9]);
    const pdfRes = convertJpgStoryboardToPdfBytes(
      [{ id: '1', name: 'photo1.jpg', dataUrl: '', bytes: sampleJpg, mimeType: 'image/jpeg', width: 800, height: 600, rotationDegrees: 0, originalByteSize: sampleJpg.length }],
      { pageFormat: 'A4', orientation: 'auto', marginPt: 28, compressionQuality: 0.9 }
    );
    const extracted = extractEmbeddedJpegsFromPdfBytes(pdfRes.pdfBytes);
    assert.equal(extracted.length, 1);
    const zipBlob = await packageImagesIntoZipBlob([{ fileName: 'img1.jpg', bytes: extracted[0] }]);
    assert.ok(zipBlob.size > 100);

    const shielded = injectSmartPrintShieldCss(SAMPLE_HTML_INVOICE_TEMPLATE, {
      pageSize: 'A4',
      orientation: 'portrait',
      marginMm: 15,
      printShieldEnabled: true,
      includeBackgrounds: true,
      headerFooterPagination: true,
      documentTitle: 'Invoice',
    });
    assert.ok(shielded.includes('break-inside: avoid !important'));
    const htmlPdf = convertHtmlToPdfBytes(SAMPLE_HTML_INVOICE_TEMPLATE, {
      pageSize: 'A4',
      orientation: 'portrait',
      marginMm: 15,
      printShieldEnabled: true,
      includeBackgrounds: true,
      headerFooterPagination: true,
      documentTitle: 'Invoice',
    });
    assert.ok(htmlPdf.pageCount >= 1 && htmlPdf.protectedElementsCount >= 3);
  });

  test('reports explicit extracted / partial / needs-ocr diagnostics and warning counts', async () => {
    const samplePages = buildSamplePdfPages();
    const cleanDoc = summarizeDocumentDiagnostics(
      samplePages.map((p) => ({
        pageNumber: p.pageNumber,
        ...analyzeSpatialRowsDiagnostics(p.rows, 18, p.pageNumber),
      }))
    );
    assert.equal(cleanDoc.status, 'extracted');
    assert.equal(cleanDoc.warningCount, 0);
    assert.deepEqual(cleanDoc.pagesNeedingOcr, []);

    const scanDiag = await extractSpatialRowsWithDiagnostics(
      {
        getViewport: () => ({ width: 595, height: 842 }),
        getTextContent: async () => ({ items: [] }),
      },
      { pageNumber: 2 }
    );
    assert.equal(scanDiag.status, 'needs-ocr');
    assert.equal(scanDiag.warningCount, 1);
    assert.equal(scanDiag.warnings[0].code, 'ZERO_TEXT_LAYER');

    const statuteRows = clusterPositionedItemsIntoRows(
      [
        { text: 'Public Law 115-184', x: 96, y: 100, width: 180, fontSize: 12, fontName: 'Times-Bold' },
        { text: 'Oct. 31, 2018', x: 470, y: 100, width: 65, fontSize: 9, fontName: 'Times-Roman' },
        { text: 'An Act to amend title 38, United States Code.', x: 96, y: 130, width: 320, fontSize: 10, fontName: 'Times-Roman' },
        { text: 'Be it enacted by the Senate and House of Representatives', x: 96, y: 155, width: 330, fontSize: 10, fontName: 'Times-Roman' },
        { text: 'of the United States of America in Congress assembled,', x: 96, y: 180, width: 330, fontSize: 10, fontName: 'Times-Roman' },
        { text: 'SECTION 1. SHORT TITLE.', x: 96, y: 205, width: 190, fontSize: 10, fontName: 'Times-Bold' },
        { text: 'This Act may be cited as the Veterans Care Act.', x: 96, y: 230, width: 310, fontSize: 10, fontName: 'Times-Roman' },
        { text: 'SECTION 2. EFFECTIVE DATE.', x: 96, y: 255, width: 200, fontSize: 10, fontName: 'Times-Bold' },
      ],
      3.5
    );
    const partialDiag = analyzeSpatialRowsDiagnostics(statuteRows, 18, 1);
    assert.equal(partialDiag.status, 'partial');
    assert.equal(partialDiag.warningCount, 1);
    assert.equal(partialDiag.warnings[0].code, 'SPARSE_MARGIN_COLUMN');

    const mixedDoc = summarizeDocumentDiagnostics([
      { pageNumber: 1, ...analyzeSpatialRowsDiagnostics(samplePages[0].rows, 18, 1) },
      { pageNumber: 2, ...scanDiag },
    ]);
    assert.equal(mixedDoc.status, 'partial');
    assert.deepEqual(mixedDoc.pagesNeedingOcr, [2]);
    assert.equal(mixedDoc.warningCount, 1);
  });
});
