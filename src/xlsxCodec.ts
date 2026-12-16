/**
 * Lightweight, zero-CVE OOXML (.xlsx) & CSV spreadsheet codec built on JSZip + PapaParse.
 * Replaces legacy SheetJS (xlsx@0.18.5) which has unpatched prototype pollution & ReDoS CVEs.
 */

import JSZip from 'jszip';
import Papa from 'papaparse';

export type SpreadsheetCell = string | number | boolean | null | undefined;

export interface SpreadsheetSheetInput {
  sheetName: string;
  rows: SpreadsheetCell[][];
}

export interface ParsedSpreadsheetSheet {
  sheetName: string;
  rows: string[][];
}

const INVALID_XML_CONTROL_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

function escapeXml(value: string): string {
  return value
    .replace(INVALID_XML_CONTROL_RE, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
    })
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

function sanitizeSheetName(raw: string, fallbackIndex: number, used: Set<string>): string {
  let cleaned = (raw || `Sheet${fallbackIndex + 1}`)
    .replace(/[:\\/?*\[\]]/g, '_')
    .replace(/^'+|'+$/g, '')
    .trim();
  if (!cleaned) cleaned = `Sheet${fallbackIndex + 1}`;
  cleaned = cleaned.slice(0, 31);

  let candidate = cleaned;
  let suffix = 2;
  while (used.has(candidate.toLowerCase())) {
    const tag = `_${suffix++}`;
    candidate = `${cleaned.slice(0, 31 - tag.length)}${tag}`;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function columnIndexToLetters(colIdx: number): string {
  let n = colIdx + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function columnLettersToIndex(letters: string): number {
  let index = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      index = index * 26 + (code - 64);
    } else if (code >= 97 && code <= 122) {
      index = index * 26 + (code - 96);
    }
  }
  return Math.max(0, index - 1);
}

function buildWorksheetXml(rows: SpreadsheetCell[][]): string {
  const rowXmlParts: string[] = [];

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    const rowNum = r + 1;
    const cellXmlParts: string[] = [];

    for (let c = 0; c < row.length; c++) {
      const val = row[c];
      if (val === null || val === undefined || val === '') continue;

      const cellRef = `${columnIndexToLetters(c)}${rowNum}`;
      if (typeof val === 'number' && Number.isFinite(val)) {
        cellXmlParts.push(`<c r="${cellRef}" t="n"><v>${val}</v></c>`);
      } else if (typeof val === 'boolean') {
        cellXmlParts.push(`<c r="${cellRef}" t="b"><v>${val ? 1 : 0}</v></c>`);
      } else {
        const str = String(val);
        const preserveAttr = /^\s|\s$|\n/.test(str) ? ' xml:space="preserve"' : '';
        cellXmlParts.push(
          `<c r="${cellRef}" t="inlineStr"><is><t${preserveAttr}>${escapeXml(str)}</t></is></c>`
        );
      }
    }

    if (cellXmlParts.length > 0) {
      rowXmlParts.push(`<row r="${rowNum}">${cellXmlParts.join('')}</row>`);
    }
  }

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<sheetData>${rowXmlParts.join('')}</sheetData>` +
    '</worksheet>'
  );
}

/**
 * Serializes one or more 2D matrices into a valid OOXML `.xlsx` binary buffer.
 */
export async function writeXlsxBuffer(sheets: SpreadsheetSheetInput[]): Promise<Uint8Array> {
  const safeInput = sheets.length > 0 ? sheets : [{ sheetName: 'Sheet1', rows: [] }];
  const usedNames = new Set<string>();
  const normalizedSheets = safeInput.map((s, idx) => ({
    sheetName: sanitizeSheetName(s.sheetName, idx, usedNames),
    rows: s.rows,
  }));

  const zip = new JSZip();

  const sheetOverrides = normalizedSheets
    .map(
      (_, idx) =>
        `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('');

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      sheetOverrides +
      '</Types>'
  );

  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>'
  );

  const workbookSheetTags = normalizedSheets
    .map(
      (s, idx) =>
        `<sheet name="${escapeXml(s.sheetName)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`
    )
    .join('');

  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<sheets>${workbookSheetTags}</sheets>` +
      '</workbook>'
  );

  const workbookRelTags = normalizedSheets
    .map(
      (_, idx) =>
        `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`
    )
    .join('');

  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      workbookRelTags +
      `<Relationship Id="rId${normalizedSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      '</Relationships>'
  );

  zip.file(
    'xl/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
      '</styleSheet>'
  );

  normalizedSheets.forEach((s, idx) => {
    zip.file(`xl/worksheets/sheet${idx + 1}.xml`, buildWorksheetXml(s.rows));
  });

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Encodes a 2D matrix into an RFC 4180 CSV string.
 */
export function matrixToCsvString(rows: SpreadsheetCell[][]): string {
  return rows
    .map((row) =>
      row
        .map((cell) => {
          const str = cell === null || cell === undefined ? '' : String(cell);
          if (/[",\r\n]/.test(str)) {
            return `"${str.replace(/"/g, '""')}"`;
          }
          return str;
        })
        .join(',')
    )
    .join('\r\n');
}

/**
 * Triggers a browser `.xlsx` file download from sheet matrices.
 */
export async function downloadXlsxFile(
  sheets: SpreadsheetSheetInput[],
  fileName: string
): Promise<void> {
  const bytes = await writeXlsxBuffer(sheets);
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName.endsWith('.xlsx') ? fileName : `${fileName}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function parseXmlAttributes(attrText: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRe = /([a-zA-Z0-9_:-]+)\s*=\s*"([^"]*)"/g;
  let m: RegExpExecArray | null;
  while ((m = attrRe.exec(attrText)) !== null) {
    attrs[m[1]] = decodeXmlEntities(m[2]);
  }
  return attrs;
}

function parseSharedStringsXml(xml: string): string[] {
  const strings: string[] = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/gi;
  let m: RegExpExecArray | null;
  while ((m = siRe.exec(xml)) !== null) {
    const inner = m[1];
    const tParts: string[] = [];
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/gi;
    let tm: RegExpExecArray | null;
    while ((tm = tRe.exec(inner)) !== null) {
      tParts.push(decodeXmlEntities(tm[1]));
    }
    strings.push(tParts.join(''));
  }
  return strings;
}

function parseWorksheetXml(xml: string, sharedStrings: string[]): string[][] {
  const rows: string[][] = [];
  const rowRe = /<row\b[^>]*>([\s\S]*?)<\/row>/gi;
  let rowMatch: RegExpExecArray | null;

  while ((rowMatch = rowRe.exec(xml)) !== null) {
    const rowBody = rowMatch[1];
    const cells: string[] = [];
    let fallbackColIdx = 0;

    // Match self-closing <c .../> or paired <c ...>...</c>
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gi;
    let cellMatch: RegExpExecArray | null;

    while ((cellMatch = cellRe.exec(rowBody)) !== null) {
      const attrs = parseXmlAttributes(cellMatch[1] || '');
      const cellInner = cellMatch[2] || '';
      const cellType = attrs.t || '';
      const refMatch = attrs.r?.match(/^([A-Za-z]+)\d+$/);
      const colIdx = refMatch ? columnLettersToIndex(refMatch[1]) : fallbackColIdx;
      fallbackColIdx = colIdx + 1;

      while (cells.length < colIdx) {
        cells.push('');
      }

      let value = '';
      if (cellType === 'inlineStr') {
        const tParts: string[] = [];
        const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/gi;
        let tm: RegExpExecArray | null;
        while ((tm = tRe.exec(cellInner)) !== null) {
          tParts.push(decodeXmlEntities(tm[1]));
        }
        value = tParts.join('');
      } else {
        const vMatch = cellInner.match(/<v\b[^>]*>([\s\S]*?)<\/v>/i);
        const rawVal = vMatch ? decodeXmlEntities(vMatch[1]) : '';
        if (cellType === 's') {
          const idx = parseInt(rawVal, 10);
          value = Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : '';
        } else if (cellType === 'b') {
          value = rawVal === '1' || rawVal.toLowerCase() === 'true' ? 'TRUE' : 'FALSE';
        } else {
          value = rawVal;
        }
      }

      cells[colIdx] = value;
    }

    if (cells.some((c) => c.trim().length > 0)) {
      rows.push(cells);
    }
  }

  // Normalize rectangular width across rows
  const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
  return rows.map((r) => {
    if (r.length === maxCols) return r;
    return [...r, ...Array(maxCols - r.length).fill('')];
  });
}

function normalizeZipTargetPath(target: string): string {
  const clean = target.replace(/^\/+/, '');
  if (clean.startsWith('xl/')) return clean;
  return `xl/${clean.replace(/^\.\//, '')}`;
}

/**
 * Parses an `.xlsx` (OOXML ZIP) or UTF-8 `.csv`/`.tsv` buffer into sheets of string matrices.
 */
export async function parseXlsxOrCsvBuffer(
  buffer: ArrayBuffer | Uint8Array
): Promise<ParsedSpreadsheetSheet[]> {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);

  const isZip =
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04;

  const isLegacyOleXls =
    bytes.length >= 4 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0;

  if (isLegacyOleXls) {
    throw new Error(
      'Legacy binary .xls (Excel 97-2003) format is not supported. Please save the file as .xlsx or .csv.'
    );
  }

  if (!isZip) {
    const utf8Text = new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, '');
    const parsed = Papa.parse<string[]>(utf8Text, {
      skipEmptyLines: 'greedy',
    });
    const rows = (parsed.data || [])
      .filter((r) => Array.isArray(r) && r.some((cell) => String(cell ?? '').trim().length > 0))
      .map((r) => r.map((cell) => String(cell ?? '').trim()));
    return rows.length > 0 ? [{ sheetName: 'Sheet1', rows }] : [];
  }

  const zip = await JSZip.loadAsync(bytes);

  const sharedStringsFile = zip.file('xl/sharedStrings.xml');
  const sharedStrings = sharedStringsFile
    ? parseSharedStringsXml(await sharedStringsFile.async('string'))
    : [];

  // Map rId -> target path from xl/_rels/workbook.xml.rels
  const relMap = new Map<string, string>();
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const relRe = /<Relationship\b([^>]*?)\/?>/gi;
    let rm: RegExpExecArray | null;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const attrs = parseXmlAttributes(rm[1] || '');
      if (attrs.Id && attrs.Target) {
        relMap.set(attrs.Id, normalizeZipTargetPath(attrs.Target));
      }
    }
  }

  // Extract ordered sheets from xl/workbook.xml
  const sheetEntries: { name: string; targetPath: string }[] = [];
  const workbookFile = zip.file('xl/workbook.xml');
  if (workbookFile) {
    const wbXml = await workbookFile.async('string');
    const sheetRe = /<sheet\b([^>]*?)\/?>/gi;
    let sm: RegExpExecArray | null;
    let fallbackIdx = 1;
    while ((sm = sheetRe.exec(wbXml)) !== null) {
      const attrs = parseXmlAttributes(sm[1] || '');
      const name = attrs.name || `Sheet${fallbackIdx}`;
      const rId = attrs['r:id'] || attrs.id;
      const targetPath = (rId && relMap.get(rId)) || `xl/worksheets/sheet${fallbackIdx}.xml`;
      sheetEntries.push({ name, targetPath });
      fallbackIdx += 1;
    }
  }

  // Fallback if workbook.xml omitted sheet entries
  if (sheetEntries.length === 0) {
    const wsNames = Object.keys(zip.files)
      .filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(p))
      .sort();
    wsNames.forEach((p, idx) => sheetEntries.push({ name: `Sheet${idx + 1}`, targetPath: p }));
  }

  const result: ParsedSpreadsheetSheet[] = [];
  for (const entry of sheetEntries) {
    const wsFile = zip.file(entry.targetPath);
    if (!wsFile) continue;
    const wsXml = await wsFile.async('string');
    const rows = parseWorksheetXml(wsXml, sharedStrings);
    if (rows.length > 0) {
      result.push({ sheetName: entry.name, rows });
    }
  }

  return result;
}
