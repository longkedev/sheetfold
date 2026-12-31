// Bounded-memory xlsx writer with automatic splitting into parts (files) and sheets.
//
// Every cell is written as inlineStr / number / boolean / date serial: there is no shared
// string table at all, so memory does not grow with the number of unique strings either.
// Rows are serialized straight into a deflate stream (streaming zip with data descriptors),
// which is why a 1M-row export never materializes the worksheet in memory.

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { ZipWriter } from './zip.js';
import { escapeXml, columnName } from './xml.js';

const VERSION = '0.1.0';
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MAX_CELL_CHARS = 32767;

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\
<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd hh:mm:ss"/></numFmts>\
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>\
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>\
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>\
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>\
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>\
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>\
</styleSheet>`;

function dateToSerial(date) {
  return (date.getTime() - EXCEL_EPOCH) / 86400000;
}

function serializeRow(rowNumber, values) {
  let xml = `<row r="${rowNumber}">`;
  for (let c = 0; c < values.length; c++) {
    const value = values[c];
    if (value === null || value === undefined || value === '') continue;
    const ref = columnName(c) + rowNumber;
    if (typeof value === 'number' && Number.isFinite(value)) {
      xml += `<c r="${ref}"><v>${value}</v></c>`;
    } else if (typeof value === 'boolean') {
      xml += `<c r="${ref}" t="b"><v>${value ? 1 : 0}</v></c>`;
    } else if (value instanceof Date) {
      if (Number.isNaN(value.getTime())) continue;
      xml += `<c r="${ref}" s="1"><v>${dateToSerial(value)}</v></c>`;
    } else {
      let text = typeof value === 'string' ? value : String(value);
      if (text.length > MAX_CELL_CHARS) text = text.slice(0, MAX_CELL_CHARS);
      xml += `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`;
    }
  }
  return `${xml}</row>`;
}

function contentTypesXml(sheetCount) {
  let xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>';
  for (let i = 1; i <= sheetCount; i++) {
    xml += `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
  }
  return `${xml}</Types>`;
}

const ROOT_RELS_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
  + '</Relationships>';

function workbookXml(sheets) {
  let xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>';
  sheets.forEach((sheet, i) => {
    xml += `<sheet name="${escapeXml(sheet.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`;
  });
  return `${xml}</sheets></workbook>`;
}

function workbookRelsXml(sheets) {
  let xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
  sheets.forEach((_sheet, i) => {
    xml += `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`;
  });
  xml += `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;
  return `${xml}</Relationships>`;
}

const WORKSHEET_PROLOG = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>';
const WORKSHEET_EPILOG = '</sheetData></worksheet>';
const FLUSH_AT = 1 << 18;

class PartBuilder {
  constructor(filePath, { compress, level }) {
    this.zip = new ZipWriter(filePath, { compress, level });
    this.sheetCount = 0;
    this.rows = 0;
    this.sheets = [];
    this.current = null;
  }

  openSheet(name, header, startIndex) {
    this.sheetCount++;
    const entry = `xl/worksheets/sheet${this.sheetCount}.xml`;
    const push = this.zip.beginEntry(entry);
    this.current = { name, entry, rows: 0, startIndex, push, pending: '', firstDataRow: header ? 2 : 1 };
    let head = WORKSHEET_PROLOG;
    if (header) head += serializeRow(1, header);
    this.#write(head);
  }

  #write(text) {
    const sheet = this.current;
    if (sheet.pending.length + text.length > FLUSH_AT && sheet.pending.length) {
      sheet.push(sheet.pending, false);
      sheet.pending = '';
    }
    sheet.pending += text;
  }

  addRow(values) {
    const sheet = this.current;
    const rowNumber = sheet.firstDataRow + sheet.rows;
    sheet.rows++;
    this.rows++;
    this.#write(serializeRow(rowNumber, values));
  }

  closeSheet() {
    const sheet = this.current;
    sheet.pending += WORKSHEET_EPILOG;
    sheet.push(sheet.pending, true);
    this.sheets.push({
      name: sheet.name,
      entry: sheet.entry,
      rows: sheet.rows,
      startIndex: sheet.startIndex,
      firstDataRow: sheet.firstDataRow,
    });
    this.current = null;
  }

  finish() {
    this.zip.writeText('xl/workbook.xml', workbookXml(this.sheets));
    this.zip.writeText('xl/_rels/workbook.xml.rels', workbookRelsXml(this.sheets));
    this.zip.writeText('xl/styles.xml', STYLES_XML);
    this.zip.writeText('[Content_Types].xml', contentTypesXml(this.sheets.length));
    this.zip.writeText('_rels/.rels', ROOT_RELS_XML);
    return this.zip.end();
  }

  abort() {
    this.zip.abort();
  }
}

function sheetNameFor(base, index) {
  const safe = String(base || 'Sheet').replace(/[\\/?*[\]:]/g, '_').slice(0, 24) || 'Sheet';
  return index === 0 ? safe : `${safe}_${index + 1}`;
}

/**
 * Write rows into one or more xlsx parts with bounded memory.
 *
 * @param {Iterable<Array<any>>|AsyncIterable<Array<any>>} rows
 * @param {object} options
 * @param {string} options.outDir Directory for the part files and manifest.
 * @param {number} [options.rowsPerFile=500000] Max data rows per xlsx file.
 * @param {number} [options.rowsPerSheet=500000] Max data rows per worksheet.
 * @param {string} [options.prefix='part'] File name prefix: `${prefix}-0001.xlsx`.
 * @param {string} [options.sheetName='Sheet1'] Base worksheet name.
 * @param {Array<any>|null} [options.header=null] Written as row 1 of every sheet, not counted as data.
 * @param {boolean} [options.compress=true]
 * @param {number} [options.level=1]
 * @param {(progress: { parts: number, rows: number, sheet: string }) => void} [options.onProgress]
 * @param {string} [options.manifestName='manifest.json']
 * @returns {Promise<object>} manifest
 */
export async function writeChunks(rows, options = {}) {
  const {
    outDir,
    rowsPerFile = 500_000,
    rowsPerSheet = 500_000,
    prefix = 'part',
    sheetName = 'Sheet1',
    header = null,
    compress = true,
    level = 1,
    onProgress = null,
    manifestName = 'manifest.json',
  } = options;

  if (!outDir) throw new Error('writeChunks: outDir is required');
  if (!(rowsPerFile > 0) || !(rowsPerSheet > 0)) throw new Error('writeChunks: rowsPerFile/rowsPerSheet must be positive');
  mkdirSync(outDir, { recursive: true });

  const parts = [];
  let part = null;
  let partIndex = 0;
  let sheetIndex = 0;
  let totalRows = 0;

  const openPart = () => {
    partIndex++;
    const fileName = `${prefix}-${String(partIndex).padStart(4, '0')}.xlsx`;
    part = { builder: new PartBuilder(join(outDir, fileName), { compress, level }), fileName };
  };

  const closePart = () => {
    if (!part) return;
    if (part.builder.current) part.builder.closeSheet();
    const summary = part.builder.finish();
    parts.push({
      file: part.fileName,
      bytes: summary.bytes,
      sha256: summary.sha256,
      rows: part.builder.rows,
      sheets: part.builder.sheets,
    });
    part = null;
  };

  const isAsync = rows && typeof rows[Symbol.asyncIterator] === 'function';
  const iterator = isAsync ? rows[Symbol.asyncIterator]() : rows[Symbol.iterator]();

  try {
    for (;;) {
      const step = await iterator.next();
      if (step.done) break;
      const values = step.value;
      if (!Array.isArray(values)) throw new TypeError('writeChunks: each row must be an array');

      if (!part) openPart();
      if (!part.builder.current) {
        part.builder.openSheet(sheetNameFor(sheetName, sheetIndex), header, totalRows);
        sheetIndex++;
      }
      part.builder.addRow(values);
      totalRows++;

      if (part.builder.current.rows >= rowsPerSheet) {
        part.builder.closeSheet();
        if (part.builder.rows >= rowsPerFile) closePart();
      } else if (part.builder.rows >= rowsPerFile) {
        closePart();
      }
      if (onProgress && (totalRows % 100_000 === 0)) {
        onProgress({ parts: parts.length + (part ? 1 : 0), rows: totalRows });
      }
    }
  } catch (err) {
    if (part) part.builder.abort();
    throw err;
  }

  if (part) closePart();

  const manifest = {
    format: 'sheetfold/1',
    version: VERSION,
    createdAt: new Date().toISOString(),
    rowsPerFile,
    rowsPerSheet,
    hasHeader: Boolean(header),
    columns: header ? Array.from(header, (v) => (v === null || v === undefined ? null : String(v))) : null,
    totalRows,
    parts,
  };
  if (manifestName) writeFileSync(join(outDir, manifestName), `${JSON.stringify(manifest, null, 2)}\n`);
  return manifest;
}
