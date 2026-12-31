// Streaming xlsx reader: constant memory regardless of sheet size.
//
// Strategy: two sequential passes over the zip file (never the whole entry in memory).
//   Pass 1: xl/workbook.xml + xl/_rels/workbook.xml.rels (tiny) and xl/sharedStrings.xml,
//           which is streamed into a SharedStringsTable that spills to disk when large.
//   Pass 2: the chosen worksheet is fed chunk by chunk into a row parser; rows are yielded
//           through an async queue with backpressure.

import { closeSync, mkdtempSync, openSync, readFileSync, rmSync, writeSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { scanZip } from './zip.js';
import { decodeXml, getAttr, columnIndex } from './xml.js';
import { SharedStringsTable } from './sst.js';
import { AsyncQueue } from './queue.js';
import { detectFormat, isSupportedFormat, unsupportedFormatMessage } from './sniff.js';

const decoder = new TextDecoder();
const MAX_ROWS_PER_SHEET = 1_048_576;

/** Reject non-xlsx input with a message that says what the file really is and how to fix it. */
function assertSupported(path) {
  const format = detectFormat(path);
  if (isSupportedFormat(format)) return;
  const err = new Error(`sheetfold: ${unsupportedFormatMessage(path, format)}`);
  err.code = 'ERR_UNSUPPORTED_FORMAT';
  err.format = format;
  throw err;
}

/** Turn a path / Buffer / Blob / stream into a file path we can re-read. */
export async function materialize(input) {
  if (typeof input === 'string') {
    readFileSync(input, { flag: 'r' }); // fail early with a clear error
    assertSupported(input);
    return { path: input, cleanup: () => {} };
  }
  const tmpDir = mkdtempSync(join(tmpdir(), 'sheetfold-input-'));
  const path = join(tmpDir, 'input.xlsx');
  const cleanup = () => rmSync(tmpDir, { recursive: true, force: true });
  const fd = openSync(path, 'w');
  try {
    if (Buffer.isBuffer(input) || input instanceof Uint8Array) {
      writeSync(fd, input);
    } else if (input && typeof input.arrayBuffer === 'function') {
      writeSync(fd, new Uint8Array(await input.arrayBuffer()));
    } else if (input && typeof input[Symbol.asyncIterator] === 'function') {
      for await (const chunk of input) writeSync(fd, typeof chunk === 'string' ? Buffer.from(chunk) : chunk);
    } else if (input && typeof input[Symbol.iterator] === 'function') {
      for (const chunk of input) writeSync(fd, typeof chunk === 'string' ? Buffer.from(chunk) : chunk);
    } else {
      throw new TypeError('readRows: input must be a file path, Buffer, Blob, or readable stream');
    }
  } catch (err) {
    closeSync(fd);
    cleanup();
    throw err;
  }
  closeSync(fd);
  try {
    assertSupported(path);
  } catch (err) {
    cleanup();
    throw err;
  }
  return { path, cleanup };
}

function parseWorkbookSheets(xml) {
  const sheets = [];
  const re = /<sheet\b([^>]*?)\/?>/g;
  let match;
  while ((match = re.exec(xml)) !== null) {
    const attrs = match[1];
    const name = getAttr(attrs, 'name') ?? `Sheet${sheets.length + 1}`;
    const rId = getAttr(attrs, 'r:id') ?? getAttr(attrs, 'id');
    sheets.push({ name, rId });
  }
  return sheets;
}

function parseRelationships(xml) {
  const rels = new Map();
  const re = /<Relationship\b([^>]*?)\/?>/g;
  let match;
  while ((match = re.exec(xml)) !== null) {
    const id = getAttr(match[1], 'Id');
    const target = getAttr(match[1], 'Target');
    if (id && target) rels.set(id, target);
  }
  return rels;
}

function resolveTarget(target) {
  if (target.startsWith('/')) return target.slice(1);
  if (target.startsWith('xl/')) return target;
  return `xl/${target.replace(/^\.\//, '')}`;
}

function extractInlineString(inner) {
  let body = inner;
  if (body.includes('<rPh')) body = body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let out = '';
  const re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
  let match;
  while ((match = re.exec(body)) !== null) out += decodeXml(match[1]);
  return out;
}

class RowParser {
  constructor({ sst, emit }) {
    this.sst = sst;
    this.emit = emit;
    this.buf = '';
    this.rowCounter = 0;
  }

  pushText(text) {
    if (!text) return;
    this.buf += text;
    const re = /<row\b[^>]*\/>|<\/row>/g;
    let match;
    let last = 0;
    while ((match = re.exec(this.buf)) !== null) {
      const end = match.index + match[0].length;
      this.#parseRow(this.buf.slice(last, end));
      last = end;
    }
    if (last > 0) this.buf = this.buf.slice(last);
    else if (this.buf.length > (1 << 20)) {
      throw new Error('sheetfold: worksheet xml has a row larger than 1MB or is malformed');
    }
  }

  #parseRow(fragment) {
    const start = fragment.indexOf('<row');
    if (start === -1) return;
    const text = fragment.slice(start);
    const rowOpen = /^<row\b([^>]*?)\/?>/.exec(text);
    if (!rowOpen) return;
    const rowNumber = Number(getAttr(rowOpen[1], 'r')) || this.rowCounter + 1;
    this.rowCounter = rowNumber;
    const values = [];
    if (!rowOpen[0].endsWith('/>')) {
      const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      let nextCol = 0;
      let cell;
      while ((cell = cellRe.exec(text)) !== null) {
        const attrs = cell[1];
        const inner = cell[2] ?? '';
        const ref = getAttr(attrs, 'r');
        const index = ref ? columnIndex(ref) : nextCol;
        nextCol = index + 1;
        const type = getAttr(attrs, 't');
        let value;
        if (type === 'inlineStr') {
          value = extractInlineString(inner);
        } else {
          const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
          if (!v) continue; // empty cell / formula without cached value
          const raw = decodeXml(v[1]);
          if (type === 's') value = this.sst.get(Number(raw));
          else if (type === 'b') value = raw === '1' || raw === 'true';
          else if (type === 'e') value = raw;
          else if (type === 'str') value = raw;
          else {
            const num = Number(raw);
            value = raw === '' ? '' : (Number.isNaN(num) ? raw : num);
          }
        }
        if (value !== undefined) values[index] = value;
      }
    }
    this.emit({ rowNumber, values });
  }
}

/**
 * List the sheets of a workbook without reading any worksheet data.
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} input
 * @returns {Promise<Array<{ name: string, entry: string }>>}
 */
export async function listSheets(input) {
  const { path, cleanup } = await materialize(input);
  try {
    const parts = { workbook: '', rels: '' };
    await scanZip(
      path,
      (name, chunk, final) => {
        const text = decoder.decode(chunk, { stream: !final });
        if (name === 'xl/workbook.xml') parts.workbook += text;
        else if (name === 'xl/_rels/workbook.xml.rels') parts.rels += text;
      },
      { only: (name) => name === 'xl/workbook.xml' || name === 'xl/_rels/workbook.xml.rels' },
    );
    const sheets = parseWorkbookSheets(parts.workbook);
    const rels = parseRelationships(parts.rels);
    return sheets.map((sheet, index) => ({
      name: sheet.name,
      entry: (sheet.rId && rels.get(sheet.rId) && resolveTarget(rels.get(sheet.rId))) || `xl/worksheets/sheet${index + 1}.xml`,
    }));
  } finally {
    cleanup();
  }
}

/**
 * Stream the rows of a worksheet.
 *
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} input
 * @param {object} [options]
 * @param {number|string} [options.sheet=0] Sheet index or name.
 * @param {number} [options.limit=Infinity] Stop after N rows.
 * @param {number} [options.memoryLimitStrings=300000] Shared-string count before spilling to disk.
 * @param {number} [options.memoryLimitBytes=50331648] Shared-string bytes before spilling to disk.
 * @param {number} [options.highWater=2000] Row queue high-water mark.
 * @returns {AsyncGenerator<{ rowNumber: number, values: Array<any> }, void, void>}
 */
export async function* readRows(input, options = {}) {
  const {
    sheet = 0,
    limit = Infinity,
    memoryLimitStrings = 300_000,
    memoryLimitBytes = 48 << 20,
    highWater = 2000,
  } = options;

  const { path, cleanup } = await materialize(input);
  let sst = null;
  let stopped = false;
  let scanPromise = null;

  try {
    // ---- pass 1: workbook metadata + shared strings ----
    const meta = { workbook: '', rels: '', sst: new SharedStringsTable({ memoryLimitStrings, memoryLimitBytes }) };
    sst = meta.sst;
    await scanZip(
      path,
      (name, chunk, final) => {
        if (name === 'xl/sharedStrings.xml') meta.sst.push(chunk);
        else meta[name === 'xl/workbook.xml' ? 'workbook' : 'rels'] += decoder.decode(chunk, { stream: !final });
      },
      { only: (name) => name === 'xl/workbook.xml' || name === 'xl/_rels/workbook.xml.rels' || name === 'xl/sharedStrings.xml' },
    );
    meta.sst.finish();

    // ---- resolve the worksheet entry ----
    const sheets = parseWorkbookSheets(meta.workbook);
    const rels = parseRelationships(meta.rels);
    let entry;
    if (typeof sheet === 'number') {
      const ordered = sheets.map((s, i) => ({
        name: s.name,
        entry: (s.rId && rels.get(s.rId) && resolveTarget(rels.get(s.rId))) || `xl/worksheets/sheet${i + 1}.xml`,
      }));
      const picked = ordered[sheet];
      if (!picked) throw new Error(`sheetfold: sheet index ${sheet} out of range (workbook has ${ordered.length} sheets)`);
      entry = picked.entry;
    } else {
      const found = sheets.find((s) => s.name === sheet);
      if (!found) throw new Error(`sheetfold: sheet "${sheet}" not found (available: ${sheets.map((s) => s.name).join(', ')})`);
      entry = rels.get(found.rId);
      entry = entry ? resolveTarget(entry) : 'xl/worksheets/sheet1.xml';
    }

    // ---- pass 2: stream the worksheet ----
    const queue = new AsyncQueue(highWater);
    const parser = new RowParser({ sst: meta.sst, emit: (row) => queue.push(row) });
    const textDecoder = new TextDecoder();
    let pendingTexts = [];
    const SLICE = 1 << 13;
    scanPromise = scanZip(
      path,
      (_name, chunk, final) => {
        pendingTexts.push(textDecoder.decode(chunk, { stream: !final }));
      },
      {
        only: (name) => name === entry,
        beforeChunk: async () => {
          if (stopped) throw new AbortScan();
          if (!pendingTexts.length) return;
          const text = pendingTexts.length === 1 ? pendingTexts[0] : pendingTexts.join('');
          pendingTexts = [];
          // Feed the parser in slices so rows are produced slowly enough for the consumer
          // to keep up (bounded queue) instead of dumping a whole decompressed chunk at once.
          for (let i = 0; i < text.length; i += SLICE) {
            parser.pushText(text.slice(i, i + SLICE));
            if (stopped) throw new AbortScan();
            if (queue.buffer.length > highWater) await queue.drain();
            if (stopped) throw new AbortScan();
          }
        },
      },
    );
    scanPromise.then(
      () => queue.close(),
      (err) => queue.fail(err instanceof AbortScan ? new AbortScan() : err),
    );

    let yielded = 0;
    for await (const row of queue) {
      yield { rowNumber: row.rowNumber, values: row.values };
      if (++yielded >= limit) break;
    }

    if (yielded < limit) {
      // surface scan errors (e.g. corrupt zip) to the caller
      await scanPromise.catch((err) => {
        if (!(err instanceof AbortScan)) throw err;
      });
    }
  } finally {
    stopped = true;
    if (scanPromise) await scanPromise.catch(() => {});
    if (sst) sst.cleanup();
    cleanup();
  }
}

class AbortScan extends Error {
  constructor() {
    super('sheetfold: scan aborted');
    this.name = 'AbortScan';
  }
}

export const SHEET_ROW_LIMIT = MAX_ROWS_PER_SHEET;
export const decodeValue = decodeXml;
