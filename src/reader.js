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
import { scanZip, readZipEntryText } from './zip.js';
import { decodeXml, decodeText, getAttr, columnIndex } from './xml.js';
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
    if (!id) continue;
    rels.set(id, {
      target: getAttr(match[1], 'Target') ?? '',
      type: getAttr(match[1], 'Type') ?? '',
    });
  }
  return rels;
}

function resolveTarget(target, baseDir = 'xl') {
  const t = target.replace(/\\/g, '/');
  if (t.startsWith('/')) return t.replace(/^\/+/, '');
  if (baseDir === '.' || baseDir === '') return t;
  if (t.startsWith(`${baseDir}/`)) return t;
  if (t.startsWith('xl/')) return t;
  return `${baseDir}/${t.replace(/^\.\//, '')}`;
}

const WORKBOOK_PART_RE = /(^|\/)workbook[^/]*\.xml(\.rels)?$/i;

/** Decide which collected parts are the workbook and its rels (handles renamed / root paths). */
function resolveParts(collected) {
  let workbookPath = null;
  const rootRels = collected.get('_rels/.rels') || '';
  for (const rel of parseRelationships(rootRels).values()) {
    if (rel.type.toLowerCase().endsWith('/officedocument') && rel.target) {
      const candidate = rel.target.replace(/\\/g, '/').replace(/^\/+/, '');
      if (candidate.toLowerCase().endsWith('.xml')) workbookPath = candidate;
      break;
    }
  }
  if (!workbookPath) {
    if (collected.has('xl/workbook.xml')) workbookPath = 'xl/workbook.xml';
    else if (collected.has('workbook.xml')) workbookPath = 'workbook.xml';
    else workbookPath = 'xl/workbook.xml';
  }
  const slash = workbookPath.lastIndexOf('/');
  const dir = slash === -1 ? '.' : workbookPath.slice(0, slash);
  const base = workbookPath.slice(slash + 1);
  const relsPath = `${dir === '.' ? '' : `${dir}/`}_rels/${base}.rels`;
  return { workbookPath, relsPath, dir };
}

/**
 * Single pass over the zip collecting the small package parts (root rels, workbook, workbook
 * rels) plus streaming sharedStrings chunks to `onSstChunk`. Conventional files cost no extra
 * pass: the filter accepts both the standard xl/workbook.xml layout and any workbook*.xml name
 * so the officeDocument relationship can be followed afterwards.
 */
async function scanSmallParts(path, onSstChunk) {
  const collected = new Map();
  await scanZip(
    path,
    (name, chunk, final) => {
      if (SHARED_STRINGS_RE.test(name)) {
        if (onSstChunk) onSstChunk(chunk);
        return;
      }
      collected.set(name, (collected.get(name) ?? '') + decoder.decode(chunk, { stream: !final }));
    },
    {
      only: (name) => name === '_rels/.rels' || SHARED_STRINGS_RE.test(name) || WORKBOOK_PART_RE.test(name),
    },
  );
  const resolved = resolveParts(collected);
  // exotic part names (not matching workbook*.xml) are fetched in a targeted second pass
  let workbookXml = collected.get(resolved.workbookPath);
  if (workbookXml === undefined) workbookXml = await readZipEntryText(path, resolved.workbookPath);
  let relsXml = collected.get(resolved.relsPath);
  if (relsXml === undefined) relsXml = await readZipEntryText(path, resolved.relsPath);
  return { ...resolved, workbookXml, relsXml };
}

function buildSheets(workbookXml, relsXml, dir) {
  const sheets = parseWorkbookSheets(workbookXml);
  const rels = parseRelationships(relsXml);
  const prefix = dir === '.' ? '' : `${dir}/`;
  return sheets.map((sheet, index) => {
    const rel = sheet.rId ? rels.get(sheet.rId) : undefined;
    const relType = (rel && rel.type ? rel.type : '').toLowerCase();
    let type = 'worksheet';
    if (relType.endsWith('/chartsheet')) type = 'chartsheet';
    else if (relType.endsWith('/dialogsheet')) type = 'dialogsheet';
    else if (relType.endsWith('/macrosheet') || relType.endsWith('/intlmacrosheet')) type = 'macrosheet';
    const entry = rel && rel.target
      ? resolveTarget(rel.target, dir)
      : `${prefix}worksheets/sheet${index + 1}.xml`;
    return { name: sheet.name, entry, type };
  });
}

const SHARED_STRINGS_RE = /(^|\/)sharedstrings\.xml$/i;

function extractInlineString(inner) {
  let body = inner;
  if (body.includes('<rPh')) body = body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let out = '';
  const re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
  let match;
  while ((match = re.exec(body)) !== null) out += decodeText(match[1]);
  return out;
}

function round10(x) {
  return Math.round(x * 1e10) / 1e10;
}

/** ISO 8601 date/time cell (t="d") -> Excel serial number in the workbook's date system. */
function isoDateToSerial(raw, date1904) {
  const trimmed = raw.trim();
  if (/^\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?$/.test(trimmed)) {
    const parts = trimmed.split(':').map(Number);
    return round10((parts[0] * 3600 + parts[1] * 60 + (parts[2] ?? 0)) / 86400);
  }
  const iso = trimmed.endsWith('Z') || /[+-]\d{2}:?\d{2}$/.test(trimmed) ? trimmed : `${trimmed}Z`;
  const ms = Date.parse(iso);
  if (!Number.isFinite(ms)) return raw;
  return round10(ms / 86400000 + (date1904 ? 24107 : 25569));
}

class RowParser {
  constructor({ sst, emit, date1904 = false }) {
    this.sst = sst;
    this.emit = emit;
    this.buf = '';
    this.rowCounter = 0;
    this.date1904 = date1904;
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
          const raw = decodeText(v[1]);
          if (type === 's') value = this.sst.get(Number(raw));
          else if (type === 'd') value = isoDateToSerial(raw, this.date1904);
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
    const { workbookXml, relsXml, dir } = await scanSmallParts(path, null);
    return buildSheets(workbookXml, relsXml, dir)
      .filter((sheet) => sheet.type === 'worksheet')
      .map((sheet) => ({ name: sheet.name, entry: sheet.entry }));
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
    const meta = { sst: new SharedStringsTable({ memoryLimitStrings, memoryLimitBytes }) };
    sst = meta.sst;
    const { workbookXml, relsXml, dir } = await scanSmallParts(path, (chunk) => meta.sst.push(chunk));
    meta.sst.finish();
    const date1904 = /<workbookPr\b[^>]*\bdate1904="(?:1|true)"/i.test(workbookXml);

    // ---- resolve the worksheet entry ----
    const allSheets = buildSheets(workbookXml, relsXml, dir);
    const worksheets = allSheets.filter((s) => s.type === 'worksheet');
    let entry;
    if (typeof sheet === 'number') {
      const picked = worksheets[sheet];
      if (!picked) throw new Error(`sheetfold: sheet index ${sheet} out of range (workbook has ${worksheets.length} worksheets)`);
      entry = picked.entry;
    } else {
      const found = worksheets.find((s) => s.name === sheet);
      if (!found) {
        const other = allSheets.find((s) => s.name === sheet);
        if (other) throw new Error(`sheetfold: sheet "${sheet}" is a ${other.type}, not a worksheet (it has no cells)`);
        throw new Error(`sheetfold: sheet "${sheet}" not found (available: ${worksheets.map((s) => s.name).join(', ')})`);
      }
      entry = found.entry;
    }

    // ---- pass 2: stream the worksheet ----
    const queue = new AsyncQueue(highWater);
    const parser = new RowParser({ sst: meta.sst, emit: (row) => queue.push(row), date1904 });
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
