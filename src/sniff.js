// Identify what a spreadsheet-looking file actually is, by magic bytes (and, for zip
// containers, the central directory) — never by file extension. Old tools routinely ship
// HTML tables, RTF or plain text renamed to .xls, so the extension is only a hint.
//
// This exists so that a wrong input fails with an actionable message instead of
// "sheet index 0 out of range (workbook has 0 sheets)".

import { closeSync, fstatSync, openSync, readSync } from 'node:fs';
import { inflateRawSync } from 'node:zlib';

const OLE2 = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const EOCD_SIG = 0x06054b50; // PK\x05\x06
const CDFH_SIG = 0x02014b50; // PK\x01\x02

function readAt(fd, position, length) {
  const buf = Buffer.alloc(length);
  const read = readSync(fd, buf, 0, length, position);
  return read === length ? buf : buf.subarray(0, read);
}

/** Central directory entries: name + location, no decompression involved. */
function zipEntries(fd, size) {
  const tailLen = Math.min(size, 65_560);
  const tail = readAt(fd, size - tailLen, tailLen);
  let eocd = -1;
  for (let i = tail.length - 22; i >= 0; i--) {
    if (tail.readUInt32LE(i) === EOCD_SIG) {
      eocd = i;
      break;
    }
  }
  if (eocd === -1) return null;
  const cdSize = tail.readUInt32LE(eocd + 12);
  const cdOffset = tail.readUInt32LE(eocd + 16);
  if (cdOffset === 0xffffffff || cdSize === 0xffffffff || cdOffset + cdSize > size || cdSize > 4 << 20) {
    return null; // zip64 or absurd directory: caller falls back to "zip"
  }
  const cd = readAt(fd, cdOffset, cdSize);
  const entries = [];
  let p = 0;
  while (p + 46 <= cd.length && cd.readUInt32LE(p) === CDFH_SIG) {
    const nameLen = cd.readUInt16LE(p + 28);
    const extraLen = cd.readUInt16LE(p + 30);
    const commentLen = cd.readUInt16LE(p + 32);
    entries.push({
      name: cd.toString('utf8', p + 46, p + 46 + nameLen),
      method: cd.readUInt16LE(p + 10),
      compSize: cd.readUInt32LE(p + 20),
      offset: cd.readUInt32LE(p + 42),
    });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

/** Inflate one small entry from the central directory (used for `_rels/.rels`). */
function readZipEntry(fd, entry) {
  const lh = readAt(fd, entry.offset, 30);
  if (lh.length < 30 || lh.readUInt32LE(0) !== 0x04034b50) return null;
  const nameLen = lh.readUInt16LE(26);
  const extraLen = lh.readUInt16LE(28);
  const data = readAt(fd, entry.offset + 30 + nameLen + extraLen, entry.compSize);
  try {
    if (entry.method === 0) return data;
    if (entry.method === 8) return inflateRawSync(data);
  } catch {
    return null;
  }
  return null;
}

/**
 * Zip archives that are not the conventional layout: follow the package-level
 * officeDocument relationship to see whether a workbook (.xml / .bin) is inside,
 * whatever its name or directory.
 */
function classifyZipPackage(fd, entries) {
  const rootRels = entries.find((e) => e.name === '_rels/.rels');
  if (!rootRels) return 'zip';
  const buf = readZipEntry(fd, rootRels);
  if (!buf) return 'zip';
  const xml = buf.toString('utf8');
  const re = /<Relationship\b([^>]*?)\/?>/g;
  let match;
  let target = null;
  while ((match = re.exec(xml)) !== null) {
    const attrs = match[1];
    const type = /\bType="([^"]*)"/.exec(attrs)?.[1] ?? '';
    const tg = /\bTarget="([^"]*)"/.exec(attrs)?.[1];
    if (tg && type.toLowerCase().endsWith('/officedocument')) {
      target = tg.replace(/\\/g, '/').replace(/^\/+/, '');
      break;
    }
  }
  if (!target) return 'zip';
  const lower = target.toLowerCase();
  if (lower.endsWith('.bin')) return 'xlsb';
  if (lower.endsWith('.xml')) {
    return entries.some((e) => e.name.endsWith('vbaProject.bin')) ? 'xlsm' : 'xlsx';
  }
  return 'zip';
}

function classifyZip(names) {
  if (!names) return 'zip';
  const set = new Set(names);
  if (set.has('xl/workbook.xml')) {
    return [...names].some((n) => n.endsWith('vbaProject.bin')) ? 'xlsm' : 'xlsx';
  }
  if (set.has('xl/workbook.bin')) return 'xlsb';
  if (set.has('word/document.xml')) return 'docx';
  if (set.has('ppt/presentation.xml')) return 'pptx';
  if (set.has('content.xml') && (set.has('mimetype') || set.has('styles.xml'))) return 'ods';
  return 'zip';
}

function classifyOle2(fd, size) {
  // OLE2 holds .xls, .doc and .ppt alike; the directory stores stream names as UTF-16LE.
  // Scanning the first 64KB is a heuristic (directory sectors usually sit near the start).
  const probe = readAt(fd, 0, Math.min(size, 64 << 10));
  const needles = [
    ['Workbook', Buffer.from('W\0o\0r\0k\0b\0o\0o\0k\0', 'latin1')],
    ['Book', Buffer.from('B\0o\0o\0k\0', 'latin1')],
    ['WordDocument', Buffer.from('W\0o\0r\0d\0D\0o\0c\0u\0m\0e\0n\0t\0', 'latin1')],
    ['PowerPoint Document', Buffer.from('P\0o\0w\0e\0r\0P\0o\0i\0n\0t\0 \0D\0o\0c\0u\0m\0e\0n\0t\0', 'latin1')],
  ];
  for (const [kind, needle] of needles) {
    if (probe.includes(needle)) {
      if (kind === 'WordDocument') return 'doc';
      if (kind === 'PowerPoint Document') return 'ppt';
      return 'xls';
    }
  }
  return 'ole2';
}

function classifyText(head) {
  const text = head.toString('utf8').replace(/^\uFEFF/, '').trimStart();
  if (text.startsWith('{\\rtf')) return 'rtf';
  if (text.startsWith('<')) {
    const lower = text.slice(0, 4096).toLowerCase();
    if (lower.includes('urn:schemas-microsoft-com:office:spreadsheet')) return 'spreadsheetml';
    if (lower.startsWith('<?xml') || lower.startsWith('<!doctype') || lower.includes('<html') || lower.includes('<table')) return 'html';
    return 'xml';
  }
  // plain text: tell CSV-ish from TSV-ish so the error can point at the right CLI path
  const newline = text.indexOf('\n');
  const firstLine = newline === -1 ? text : text.slice(0, newline);
  const tabs = (firstLine.match(/\t/g) || []).length;
  const commas = (firstLine.match(/,/g) || []).length;
  if (tabs > commas) return 'tsv';
  return 'csv';
}

/**
 * Detect the real format of a file.
 * @param {string} filePath
 * @returns {'xlsx'|'xlsm'|'xls'|'ods'|'docx'|'pptx'|'csv'|'tsv'|'html'|'rtf'|'spreadsheetml'|'xml'|'zip'|'ole2'|'doc'|'ppt'|'empty'|'binary'}
 */
export function detectFormat(filePath) {
  const fd = openSync(filePath, 'r');
  try {
    const size = fstatSync(fd).size;
    if (size === 0) return 'empty';
    const head = readAt(fd, 0, Math.min(size, 512));
    if (head.length >= 8 && head.subarray(0, 8).equals(OLE2)) return classifyOle2(fd, size);
    if (head.length >= 4 && head[0] === 0x50 && head[1] === 0x4b) {
      // PK\x03\x04 (local header), PK\x05\x06 (empty archive), PK\x07\x08 (spanned)
      const entries = zipEntries(fd, size);
      const cls = classifyZip(entries ? entries.map((e) => e.name) : null);
      if (cls === 'zip' && entries && entries.some((e) => e.name === '_rels/.rels')) {
        return classifyZipPackage(fd, entries);
      }
      return cls;
    }
    if (head.includes(0)) return 'binary';
    return classifyText(head);
  } finally {
    closeSync(fd);
  }
}

const SUPPORTED = new Set(['xlsx', 'xlsm']);

/** Formats sheetfold accepts for reading (xlsm is plain OOXML + a macro part we ignore). */
export function isSupportedFormat(format) {
  return SUPPORTED.has(format);
}

/** Human explanation for a rejected file; the caller throws it as an Error. */
export function unsupportedFormatMessage(filePath, format) {
  switch (format) {
    case 'xls':
    case 'ole2':
      return (
        `${filePath} is a legacy Excel 97-2003 binary (${format === 'xls' ? 'BIFF8 .xls' : 'OLE2 compound file'}), which sheetfold does not read. ` +
        `An .xls sheet holds at most 65,536 rows x 256 columns, so it cannot carry the large datasets sheetfold exists for. ` +
        `Convert it once: \`soffice --headless --convert-to xlsx --outdir out ${filePath}\`, then pass the .xlsx.`
      );
    case 'xlsb':
      return (
        `${filePath} is an Excel binary workbook (.xlsb): same zip container as .xlsx, but worksheets are binary records, not XML. ` +
        `Convert it once: \`soffice --headless --convert-to xlsx --outdir out ${filePath}\`.`
      );
    case 'doc':
    case 'ppt':
    case 'docx':
    case 'pptx':
      return `${filePath} is a ${format} document, not a spreadsheet.`;
    case 'ods':
      return (
        `${filePath} is an OpenDocument spreadsheet (.ods), not supported yet. ` +
        `Convert it once: \`soffice --headless --convert-to xlsx --outdir out ${filePath}\`.`
      );
    case 'html':
    case 'rtf':
    case 'spreadsheetml':
    case 'xml':
      return (
        `${filePath} is really ${format.toUpperCase()} text (common for "xls" exports from old systems), not a zip-based workbook. ` +
        `Save/export it as CSV and use \`sheetfold split ${filePath} --format csv\`, or open it in Excel and save as .xlsx.`
      );
    case 'csv':
    case 'tsv':
      return (
        `${filePath} is plain ${format.toUpperCase()} text, not .xlsx. ` +
        `Use \`sheetfold split ${filePath} --out out\` (the importer path), or parseCsv() from the API.`
      );
    case 'empty':
      return `${filePath} is empty.`;
    case 'zip':
      return `${filePath} is a zip archive but not an Excel workbook (no xl/workbook.xml inside).`;
    case 'binary':
      return `${filePath} is binary data that matches no known spreadsheet format.`;
    default:
      return `${filePath} has an unsupported format (${format}). sheetfold reads .xlsx and .xlsm.`;
  }
}
