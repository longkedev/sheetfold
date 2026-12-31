// Read a multi-part set produced by writeChunks back as one logical, ordered row stream.

import { createHash } from 'node:crypto';
import { createReadStream, readFileSync, statSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { readRows } from './reader.js';

export function loadManifest(manifestPath) {
  return JSON.parse(readFileSync(manifestPath, 'utf8'));
}

/** Flatten a manifest into its sheet segments in logical order. */
export function segments(manifest) {
  const out = [];
  for (const part of manifest.parts) {
    for (const sheet of part.sheets) {
      out.push({
        part: part.file,
        sheet: sheet.name,
        rows: sheet.rows,
        startIndex: sheet.startIndex,
        firstDataRow: sheet.firstDataRow,
      });
    }
  }
  return out;
}

/** Map a global 0-based data row index back to { part, sheet, rowNumber }. */
export function locateRow(manifest, index) {
  for (const segment of segments(manifest)) {
    if (index >= segment.startIndex && index < segment.startIndex + segment.rows) {
      return {
        part: segment.part,
        sheet: segment.sheet,
        rowNumber: segment.firstDataRow + (index - segment.startIndex),
      };
    }
  }
  return null;
}

export async function sha256File(filePath) {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(filePath, { highWaterMark: 1 << 20 })) hash.update(chunk);
  return hash.digest('hex');
}

/**
 * Verify hashes and row counts of a manifest on disk. Returns a list of problems (empty = ok).
 */
export async function verifySet(manifestOrPath) {
  const manifest = typeof manifestOrPath === 'string' ? loadManifest(manifestOrPath) : manifestOrPath;
  const baseDir = typeof manifestOrPath === 'string' ? dirname(resolve(manifestOrPath)) : process.cwd();
  const problems = [];
  let total = 0;
  for (const part of manifest.parts) {
    const filePath = join(baseDir, part.file);
    let size;
    try {
      size = statSync(filePath).size;
    } catch {
      problems.push(`${part.file}: missing`);
      continue;
    }
    if (part.bytes !== undefined && size !== part.bytes) problems.push(`${part.file}: size ${size} != ${part.bytes}`);
    if (part.sha256) {
      const digest = await sha256File(filePath);
      if (digest !== part.sha256) problems.push(`${part.file}: sha256 mismatch`);
    }
    total += part.rows;
  }
  if (manifest.totalRows !== undefined && total !== manifest.totalRows) {
    problems.push(`totalRows ${total} != ${manifest.totalRows}`);
  }
  return problems;
}

/**
 * Stream all parts of a manifest as one logical sequence of rows.
 *
 * @param {string|object} manifestOrPath
 * @param {object} [options]
 * @param {boolean} [options.verify=false] Verify sha256 before reading each part.
 * @param {string} [options.baseDir] Directory holding the part files (default: manifest's dir).
 * @param {boolean} [options.skipHeader] Skip each sheet's header row (default: manifest.hasHeader).
 * @returns {AsyncGenerator<{ index: number, rowNumber: number, values: Array<any>, part: string, sheet: string }>}
 */
export async function* importSet(manifestOrPath, options = {}) {
  const manifest = typeof manifestOrPath === 'string' ? loadManifest(manifestOrPath) : manifestOrPath;
  const baseDir = options.baseDir ?? (typeof manifestOrPath === 'string' ? dirname(resolve(manifestOrPath)) : process.cwd());
  const skipHeader = options.skipHeader ?? manifest.hasHeader ?? false;

  for (const segment of segments(manifest)) {
    const filePath = join(baseDir, segment.part);
    if (options.verify) {
      const digest = await sha256File(filePath);
      const part = manifest.parts.find((p) => p.file === segment.part);
      if (part?.sha256 && digest !== part.sha256) throw new Error(`sheetfold: ${segment.part} failed sha256 verification`);
    }
    let localIndex = 0;
    for await (const row of readRows(filePath, { sheet: segment.sheet, ...options.readOptions })) {
      if (skipHeader && row.rowNumber === (manifest.hasHeader ? 1 : -1)) continue;
      const index = segment.startIndex + localIndex;
      yield {
        index,
        rowNumber: row.rowNumber,
        values: row.values,
        part: segment.part,
        sheet: segment.sheet,
      };
      localIndex++;
    }
  }
}
