// Streaming zip reading and writing on top of fflate.
// Reading: one pass over the file, an entry handler is invoked synchronously per chunk so the
// caller can process data without buffering the whole entry.
// Writing: entries are deflated and handed to a sink (fd) chunk by chunk, so memory stays flat.

import { createReadStream, openSync, writeSync, closeSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { Unzip, UnzipInflate, Zip, ZipDeflate, ZipPassThrough } from 'fflate';

/**
 * Scan a zip file once. `onEntry(name, chunk, final)` is called for every entry that the
 * `only` filter accepts; chunks are Uint8Array slices. Returns a plain map of collected
 * small entries when `collect` is provided.
 *
 * @param {string} filePath
 * @param {(name: string, chunk: Uint8Array, final: boolean) => void} onEntry
 * @param {{ only?: (name: string) => boolean, beforeChunk?: () => Promise<void> | void }} [options]
 */
export async function scanZip(filePath, onEntry, options = {}) {
  const { only = () => true, beforeChunk, chunkSize = 1 << 15 } = options;
  const unzip = new Unzip();
  unzip.register(UnzipInflate);

  let failure = null;

  unzip.onfile = (file) => {
    const wanted = only(file.name) !== false;
    file.ondata = (err, chunk, final) => {
      if (err) {
        failure = err;
        return;
      }
      if (!wanted) return;
      onEntry(file.name, chunk, final);
    };
    file.start();
  };

  const stream = createReadStream(filePath, { highWaterMark: chunkSize });
  try {
    for await (const buf of stream) {
      unzip.push(buf, false);
      if (failure) throw failure;
      if (beforeChunk) await beforeChunk();
    }
  } finally {
    stream.destroy();
  }
  unzip.push(new Uint8Array(0), true);
  if (failure) throw failure;
}

const textDecoder = new TextDecoder();

/** Read a single small entry (e.g. workbook.xml) into a string. */
export async function readZipEntryText(filePath, entryName) {
  let text = '';
  await scanZip(
    filePath,
    (_name, chunk, final) => {
      if (chunk && chunk.length) text += textDecoder.decode(chunk, { stream: !final });
    },
    { only: (name) => name === entryName },
  );
  return text;
}

/**
 * Streaming zip writer. Entries must be written one at a time, in order.
 */
export class ZipWriter {
  constructor(filePath, { compress = true, level = 1 } = {}) {
    this.filePath = filePath;
    this.fd = openSync(filePath, 'w');
    this.compress = compress;
    this.level = level;
    this.bytes = 0;
    this.hash = createHash('sha256');
    this.error = null;
    this.closed = false;
    this.zip = new Zip((err, data) => {
      if (err) {
        this.error = err;
        return;
      }
      if (data && data.length) {
        writeSync(this.fd, data);
        this.bytes += data.length;
        this.hash.update(data);
      }
    });
    this.active = null;
  }

  /** Start a new entry; returns a `push(chunkStringOrBytes, final)` function. */
  beginEntry(name) {
    if (this.active) throw new Error(`entry "${this.active.name}" is still open`);
    const file = this.compress
      ? new ZipDeflate(name, { level: this.level })
      : new ZipPassThrough(name);
    this.zip.add(file);
    this.active = { name, file };
    return (data, final = false) => {
      if (this.error) throw this.error;
      const bytes = typeof data === 'string'
        ? Buffer.from(data, 'utf8')
        : (data || new Uint8Array(0));
      file.push(bytes, final);
      if (this.error) throw this.error;
      if (final) this.active = null;
    };
  }

  /** Convenience: write a whole small entry in one go. */
  writeText(name, text) {
    const push = this.beginEntry(name);
    push(text, true);
  }

  /** Finish the archive and close the file descriptor. */
  end() {
    if (this.closed) return this.summary();
    this.error = null;
    this.zip.end();
    if (this.error) throw this.error;
    closeSync(this.fd);
    this.closed = true;
    this.result = { file: this.filePath, bytes: this.bytes, sha256: this.hash.digest('hex') };
    return this.result;
  }

  abort() {
    if (this.closed) return;
    try { this.zip.terminate?.(); } catch { /* ignore */ }
    try { closeSync(this.fd); } catch { /* ignore */ }
    this.closed = true;
  }

  summary() {
    return this.result || { file: this.filePath, bytes: this.bytes, sha256: null };
  }
}
