// Shared string table (xl/sharedStrings.xml) with bounded memory.
//
// High-cardinality columns are the classic reason "streaming" xlsx readers still blow up:
// the shared-string table grows with the number of *unique* strings. Here the table lives in
// memory up to a configured budget and then spills to a temp file on disk; lookups keep an
// offset+length index (a few bytes per string) and read back from the file on demand.

import { closeSync, mkdtempSync, openSync, readSync, rmSync, writeSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { decodeText } from './xml.js';

const decoder = new TextDecoder();

/** Concatenate every <t> run inside a <si> element (rich text), ignoring phonetic runs. */
function extractSharedStringText(fragment) {
  let body = fragment;
  if (body.includes('<rPh')) body = body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  if (body.includes('<t/>')) body = body.replace(/<t\/>/g, '');
  let out = '';
  const re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
  let match;
  while ((match = re.exec(body)) !== null) out += decodeText(match[1]);
  return out;
}

export class SharedStringsTable {
  constructor({ memoryLimitStrings = 300_000, memoryLimitBytes = 48 << 20 } = {}) {
    this.memoryLimitStrings = memoryLimitStrings;
    this.memoryLimitBytes = memoryLimitBytes;
    this.strings = [];
    this.memBytes = 0;
    this.spilled = false;
    this.count = 0;
    this.offsets = null;
    this.lengths = null;
    this.capacity = 0;
    this.tmpDir = null;
    this.fd = -1;
    this.filePos = 0;
    this.writeBufs = [];
    this.writeBufBytes = 0;
    this.pending = '';
  }

  get size() {
    return this.count;
  }

  /** Feed a chunk of sharedStrings.xml (utf-8 bytes). */
  push(chunk) {
    this.feed(decoder.decode(chunk, { stream: true }));
  }

  /** Feeding text directly is handy for tests. */
  feed(text) {
    this.pending += text;
    let pos = 0;
    for (;;) {
      const start = this.pending.indexOf('<si', pos);
      if (start === -1) {
        pos = Math.max(pos, this.pending.length - 3);
        break;
      }
      // self-closing <si/> (empty string)
      const head = this.pending.slice(start, start + 200);
      const selfClosed = /^<si\b[^>]*\/>/.exec(head);
      if (selfClosed) {
        this.add('');
        pos = start + selfClosed[0].length;
        continue;
      }
      const close = this.pending.indexOf('</si>', start);
      if (close === -1) {
        pos = start;
        break;
      }
      this.add(extractSharedStringText(this.pending.slice(start, close + 5)));
      pos = close + 5;
    }
    this.pending = this.pending.slice(pos);
  }

  finish() {
    if (this.pending) {
      const rest = this.pending;
      this.pending = '';
      if (rest.includes('<si')) {
        // trailing fragment without </si> is malformed; salvage <t> text if any
        this.add(extractSharedStringText(rest));
      }
    }
    this.flush();
    return { size: this.count, spilled: this.spilled };
  }

  add(str) {
    if (!this.spilled && (this.count + 1 > this.memoryLimitStrings || this.memBytes + str.length * 2 > this.memoryLimitBytes)) {
      this.spill();
    }
    if (this.spilled) {
      this.writeToDisk(str, this.count);
    } else {
      this.strings.push(str);
      this.memBytes += str.length * 2;
    }
    this.count++;
  }

  get(index) {
    if (index < 0 || index >= this.count) return undefined;
    if (!this.spilled) return this.strings[index];
    const offset = this.offsets[index];
    const length = this.lengths[index];
    const buf = Buffer.allocUnsafe(length);
    if (length > 0) readSync(this.fd, buf, 0, length, offset);
    return buf.toString('utf8');
  }

  spill() {
    this.tmpDir = mkdtempSync(join(tmpdir(), 'sheetfold-sst-'));
    const file = join(this.tmpDir, 'shared-strings.bin');
    this.fd = openSync(file, 'w+');
    this.capacity = Math.max(1024, this.strings.length * 2);
    this.offsets = new Float64Array(this.capacity);
    this.lengths = new Uint32Array(this.capacity);
    const existing = this.strings;
    this.strings = null;
    this.memBytes = 0;
    this.spilled = true;
    this.count = 0;
    existing.forEach((str, i) => this.writeToDisk(str, i));
    this.count = existing.length;
    this.flush();
  }

  writeToDisk(str, index) {
    if (index >= this.capacity) {
      const nextCap = this.capacity * 2;
      const offsets = new Float64Array(nextCap);
      offsets.set(this.offsets);
      const lengths = new Uint32Array(nextCap);
      lengths.set(this.lengths);
      this.offsets = offsets;
      this.lengths = lengths;
      this.capacity = nextCap;
    }
    const buf = Buffer.from(str, 'utf8');
    this.offsets[index] = this.filePos;
    this.lengths[index] = buf.length;
    this.filePos += buf.length;
    if (buf.length) {
      this.writeBufs.push(buf);
      this.writeBufBytes += buf.length;
      if (this.writeBufBytes >= (1 << 20)) this.flush();
    }
  }

  flush() {
    if (!this.writeBufs.length) return;
    const merged = this.writeBufs.length === 1 ? this.writeBufs[0] : Buffer.concat(this.writeBufs, this.writeBufBytes);
    writeSync(this.fd, merged);
    this.writeBufs = [];
    this.writeBufBytes = 0;
  }

  cleanup() {
    if (this.fd >= 0) {
      try { closeSync(this.fd); } catch { /* ignore */ }
      this.fd = -1;
    }
    if (this.tmpDir) {
      try { rmSync(this.tmpDir, { recursive: true, force: true }); } catch { /* ignore */ }
      this.tmpDir = null;
    }
  }
}
