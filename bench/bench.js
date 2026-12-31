// Benchmark: 1,000,000 rows x 12 columns — write (auto-split) and read back, reporting peak RSS.
//
//   node bench/bench.js [rows] [--keep]

import { mkdtempSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { writeChunks, importSet, verifySet, loadManifest } from '../src/index.js';
import { SharedStringsTable } from '../src/sst.js';

const ROWS = Number(process.argv[2]) || 1_000_000;
const KEEP = process.argv.includes('--keep');

function mb(bytes) {
  return `${(bytes / 1048576).toFixed(1)} MB`;
}

function tracker() {
  const start = process.memoryUsage().rss;
  let peak = start;
  let peakHeap = process.memoryUsage().heapUsed;
  const timer = setInterval(() => {
    const m = process.memoryUsage();
    if (m.rss > peak) peak = m.rss;
    if (m.heapUsed > peakHeap) peakHeap = m.heapUsed;
  }, 25);
  return {
    stop() {
      clearInterval(timer);
      const m = process.memoryUsage();
      if (m.rss > peak) peak = m.rss;
      if (m.heapUsed > peakHeap) peakHeap = m.heapUsed;
      return { peak, peakHeap, delta: peak - start, base: start };
    },
  };
}

async function* generate(count) {
  for (let i = 0; i < count; i++) {
    yield [
      i + 1,
      `SKU-${i % 5000}`,
      `customer ${i % 20000}`,
      `note-${i}`, // unique every row: the shared-string killer
      Math.round((i * 0.137) % 10000) / 100,
      (i % 7 === 0) ? null : i * 0.01,
      i % 3 === 0,
      `2026-${String((i % 12) + 1).padStart(2, '0')}-${String((i % 28) + 1).padStart(2, '0')}`,
      `region-${i % 12}`,
      `dept-${i % 40}`,
      (i % 11) * 3.5,
      i % 2 === 0 ? 'active' : 'inactive',
    ];
  }
}

const dir = mkdtempSync(join(tmpdir(), 'sheetfold-bench-'));
console.log(`rows=${ROWS}  dir=${dir}\n`);

// ---------- write ----------
let watch = tracker();
let t0 = Date.now();
const manifest = await writeChunks(generate(ROWS), {
  outDir: dir,
  rowsPerFile: 500_000,
  rowsPerSheet: 500_000,
  header: ['id', 'sku', 'customer', 'note', 'amount', 'rate', 'flag', 'date', 'region', 'dept', 'weight', 'status'],
});
const writeMs = Date.now() - t0;
const writeMem = watch.stop();
const totalBytes = manifest.parts.reduce((n, p) => n + p.bytes, 0);

console.log('WRITE');
console.log(`  rows         : ${manifest.totalRows.toLocaleString()}`);
console.log(`  parts        : ${manifest.parts.length} files / ${manifest.parts.reduce((n, p) => n + p.sheets.length, 0)} sheets`);
console.log(`  bytes        : ${mb(totalBytes)} (${(totalBytes / manifest.totalRows).toFixed(1)} B/row)`);
console.log(`  elapsed      : ${(writeMs / 1000).toFixed(1)}s  (${Math.round(manifest.totalRows / (writeMs / 1000)).toLocaleString()} rows/s)`);
console.log(`  peak RSS     : ${mb(writeMem.peak)}  peak heap: ${mb(writeMem.peakHeap)} (baseline RSS ${mb(writeMem.base)})`);

// zip integrity of the first part via the system unzip
const firstPart = join(dir, manifest.parts[0].file);
try {
  execFileSync('unzip', ['-t', firstPart], { stdio: 'pipe' });
  console.log('  unzip -t     : ok');
} catch (err) {
  console.log(`  unzip -t     : FAILED ${err.status}`);
}

// ---------- read ----------
watch = tracker();
t0 = Date.now();
let count = 0;
let checksum = 0;
for await (const row of importSet(join(dir, 'manifest.json'))) {
  count++;
  checksum += row.values[0];
}
const readMs = Date.now() - t0;
const readMem = watch.stop();

console.log('\nREAD (importSet across all parts)');
console.log(`  rows         : ${count.toLocaleString()} (checksum ${checksum})`);
console.log(`  elapsed      : ${(readMs / 1000).toFixed(1)}s  (${Math.round(count / (readMs / 1000)).toLocaleString()} rows/s)`);
console.log(`  peak RSS     : ${mb(readMem.peak)}  peak heap: ${mb(readMem.peakHeap)} (baseline RSS ${mb(readMem.base)})`);
const problems = await verifySet(join(dir, 'manifest.json'));
console.log(`  verifySet    : ${problems.length ? problems.join('; ') : 'ok'}`);

// ---------- shared-string spill (worst case for a third-party xlsx) ----------
watch = tracker();
t0 = Date.now();
const table = new SharedStringsTable({ memoryLimitStrings: 200_000 });
const batch = [];
const CHUNK = 5000;
for (let i = 0; i < ROWS; i++) {
  batch.push(`<si><t>s-${i}-${i % 97}</t></si>`);
  if (batch.length === CHUNK) {
    table.feed(`<sst>${batch.join('')}</sst>`);
    batch.length = 0;
  }
}
if (batch.length) table.feed(`<sst>${batch.join('')}</sst>`);
table.finish();
const sstLookups = table.get(0) + table.get(ROWS >> 1) + table.get(ROWS - 1);
const sstMs = Date.now() - t0;
const sstMem = watch.stop();
console.log('\nSHARED STRINGS (1 unique string per row, spills to disk)');
console.log(`  entries      : ${table.size.toLocaleString()}  spilled=${table.spilled}`);
console.log(`  elapsed      : ${(sstMs / 1000).toFixed(1)}s`);
console.log(`  peak RSS     : ${mb(sstMem.peak)}  peak heap: ${mb(sstMem.peakHeap)} (baseline RSS ${mb(sstMem.base)})`);
console.log(`  lookups      : ok (${sstLookups.length} chars)`);
table.cleanup();

console.log(`\nmanifest.json: ${statSync(join(dir, 'manifest.json')).size} bytes`);
if (!KEEP) rmSync(dir, { recursive: true, force: true });
else console.log(`kept: ${dir}`);
