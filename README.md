# sheetfold

Bounded-memory xlsx streaming for Node.js, with **automatic splitting into parts (files & sheets)**, a manifest, and row-level addressing for error receipts.

> The pain it targets: importing/exporting millions of rows without OOM, and without a human manually cutting one big file into fixed-size chunks and importing them one by one.

> PHP port: [`sheetfold-php`](https://github.com/longkedev/sheetfold-php) — same bounded-memory streaming and the same `sheetfold/1` manifest; part sets written by either runtime can be imported by the other.

## Install

Requires **Node.js 20+**. ESM only (`import`; from CommonJS use `const { writeChunks } = await import('sheetfold')`). The only runtime dependency is `fflate`.

```bash
# Not on npm yet — install from GitHub:
npm install github:longkedev/sheetfold
# once published:
npm install sheetfold
```

## Quick start

```js
import { writeChunks, importSet } from 'sheetfold';

// Export: 1,000,000 rows -> part-0001.xlsx, part-0002.xlsx + manifest.json
await writeChunks(rows, { outDir: './out', rowsPerFile: 500_000, rowsPerSheet: 500_000, header });

// Import: read all parts back as one ordered stream of rows
for await (const { index, rowNumber, values, part, sheet } of importSet('./out/manifest.json')) {
  // index:    0-based global row index across all parts
  // part/sheet/rowNumber: where the row lives -> build an error receipt
}
```

```bash
sheetfold split big.csv --out ./out --rows-per-file 500000 --rows-per-sheet 500000
sheetfold verify ./out/manifest.json     # hashes, sizes, row counts, index continuity
sheetfold read ./out/part-0001.xlsx --limit 5
```

## Usage

### 1. Split a CSV / JSONL file into importable parts (CLI, no code)

```bash
sheetfold split orders.csv \
  --out ./orders-parts \
  --rows-per-file 500000 \
  --rows-per-sheet 200000

# output:
# rows      : 1000000
# parts     : 2
# sheets    : 6
# bytes     : 86097000
# elapsed   : 18.7s
# manifest  : /abs/path/orders-parts/manifest.json
```

The first row of a CSV is used as the header (written as row 1 of every sheet, excluded from data counts). For a headerless CSV pass `--no-header`; `.tsv` files are split on tabs automatically; `.jsonl` / `.ndjson` / `.json` files are read one JSON array or object per line (object keys of the first line become the header). Use `--format csv|jsonl` to override the extension. The input is streamed; the file is never loaded into memory.

### 2. Export rows from your application

`writeChunks` accepts any sync or async iterable of arrays and returns a manifest object (and writes `manifest.json`):

```js
import { writeChunks } from 'sheetfold';

async function* orders() {
  let lastId = 0;
  for (;;) {
    const batch = await db.query(
      'select id, customer, city, amount, created_at from orders where id > ? order by id limit 5000',
      [lastId],
    );
    if (batch.length === 0) break;
    for (const r of batch) {
      lastId = r.id;
      yield [r.id, r.customer, r.city, r.amount, r.created_at]; // array = one row
    }
  }
}

const manifest = await writeChunks(orders(), {
  outDir: './export/orders',
  header: ['id', 'customer', 'city', 'amount', 'created_at'],
  rowsPerFile: 500_000,   // close a part file at 500k data rows
  rowsPerSheet: 200_000,  // start a new worksheet inside it every 200k rows
  onProgress: ({ parts, rows }) => console.log(`${rows} rows, ${parts} part(s) open`),
});

console.log(manifest.totalRows, manifest.parts.map((p) => `${p.file} (${p.rows} rows, ${p.bytes} bytes)`));
```

Cell value handling on write:

| JS value | Written as |
|---|---|
| finite `number` | numeric cell |
| `boolean` | boolean cell (`t="b"`) |
| `Date` | Excel serial number with a `yyyy-mm-dd hh:mm:ss` format applied |
| `string` / anything else | inline string (`String(value)`), truncated to Excel's 32,767-character cell limit |
| `null`, `undefined`, `''` | empty cell (omitted from XML) |

Rows do not have to be rectangular; short rows are fine, and `header` can have fewer/more cells than data rows. Each part stays at or below `rowsPerFile` rows; a sheet is closed when it reaches `rowsPerSheet` rows or when its part file is closed. A single part must stay under 4 GB (Zip64 is not implemented), so keep `rowsPerFile` sensible for your row width.

### 3. Read an existing `.xlsx` / `.xlsm` without loading it

```js
import { readRows, listSheets } from 'sheetfold';

console.log(await listSheets('big.xlsx')); // [{ name: 'Sheet1', entry: 'xl/worksheets/sheet1.xml' }, ...]

for await (const { rowNumber, values } of readRows('big.xlsx', { sheet: 'Sheet1', limit: 5 })) {
  console.log(rowNumber, values);
}

// whole sheet, bounded memory
let count = 0;
for await (const { rowNumber, values } of readRows('big.xlsx', { sheet: 0 })) {
  count++;
  // ... handle row
}
```

`values` is an array indexed by 0-based column. It is **sparse** in Node (empty cells are holes, so `values[3]` may be `undefined` while the row has 5 columns; use `values.length` only as the highest populated index + 1). Reads return:

- numbers as `number`, booleans as `boolean`, inline/shared strings as `string`
- dates as Excel **serial numbers** (both numeric date cells and ISO 8601 `t="d"` cells; the reader does not apply number formats)
- error values (`#DIV/0!`, `#N/A`, …) as strings; formula cells yield their cached value (formulas themselves are not preserved)
- `rowNumber` is the **original 1-based sheet row number**, so sparse rows with gaps keep their real position (a single cell at row 1,048,576 yields one row with `rowNumber: 1048576`, not a million rows)

`input` may be a file path, `Buffer` / `Uint8Array`, `Blob`, or an async iterable of `Uint8Array`/strings (e.g. an HTTP upload stream). Non-path inputs are buffered to a temp file once because reading needs two passes over the zip. Breaking out of `for await` early cleans up the temp file and parser state.

Sheet selection: `sheet: 0` (default) is the first worksheet; pass a name to select by exact worksheet name. Chartsheets, dialog sheets and macro sheets are not listed and reading one by name throws a descriptive error. The same is true for an out-of-range index.

### 4. Re-import a part set as one logical table

```js
import { writeFile } from 'node:fs/promises';
import { importSet, verifySet, locateRow, loadManifest } from 'sheetfold';

const manifestPath = './out/manifest.json';

const problems = await verifySet(manifestPath);
if (problems.length) throw new Error(`part set is damaged: ${problems.join('; ')}`);

const manifest = loadManifest(manifestPath);
const errors = [];

for await (const { index, rowNumber, values, part, sheet } of importSet(manifestPath)) {
  try {
    await db.insert('orders', values);
  } catch (e) {
    // locateRow maps a global row index back to its part/sheet/rowNumber
    errors.push({ index, rowNumber, part, sheet, error: e.message, ...locateRow(manifest, index) });
  }
}

await writeFile('import-errors.json', JSON.stringify(errors, null, 2));
console.log(`checked ${manifest.totalRows} rows, ${errors.length} failed`);
```

`importSet(manifestOrPath, options)`:

| Option | Default | Meaning |
|---|---|---|
| `verify` | `false` | Verify each part's sha256 before reading it (throws if a hash mismatches). |
| `baseDir` | directory of the manifest | Where the `part-*.xlsx` files live (use when the manifest came from elsewhere). |
| `skipHeader` | `manifest.hasHeader` | Skip row 1 of each sheet (the header). Set `false` to receive header rows as data. |
| `readOptions` | `{}` | Extra options passed to `readRows` for each sheet (`memoryLimitStrings`, `memoryLimitBytes`, `highWater`). Do not pass `sheet`; it is set per segment. |

The generated manifest (`sheetfold/1`, shared with the PHP edition) records `parts[].file/bytes/sha256/rows` and `parts[].sheets[].{name,entry,rows,startIndex,firstDataRow}`, plus `totalRows`, `columns` and `hasHeader`. `locateRow(manifest, index)` returns `{ part, sheet, rowNumber }` or `null`; `rowNumber` is the row number inside that sheet's file, which is exactly what you need in an error receipt telling an operator where to fix a cell. `verifySet` checks file existence, byte sizes, sha256 and the sum of part row counts; the `sheetfold verify` CLI additionally streams every row to confirm index continuity.

`importSet` reads parts sequentially in manifest order; you can also stream a single part directly with `readRows` if you only need one file.

### 5. Low-level helpers

| Export | Purpose |
|---|---|
| `parseCsv(source, { delimiter })` | Async generator of string arrays from a path-independent source: string, `Buffer`, or async iterable of strings/bytes. Handles quotes, doubled quotes, embedded newlines, CRLF and a UTF-8 BOM. |
| `detectFormat(path)` | Returns the real format from magic bytes: `xlsx`, `xlsm`, `xls`, `xlsb`, `ods`, `csv`, `tsv`, `html`, `rtf`, `spreadsheetml`, `xml`, `docx`, `pptx`, `zip`, `ole2`, `empty`, `binary`, …. |
| `SharedStringsTable({ memoryLimitStrings, memoryLimitBytes })` | Used internally by `readRows`; exposed for custom pipelines. `push(chunk)`/`feed(text)`/`get(i)`/`finish()`/`cleanup()`; spills to a temp file once over budget. |
| `materialize(input)`, `SHEET_ROW_LIMIT` | Turn any supported input into a temp file path, and Excel's 1,048,576-row sheet limit constant. |
| `ZipWriter`, `scanZip`, `readZipEntryText` | Low-level streaming zip reader/writer used by the higher-level APIs. |

### 6. Errors and unsupported formats

`readRows` / `listSheets` reject unsupported inputs before reading anything. In Node the error has `error.code === 'ERR_UNSUPPORTED_FORMAT'` and `error.format` set to the detected format; the message explains what the file really is and how to convert it (`soffice --headless --convert-to xlsx`). A mislabelled `.xls` that is actually HTML/RTF/CSV is detected and refused rather than silently returning garbage. To branch without throwing, call `detectFormat(path)` (or import `isSupportedFormat` from `src/sniff.js`) first. See "Formats" below for the full table.

`writeChunks` throws `TypeError` if a row is not an array and `Error` when `outDir` is missing or the split sizes are not positive. If a row source or cell value throws mid-write, the current part is aborted and the error propagates; a partially written `part-*.xlsx` from that run is incomplete and should be deleted and regenerated (the PHP edition removes it automatically). No `manifest.json` is written on a failed run.

## CLI reference

```bash
sheetfold split <input.csv|input.tsv|input.jsonl> [options]
  --out <dir>             output directory (default: <input>-sheetfold)
  --rows-per-file <n>     max data rows per xlsx file (default 500000)
  --rows-per-sheet <n>    max data rows per worksheet (default 500000)
  --prefix <name>         file prefix, produces <name>-0001.xlsx (default "part")
  --sheet-name <name>     base sheet name (default "Sheet1"; later sheets get _2, _3, …)
  --level <0-9>           deflate level (default 1; 0 = store)
  --format <csv|jsonl>    force input format (default: by extension; .tsv = tab CSV)
  --no-header             CSV has no header row

sheetfold read <file.xlsx> [--sheet <name|index>] [--limit <n>] [--json]
  tab-separated rows to stdout; --json prints one JSON array per row;
  a summary line ("rows: N") goes to stderr

sheetfold sheets <file.xlsx>
  prints "<sheet name>\t<zip entry>" for each worksheet

sheetfold verify <manifest.json>
  checks sizes, sha256 and that the row stream is gap-free; exit code 1 on failure
```

When running from a checkout without installing: `node bin/sheetfold.js split …`.

## Common recipes

**Replacing the manual split-and-import workflow.** Run `sheetfold split` on the export from the old system, keep `manifest.json` with the parts, and hand the directory to the importer. The importer calls `importSet` once and gets the original global order back — no "which file was I on?" state, and `verifySet` tells it whether a part was truncated or modified in transit.

**Error receipts an operator can act on.** Store `{ index, part, sheet, rowNumber }` (or the result of `locateRow`) for each rejected row. `part` + `sheet` + `rowNumber` points to the exact cell in the split workbook; `index` is the row's position in the original unsplit table. A sample CSV writer:

```js
import { appendFileSync } from 'node:fs';
for await (const row of importSet(manifestPath)) {
  const err = validate(row.values);
  if (err) appendFileSync('rejected.csv', `"${row.part}","${row.sheet}",${row.rowNumber},"${String(err).replace(/"/g, '""')}"\n`);
}
```

**Cross-runtime handoff.** `sheetfold` and [`sheetfold-php`](https://github.com/longkedev/sheetfold-php) read and write the same `sheetfold/1` manifest and the same part files. A Node exporter can feed a PHP importer (or the reverse) with no conversion step; just ship the `manifest.json` and the `part-*.xlsx` files together and keep their relative layout.

**Tuning memory.** Peak heap stays flat with row count; the knobs only matter for extreme string cardinality or very tight boxes. Lower `memoryLimitBytes` / `memoryLimitStrings` to spill the shared-string table to the OS temp directory sooner; lower `highWater` (rows queued ahead of the consumer) to trade a little throughput for lower RSS. Reading a path needs no temp copy; reading a `Blob`/stream copies the input once to the temp directory because the zip is read in two passes.

## What's in the box

| Piece | What it does |
|---|---|
| `readRows(input, { sheet, limit })` | Streams rows out of any `.xlsx` (Excel / WPS / ExcelJS / LibreOffice files, shared strings included). Two zip passes, never loads the worksheet. Handles CDATA sections, ISO 8601 date cells (`t="d"`), rich-text runs and phonetic runs. |
| `SharedStringsTable` | Shared-string table that spills to disk when it exceeds a budget. High-cardinality columns no longer mean OOM. |
| `writeChunks(rows, { outDir, rowsPerFile, rowsPerSheet, header })` | Streams rows into `.xlsx` parts. Writes `inlineStr` only (no shared-string table at all) and uses a streaming zip writer that emits standard local headers (CRC + sizes in place, no data descriptors). |
| `importSet(manifest)` | Reads every part of a manifest as one logical stream with global `index` and original `rowNumber`. |
| `verifySet(manifest)`, `locateRow(manifest, index)` | Integrity check (sha256 + counts) and index → `{ part, sheet, rowNumber }` for error receipts. |
| `parseCsv(stream)` | Streaming CSV parser (quotes, doubled quotes, embedded newlines, CRLF, BOM). |
| CLI `sheetfold` | `split` / `read` / `sheets` / `verify`. |

## Benchmark

`node bench/bench.js` — 1,000,000 rows × 12 columns, mixed types, 3 unique strings per row, Node 22.23 on macOS x64:

| Phase | Time | Throughput | Peak heap | Peak RSS | Output |
|---|---|---|---|---|---|
| Write (split 2 parts) | 18.5 s | ~54k rows/s | 27 MB | 157 MB | 81.3 MB (85 B/row) |
| Read back (`importSet`) | 22–34 s* | 29–45k rows/s | 24–29 MB | 282–292 MB | 1,000,000 rows verified |
| Shared strings, 1M unique | 1.3 s | — | 33 MB | — | spilled to disk, lookups OK |

\* Read timings vary with host load (measured on a shared 8-core machine; the same code ran 22.3 s and 34.3 s in two runs). Write time and memory are stable. Heap stays flat (~25 MB) regardless of row count. RSS is higher than heap because the transient buffers from the zip inflate sit in malloc until the allocator returns them; it plateaus (measured: repeated reads of the same file stay at the same RSS, see `bench/`).

`unzip -t` passes on generated parts, and the files load in ExcelJS (independent implementation) — see `test/roundtrip.test.js` — and in **LibreOffice 25.2** (Calc), which rejects streaming zips that use bit-3 data descriptors. That is why `ZipWriter` writes standard local headers and patches CRC/sizes in place.

## Real-world conformance

Tested against 53 real-world `.xlsx` files (the public regression corpora of `tafia/calamine` and `qax-os/excelize`: Excel/WPS/LibreOffice exports, merged cells, shared formulas, rich text, error values, dates, chartsheets, non-standard package layouts):

- **46/53 matched openpyxl cell-for-cell** (sheet names, 15,770-cell real dataset, values, dates normalised as serials, booleans, error strings). 0 mismatches.
- **7/53 were skipped by the oracle** (openpyxl itself fails or times out on them: invalid workbook relationship, corrupt zip local header, huge sparse ranges). sheetfold read all 7; the Node and PHP editions agree on 6 of them (the seventh is a deliberately corrupted zip that libzip tolerates and fflate does not — 3 rows vs 0).
- **LibreOffice**: generated parts open in Calc and round-trip through `.xlsx` with 0 differing cells (360,024 cells compared); a 100k-row `.xlsx` produced by LibreOffice reads back with correct rows/checksums in both editions.
- **Excel**: a generated workbook with dates, inline strings, control characters, emoji and sparse cells opens in Microsoft Excel 16.115 without a repair prompt.

Bugs this testing found and fixed (both editions): CDATA sections in `<t>`/`<v>` were returned literally; ISO 8601 `t="d"` cells were read as strings instead of serials (now handled, including `date1904` and time-only values); chartsheets were listed/read as worksheets (now skipped by `listSheets`, clear error when read by name); workbooks whose part is not `xl/workbook.xml` (renamed or root-level) were rejected; the Node streaming zip writer used data descriptors that LibreOffice/Excel refuse (rewritten to standard entries).

## Formats: what is read, what is refused, and why

| Input | Behaviour |
|---|---|
| `.xlsx` / `.xlsm` | **Read.** Both are the same OOXML zip (`xl/workbook.xml` + worksheets); `.xlsm` macro parts are simply ignored. |
| `.xls` (Excel 97-2003, BIFF8) | **Refused** with `ERR_UNSUPPORTED_FORMAT`. Different binary container (OLE2 + BIFF records) and capped at **65,536 rows × 256 columns** — it cannot hold the data this library exists for. Convert once: `soffice --headless --convert-to xlsx`. |
| `.xlsb` | **Refused.** OOXML zip, but worksheets are binary BIFF12 records, not XML. |
| `.ods` | **Refused (not yet).** Zip + `content.xml`; a streaming reader would fit the existing row parser, but demand is thin. Convert with `soffice --convert-to xlsx`. |
| HTML / RTF / XML / CSV / TSV renamed to `.xls` | **Detected and refused** with the real format in the message. These are the classic exports of old ERP/BI systems. CSV/TSV should go through `parseCsv` or `sheetfold split`. |

The format is detected from magic bytes (and the zip central directory), never from the extension, so a mislabelled file produces an actionable error instead of an empty result. `detectFormat(path)` is exported for callers that want to branch on it.

## Honest limitations (v0.1)

- **`.xlsx` / `.xlsm` only** — `.xls`, `.xlsb`, `.ods` are detected and rejected with a conversion hint (see above).
- **Values only** — no styles, charts, images, merged cells, formula preservation. Dates are read back as serial numbers (numeric cells and ISO 8601 `t="d"` cells alike); dates written by `writeChunks` are serial numbers with a date format applied.
- **Chartsheets / dialog sheets / macro sheets are not worksheets** — `listSheets` skips them; reading one by name raises an error. Sparse rows with gaps keep their original `rowNumber`, so a single cell at row 1,048,576 costs one row, not a million.
- **Zip64 is not implemented in the writer** — a single part must stay under 4 GB (raise `rowsPerFile`/`rowsPerSheet` splitting if you hit this).
- **Strings are truncated at 32,767 chars** (Excel's cell limit).
- **Splitting is per sheet part**, not per Excel's 1,048,576-row hard limit aware; `rowsPerSheet` default is 500k which stays under it. Set `rowsPerSheet` ≤ 1,048,576.
- **Two zip passes per file** when reading; the input must be re-readable (streams and `Blob`s are spilled to a temp file first).
- **No real-world Excel/WPS interop test in CI yet** — only `unzip -t` and ExcelJS.

## Development

```bash
npm install
npm test          # node:test, includes ExcelJS round-trip
npm run bench     # 1M rows
```

## License

MIT
