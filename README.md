# sheetfold

Bounded-memory xlsx streaming for Node.js, with **automatic splitting into parts (files & sheets)**, a manifest, and row-level addressing for error receipts.

> The pain it targets: importing/exporting millions of rows without OOM, and without a human manually cutting one big file into fixed-size chunks and importing them one by one.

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

## What's in the box

| Piece | What it does |
|---|---|
| `readRows(input, { sheet, limit })` | Streams rows out of any `.xlsx` (ExcelJS / Excel / WPS files, shared strings included). Two zip passes, never loads the worksheet. |
| `SharedStringsTable` | Shared-string table that spills to disk when it exceeds a budget. High-cardinality columns no longer mean OOM. |
| `writeChunks(rows, { outDir, rowsPerFile, rowsPerSheet, header })` | Streams rows into `.xlsx` parts. Writes `inlineStr` only (no shared-string table at all) and uses a streaming zip writer. |
| `importSet(manifest)` | Reads every part of a manifest as one logical stream with global `index` and original `rowNumber`. |
| `verifySet(manifest)`, `locateRow(manifest, index)` | Integrity check (sha256 + counts) and index → `{ part, sheet, rowNumber }` for error receipts. |
| `parseCsv(stream)` | Streaming CSV parser (quotes, doubled quotes, embedded newlines, CRLF, BOM). |
| CLI `sheetfold` | `split` / `read` / `sheets` / `verify`. |

## Benchmark

`node bench/bench.js` — 1,000,000 rows × 12 columns, mixed types, 3 unique strings per row, Node 22.23 on macOS x64:

| Phase | Time | Throughput | Peak heap | Peak RSS | Output |
|---|---|---|---|---|---|
| Write (split 2 parts) | 19.6 s | ~51k rows/s | 20.5 MB | 153 MB | 81.3 MB (85 B/row) |
| Read back (`importSet`) | 25.7 s | ~39k rows/s | 21.3 MB | 286 MB | 1,000,000 rows verified |
| Shared strings, 1M unique | 0.8 s | — | 45.2 MB | — | spilled to disk, lookups OK |

Heap stays flat (~20 MB) regardless of row count. RSS is higher than heap because the transient buffers from the zip inflate sit in malloc until the allocator returns them; it plateaus (measured: repeated reads of the same file stay at the same RSS, see `bench/`).

`unzip -t` passes on generated parts, and the files load in ExcelJS (independent implementation) — see `test/roundtrip.test.js`.

## Honest limitations (v0.1)

- **`.xlsx` only** — no `.xls`, `.xlsb`, `.ods`.
- **Values only** — no styles, charts, images, merged cells, formula preservation. Dates are read back as serial numbers; dates written by `writeChunks` are serial numbers with a date format applied.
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
