# sheetfold

Bounded-memory xlsx streaming for Node.js, with **automatic splitting into parts (files & sheets)**, a manifest, and row-level addressing for error receipts.

> The pain it targets: importing/exporting millions of rows without OOM, and without a human manually cutting one big file into fixed-size chunks and importing them one by one.

> PHP port: [`sheetfold-php`](https://github.com/longkedev/sheetfold-php) — same bounded-memory streaming and the same `sheetfold/1` manifest; part sets written by either runtime can be imported by the other.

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
