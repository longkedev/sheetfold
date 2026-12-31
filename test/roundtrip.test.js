import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { writeChunks, readRows, importSet, verifySet, locateRow, listSheets } from '../src/index.js';

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'sheetfold-test-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

test('round trip: types, escapes, sparse cells, header', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const rows = [
      ['id', 'name', 'score', 'active', 'when', 'note'],
      [1, '张三 & "李四"', 98.5, true, new Date(Date.UTC(2026, 0, 15, 8, 30)), '<b>hi</b>'],
      [2, '', -0.5, false, null, 'line1\nline2'],
      [3, 'emoji 😀', 0, true, null, 'x'.repeat(100)],
      [4, null, null, null, null, null],
    ];
    const manifest = await writeChunks(rows.slice(1), { outDir: dir, header: rows[0] });
    assert.equal(manifest.totalRows, 4);
    assert.equal(manifest.parts.length, 1);
    assert.equal(manifest.hasHeader, true);
    assert.deepEqual(manifest.columns, ['id', 'name', 'score', 'active', 'when', 'note']);

    const file = join(dir, manifest.parts[0].file);
    const read = [];
    for await (const row of readRows(file)) read.push(Array.from(row.values));
    assert.equal(read.length, 5);
    assert.deepEqual(read[0], ['id', 'name', 'score', 'active', 'when', 'note']);
    assert.deepEqual(read[1].slice(0, 4), [1, '张三 & "李四"', 98.5, true]);
    assert.equal(read[1][5], '<b>hi</b>');
    assert.equal(read[2][1], undefined); // empty cell is a hole, not ''
    assert.equal(read[2][2], -0.5);
    assert.equal(read[2][3], false);
    assert.equal(read[2][5], 'line1\nline2');
    assert.equal(read[3][1], 'emoji 😀');
    assert.equal(read[3][5], 'x'.repeat(100));
    assert.equal(read[4].length, 1);
    assert.deepEqual(read[4][0], 4);

    const problems = await verifySet(join(dir, 'manifest.json'));
    assert.deepEqual(problems, []);
  } finally {
    cleanup();
  }
});

test('written workbook is readable by ExcelJS (independent implementation)', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const rows = [
      ['a', 'b', 'c'],
      [1, 'text', true],
      [2, 'x & y', false],
      [3, 4.25, null],
    ];
    const manifest = await writeChunks(rows, { outDir: dir });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(join(dir, manifest.parts[0].file));
    const ws = wb.worksheets[0];
    assert.equal(ws.name, 'Sheet1');
    assert.equal(ws.rowCount, 4);
    assert.equal(ws.getRow(1).getCell(1).value, 'a');
    assert.equal(ws.getRow(2).getCell(1).value, 1);
    assert.equal(ws.getRow(2).getCell(2).value, 'text');
    assert.equal(ws.getRow(2).getCell(3).value, true);
    assert.equal(ws.getRow(3).getCell(2).value, 'x & y');
    assert.equal(ws.getRow(4).getCell(2).value, 4.25);
  } finally {
    cleanup();
  }
});

test('reader handles ExcelJS-written workbooks (sharedStrings) and sheet selection', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const wb = new ExcelJS.Workbook();
    const first = wb.addWorksheet('First');
    first.addRow(['x', 1]);
    first.addRow(['y', 2]);
    const second = wb.addWorksheet('Second');
    second.addRow(['shared', 'shared', 'unique', 'shared']);
    second.addRow([10, 'shared', null, 'z']);
    const file = join(dir, 'source.xlsx');
    await wb.xlsx.writeFile(file);

    assert.deepEqual((await listSheets(file)).map((s) => s.name), ['First', 'Second']);

    const byName = [];
    for await (const row of readRows(file, { sheet: 'Second' })) byName.push(Array.from(row.values));
    assert.deepEqual(byName, [
      ['shared', 'shared', 'unique', 'shared'],
      [10, 'shared', undefined, 'z'],
    ]);

    const firstRows = [];
    for await (const row of readRows(file, { sheet: 0, limit: 1 })) firstRows.push(row.values);
    assert.deepEqual(firstRows, [['x', 1]]);

    // Buffer input
    const bufRows = [];
    for await (const row of readRows(await wb.xlsx.writeBuffer(), { sheet: 1 })) bufRows.push(row.values);
    assert.equal(bufRows.length, 2);
  } finally {
    cleanup();
  }
});

test('splitting across files and sheets keeps one logical order', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const header = ['id', 'payload'];
    const rows = [];
    for (let i = 0; i < 23; i++) rows.push([i, `row-${i}`]);
    const manifest = await writeChunks(rows, {
      outDir: dir,
      rowsPerFile: 10,
      rowsPerSheet: 4,
      header,
      prefix: 'chunk',
    });
    assert.equal(manifest.totalRows, 23);
    assert.equal(manifest.parts.length, 3);
    assert.deepEqual(manifest.parts.map((p) => p.rows), [10, 10, 3]);
    assert.deepEqual(manifest.parts.map((p) => p.sheets.length), [3, 3, 1]);

    const seen = [];
    for await (const row of importSet(join(dir, 'manifest.json'))) {
      seen.push(row);
      assert.equal(row.index, seen.length - 1);
      assert.deepEqual(row.values, [row.index, `row-${row.index}`]);
    }
    assert.equal(seen.length, 23);
    assert.deepEqual(seen.map((r) => r.part), Array(23).fill(0).map((_, i) => manifest.parts[Math.min(2, Math.floor(i / 10))].file));

    // rowNumber is usable as an error receipt address
    const loc = locateRow(manifest, 12);
    assert.equal(loc.part, manifest.parts[1].file);
    assert.equal(loc.rowNumber, 4); // file 2 starts at index 10; header row 1, so index 12 is sheet row 4

    const problems = await verifySet(join(dir, 'manifest.json'));
    assert.deepEqual(problems, []);
  } finally {
    cleanup();
  }
});

test('empty input still produces a valid manifest', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const manifest = await writeChunks([], { outDir: dir });
    assert.equal(manifest.totalRows, 0);
    assert.equal(manifest.parts.length, 0);
  } finally {
    cleanup();
  }
});
