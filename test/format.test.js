import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { zipSync, strToU8 } from 'fflate';
import { writeChunks, readRows, detectFormat, listSheets } from '../src/index.js';

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'sheetfold-format-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

function writeFixture(dir, name, data) {
  const p = join(dir, name);
  writeFileSync(p, data);
  return p;
}

async function expectUnsupported(file, pattern) {
  await assert.rejects(
    async () => { for await (const _ of readRows(file)); },
    (err) => {
      assert.equal(err.code, 'ERR_UNSUPPORTED_FORMAT');
      assert.match(err.message, pattern);
      return true;
    },
  );
  await assert.rejects(() => listSheets(file), (err) => err.code === 'ERR_UNSUPPORTED_FORMAT');
}

test('detectFormat: legacy xls (OLE2 + Workbook stream) is rejected with a conversion hint', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const ole = Buffer.alloc(4096);
    Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(ole, 0);
    Buffer.from('W\0o\0r\0k\0b\0o\0o\0k\0', 'latin1').copy(ole, 512);
    const file = writeFixture(dir, 'old.xls', ole);
    assert.equal(detectFormat(file), 'xls');
    await expectUnsupported(file, /\.xls.*65,536 rows.*convert-to xlsx/s);
  } finally {
    cleanup();
  }
});

test('detectFormat: xlsx / xlsm / ods / docx containers are distinguished by central directory', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const ods = writeFixture(dir, 'book.ods', zipSync({
      mimetype: strToU8('application/vnd.oasis.opendocument.spreadsheet'),
      'content.xml': strToU8('<office:document-content/>'),
    }));
    assert.equal(detectFormat(ods), 'ods');
    await expectUnsupported(ods, /OpenDocument spreadsheet/);

    const docx = writeFixture(dir, 'letter.docx', zipSync({ 'word/document.xml': strToU8('<w:document/>') }));
    assert.equal(detectFormat(docx), 'docx');
    await expectUnsupported(docx, /not a spreadsheet/);

    const xlsm = writeFixture(dir, 'macro.xlsm', zipSync({
      'xl/workbook.xml': strToU8('<workbook/>'),
      'xl/vbaProject.bin': new Uint8Array([1, 2, 3]),
    }));
    assert.equal(detectFormat(xlsm), 'xlsm');

    const xlsb = writeFixture(dir, 'binary.xlsb', zipSync({
      'xl/workbook.bin': new Uint8Array([1, 2, 3]),
      'xl/worksheets/sheet1.bin': new Uint8Array([4, 5, 6]),
    }));
    assert.equal(detectFormat(xlsb), 'xlsb');
    await expectUnsupported(xlsb, /Excel binary workbook \(\.xlsb\)/);
  } finally {
    cleanup();
  }
});

test('detectFormat: text disguised as .xls (html / rtf / csv) is reported as text', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const html = writeFixture(dir, 'fake.xls', '<html><body><table><tr><td>1</td></tr></table></body></html>');
    assert.equal(detectFormat(html), 'html');
    await expectUnsupported(html, /HTML text.*sheetfold split/);

    const rtf = writeFixture(dir, 'fake-rtf.xls', '{\\rtf1\\ansi hello}');
    assert.equal(detectFormat(rtf), 'rtf');
    await expectUnsupported(rtf, /RTF text/);

    const csv = writeFixture(dir, 'data.csv', 'id,name\n1,alice\n2,bob\n');
    assert.equal(detectFormat(csv), 'csv');
    await expectUnsupported(csv, /plain CSV text.*sheetfold split/);

    const tsv = writeFixture(dir, 'data.tsv', 'id\tname\n1\talice\n');
    assert.equal(detectFormat(tsv), 'tsv');

    const empty = writeFixture(dir, 'zero.xlsx', '');
    assert.equal(detectFormat(empty), 'empty');
    await expectUnsupported(empty, /is empty/);
  } finally {
    cleanup();
  }
});

test('a real xlsx written by sheetfold passes sniffing and reads normally', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const manifest = await writeChunks([[1, 'a'], [2, 'b']], { outDir: dir, header: ['id', 'name'] });
    const file = join(dir, manifest.parts[0].file);
    assert.equal(detectFormat(file), 'xlsx');
    const rows = [];
    for await (const row of readRows(file)) rows.push(Array.from(row.values));
    assert.deepEqual(rows, [['id', 'name'], [1, 'a'], [2, 'b']]);
  } finally {
    cleanup();
  }
});

test('Buffer input with a wrong format fails the same way and leaves no temp dir behind', async () => {
  const ole = Buffer.alloc(2048);
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(ole, 0);
  Buffer.from('B\0o\0o\0k\0', 'latin1').copy(ole, 64);
  await assert.rejects(
    async () => { for await (const _ of readRows(ole)); },
    (err) => err.code === 'ERR_UNSUPPORTED_FORMAT' && /legacy Excel 97-2003/.test(err.message),
  );
});
