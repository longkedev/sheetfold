import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { zipSync, strToU8 } from 'fflate';
import { detectFormat, listSheets, readRows, writeChunks } from '../src/index.js';

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'sheetfold-realworld-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

const ROOT_RELS = (target) =>
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/>` +
  '</Relationships>';

const WORKBOOK = (sheets) =>
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  `<sheets>${sheets}</sheets></workbook>`;

const WORKBOOK_RELS = (rels) =>
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  rels +
  '</Relationships>';

const REL = (id, type, target) =>
  `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;

function sheetXml(rowsXml) {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    rowsXml +
    '</sheetData></worksheet>'
  );
}

/** Build a minimal xlsx package, merging overrides (null removes an entry). */
function writeFixture(dir, name, overrides = {}) {
  const entries = {
    '_rels/.rels': ROOT_RELS('xl/workbook.xml'),
    'xl/workbook.xml': WORKBOOK('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': WORKBOOK_RELS(REL('rId1', 'worksheet', 'worksheets/sheet1.xml')),
    'xl/worksheets/sheet1.xml': sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c></row>'),
    ...overrides,
  };
  const zipEntries = {};
  for (const [entryName, content] of Object.entries(entries)) {
    if (content !== null && content !== undefined) zipEntries[entryName] = strToU8(content);
  }
  const file = join(dir, name);
  writeFileSync(file, zipSync(zipEntries));
  return file;
}

async function collect(file, options) {
  const rows = [];
  for await (const row of readRows(file, options)) rows.push(Array.from(row.values));
  return rows;
}

test('real-world: CDATA sections are unwrapped in inline strings, shared strings and numeric values', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'cdata.xlsx', {
      'xl/_rels/workbook.xml.rels': WORKBOOK_RELS(
        REL('rId1', 'worksheet', 'worksheets/sheet1.xml') +
          REL('rId2', 'sharedStrings', 'sharedStrings.xml'),
      ),
      'xl/sharedStrings.xml':
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<si><t><![CDATA[from sst & <raw>]]></t></si></sst>',
      'xl/worksheets/sheet1.xml': sheetXml(
        '<row r="1">' +
          '<c r="A1" t="inlineStr"><is><t><![CDATA[Hello & <world>]]></t></is></c>' +
          '<c r="B1"><v><![CDATA[42]]></v></c>' +
          '<c r="C1" t="str"><v><![CDATA[a &amp; b]]></v></c>' +
          '<c r="D1" t="s"><v>0</v></c>' +
          '</row>',
      ),
    });
    const rows = await collect(file);
    assert.deepEqual(rows[0], ['Hello & <world>', 42, 'a &amp; b', 'from sst & <raw>']);
  } finally {
    cleanup();
  }
});

test('real-world: ISO 8601 date cells (t="d") become Excel serial numbers, honouring date1904', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const rowsXml =
      '<row r="1">' +
      '<c r="A1" t="d"><v>2021-01-01</v></c>' +
      '<c r="B1" t="d"><v>2021-01-01T10:10:10</v></c>' +
      '<c r="C1" t="d"><v>10:10:10</v></c>' +
      '<c r="D1" t="d"><v>not-a-date</v></c>' +
      '</row>';
    const file = writeFixture(dir, 'iso.xlsx', { 'xl/worksheets/sheet1.xml': sheetXml(rowsXml) });
    const values = (await collect(file))[0];
    assert.ok(Math.abs(values[0] - 44197) < 1e-9, 'date-only serial');
    assert.ok(Math.abs(values[1] - 44197.4237268519) < 1e-6, 'datetime serial');
    assert.ok(Math.abs(values[2] - 0.4237268519) < 1e-6, 'time-only fraction of a day');
    assert.equal(values[3], 'not-a-date');

    const file1904 = writeFixture(dir, 'iso1904.xlsx', {
      'xl/workbook.xml': WORKBOOK('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>').replace(
        '<sheets>',
        '<workbookPr date1904="1"/><sheets>',
      ),
      'xl/worksheets/sheet1.xml': sheetXml('<row r="1"><c r="A1" t="d"><v>2021-01-01</v></c></row>'),
    });
    const v1904 = (await collect(file1904))[0];
    assert.ok(Math.abs(v1904[0] - 42735) < 1e-9, '1904 date system serial (44197 - 1462)');
  } finally {
    cleanup();
  }
});

test('real-world: chartsheets are skipped by listSheets and named with a clear error if read', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'chart.xlsx', {
      'xl/workbook.xml': WORKBOOK(
        '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Chart1" sheetId="2" r:id="rId2"/>',
      ),
      'xl/_rels/workbook.xml.rels': WORKBOOK_RELS(
        REL('rId1', 'worksheet', 'worksheets/sheet1.xml') + REL('rId2', 'chartsheet', 'chartsheets/sheet1.xml'),
      ),
      'xl/chartsheets/sheet1.xml': '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
    });
    assert.deepEqual(await listSheets(file), [{ name: 'Data', entry: 'xl/worksheets/sheet1.xml' }]);
    await assert.rejects(async () => collect(file, { sheet: 'Chart1' }), /is a chartsheet, not a worksheet/);
    await assert.rejects(async () => collect(file, { sheet: 1 }), /out of range/);
  } finally {
    cleanup();
  }
});

test('real-world: workbook parts at non-standard paths are detected and read', async () => {
  const { dir, cleanup } = tempDir();
  try {
    // xl/workbook2.xml (renamed workbook part), sheet next to it
    const renamed = writeFixture(dir, 'renamed.xlsx', {
      '_rels/.rels': ROOT_RELS('xl/workbook2.xml'),
      'xl/workbook.xml': null,
      'xl/workbook2.xml': WORKBOOK('<sheet name="Moved" sheetId="1" r:id="rId1"/>'),
      'xl/_rels/workbook2.xml.rels': WORKBOOK_RELS(REL('rId1', 'worksheet', 'sheet1.xml')),
      'xl/sheet1.xml': sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>renamed</t></is></c></row>'),
    });
    assert.equal(detectFormat(renamed), 'xlsx');
    assert.deepEqual(await listSheets(renamed), [{ name: 'Moved', entry: 'xl/sheet1.xml' }]);
    assert.deepEqual(await collect(renamed), [['renamed']]);

    // workbook.xml and the worksheet at the package root
    const root = writeFixture(dir, 'root.xlsx', {
      '_rels/.rels': ROOT_RELS('workbook.xml'),
      'xl/workbook.xml': null,
      'xl/_rels/workbook.xml.rels': null,
      'workbook.xml': WORKBOOK('<sheet name="Root" sheetId="1" r:id="rId1"/>'),
      '_rels/workbook.xml.rels': WORKBOOK_RELS(REL('rId1', 'worksheet', 'sheet1.xml')),
      'sheet1.xml': sheetXml('<row r="1"><c r="A1"><v>7</v></c></row>'),
      'xl/worksheets/sheet1.xml': null,
    });
    assert.equal(detectFormat(root), 'xlsx');
    assert.deepEqual(await listSheets(root), [{ name: 'Root', entry: 'sheet1.xml' }]);
    assert.deepEqual(await collect(root), [[7]]);
  } finally {
    cleanup();
  }
});

test('zip writer emits standard local headers (no data descriptors) so strict readers accept parts', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const manifest = await writeChunks(
      [
        [1, 'alpha'],
        [2, 'beta'],
        [3, 'gamma'],
      ],
      { outDir: dir, rowsPerFile: 100, rowsPerSheet: 100, header: ['id', 'name'] },
    );
    const buf = readFileSync(join(dir, manifest.parts[0].file));
    assert.equal(buf.readUInt32LE(0), 0x04034b50, 'local file header signature');
    assert.equal(buf.readUInt16LE(6) & 0x08, 0, 'bit 3 (data descriptor) must be clear');
    assert.notEqual(buf.readUInt32LE(14), 0, 'crc32 present in local header');
    assert.ok(buf.readUInt32LE(18) > 0, 'compressed size present in local header');
    assert.ok(buf.readUInt32LE(22) > 0, 'uncompressed size present in local header');
    assert.equal(
      buf.readUInt32LE(buf.length - 22) >>> 0,
      0x06054b50,
      'EOCD signature at the end of the archive',
    );
  } finally {
    cleanup();
  }
});
