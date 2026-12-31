import test from 'node:test';
import assert from 'node:assert/strict';
import { SharedStringsTable } from '../src/sst.js';

function feedChunks(table, xml, size = 7) {
  const bytes = Buffer.from(xml, 'utf8');
  for (let i = 0; i < bytes.length; i += size) table.push(bytes.subarray(i, i + size));
  return table.finish();
}

test('sst: plain strings, rich text runs, escapes, chunk boundaries', () => {
  const xml = '<sst xmlns="x" count="4" uniqueCount="4">'
    + '<si><t>hello</t></si>'
    + '<si><t xml:space="preserve"> a &amp; b </t></si>'
    + '<si><r><rPr><b/></rPr><t>rich</t></r><r><t> text</t></r></si>'
    + '<si><t>&#x4E2D;&#25991;</t></si>'
    + '<si><r><t>base</t></r><rPh sb="0" eb="1"><t>ignored</t></rPh></si>'
    + '</sst>';
  const table = new SharedStringsTable();
  const info = feedChunks(table, xml);
  assert.equal(info.size, 5);
  assert.equal(info.spilled, false);
  assert.deepEqual([0, 1, 2, 3, 4].map((i) => table.get(i)), [
    'hello',
    ' a & b ',
    'rich text',
    '中文',
    'base',
  ]);
  assert.equal(table.get(99), undefined);
  table.cleanup();
});

test('sst: spills to disk and still returns every string', () => {
  const table = new SharedStringsTable({ memoryLimitStrings: 2 });
  const strings = Array.from({ length: 5000 }, (_, i) => `value-${i}-${'x'.repeat(i % 17)}`);
  const xml = `<sst>${strings.map((s) => `<si><t>${s}</t></si>`).join('')}</sst>`;
  const info = feedChunks(table, xml, 4096);
  assert.equal(info.spilled, true);
  assert.equal(info.size, strings.length);
  for (let i = 0; i < strings.length; i++) assert.equal(table.get(i), strings[i]);
  table.cleanup();
});
