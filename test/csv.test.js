import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCsv } from '../src/csv.js';

async function collect(source, options) {
  const rows = [];
  for await (const row of parseCsv(source, options)) rows.push(row);
  return rows;
}

test('csv: quotes, escapes, embedded newlines, CRLF, BOM', async () => {
  const text = '\uFEFFa,b,c\r\n"1,2","he said ""hi""","line1\nline2"\r\n,,\r\n"",x\r\n';
  const rows = await collect(text);
  assert.deepEqual(rows, [
    ['a', 'b', 'c'],
    ['1,2', 'he said "hi"', 'line1\nline2'],
    ['', '', ''],
    ['', 'x'],
  ]);
});

test('csv: chunk boundaries split fields and quotes', async () => {
  async function* chunks() {
    yield 'a,"b';
    yield 'c"\nd,';
    yield '"e""f"\n';
  }
  const rows = await collect(chunks());
  assert.deepEqual(rows, [
    ['a', 'bc'],
    ['d', 'e"f'],
  ]);
});

test('csv: tab delimiter and trailing row without newline', async () => {
  const rows = await collect('x\ty\n1\t2', { delimiter: '\t' });
  assert.deepEqual(rows, [['x', 'y'], ['1', '2']]);
});
