#!/usr/bin/env node
import { createReadStream, existsSync } from 'node:fs';
import { basename, extname, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import {
  writeChunks,
  importSet,
  verifySet,
  loadManifest,
  readRows,
  listSheets,
  parseCsv,
} from '../src/index.js';

function parseArgs(argv) {
  const positional = [];
  const flags = {};
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith('--')) {
      const key = arg;
      const next = argv[i + 1];
      if (next === undefined || next.startsWith('--')) flags[key] = true;
      else {
        flags[key] = next;
        i++;
      }
    } else {
      positional.push(arg);
    }
  }
  return { positional, flags };
}

function fail(message) {
  console.error(`error: ${message}`);
  process.exit(1);
}

async function csvInput(path, delimiter, hasHeader) {
  const parser = parseCsv(createReadStream(path), { delimiter });
  const first = await parser.next();
  let header = null;
  if (hasHeader) header = first.value ?? null;
  async function* rows() {
    if (!hasHeader && !first.done && first.value) yield first.value;
    for await (const row of parser) yield row;
  }
  return { header, rows: rows() };
}

async function jsonlInput(path) {
  const rl = createInterface({ input: createReadStream(path), crlfDelay: Infinity });
  const iterator = rl[Symbol.asyncIterator]();
  const first = await iterator.next();
  let header = null;
  let pending = null;
  if (!first.done) {
    const value = JSON.parse(first.value);
    if (value && typeof value === 'object' && !Array.isArray(value)) {
      header = Object.keys(value);
      pending = header.map((k) => value[k]);
    } else if (Array.isArray(value)) {
      pending = value;
    } else {
      fail('jsonl rows must be arrays or objects');
    }
  }
  async function* rows() {
    if (pending) yield pending;
    for (;;) {
      const step = await iterator.next();
      if (step.done) break;
      const line = step.value.trim();
      if (!line) continue;
      const value = JSON.parse(line);
      if (Array.isArray(value)) yield value;
      else if (value && typeof value === 'object') yield header.map((k) => value[k]);
      else fail('jsonl rows must be arrays or objects');
    }
  }
  return { header, rows: rows() };
}

async function cmdSplit(args) {
  const input = args[0];
  if (!input) fail('usage: sheetfold split <input.csv|input.jsonl> [--out dir]');
  if (!existsSync(input)) fail(`input not found: ${input}`);
  const ext = extname(input).toLowerCase();
  const format = args['--format'] || (ext === '.jsonl' || ext === '.ndjson' || ext === '.json' ? 'jsonl' : 'csv');
  const hasHeader = format === 'csv' ? !args['--no-header'] : false;

  let source;
  if (format === 'csv') {
    source = await csvInput(input, ext === '.tsv' ? '\t' : ',', hasHeader);
  } else {
    source = await jsonlInput(input);
  }

  const outDir = resolve(args['--out'] || `${basename(input, extname(input))}-sheetfold`);
  const t0 = Date.now();
  const manifest = await writeChunks(source.rows, {
    outDir,
    rowsPerFile: Number(args['--rows-per-file'] || 500_000),
    rowsPerSheet: Number(args['--rows-per-sheet'] || 500_000),
    prefix: args['--prefix'] || 'part',
    sheetName: args['--sheet-name'] || 'Sheet1',
    header: source.header,
    level: Number(args['--level'] || 1),
  });
  const seconds = ((Date.now() - t0) / 1000).toFixed(2);
  console.log(`rows      : ${manifest.totalRows}`);
  console.log(`parts     : ${manifest.parts.length}`);
  console.log(`sheets    : ${manifest.parts.reduce((n, p) => n + p.sheets.length, 0)}`);
  console.log(`bytes     : ${manifest.parts.reduce((n, p) => n + p.bytes, 0)}`);
  console.log(`elapsed   : ${seconds}s`);
  console.log(`manifest  : ${resolve(outDir, 'manifest.json')}`);
}

async function cmdRead(args) {
  const input = args[0];
  if (!input) fail('usage: sheetfold read <file.xlsx> [--sheet name|index] [--limit N] [--json]');
  const sheetArg = args['--sheet'];
  const sheet = sheetArg === undefined ? 0 : (/^\d+$/.test(sheetArg) ? Number(sheetArg) : sheetArg);
  const limit = Number(args['--limit'] || Infinity);
  let count = 0;
  for await (const row of readRows(input, { sheet })) {
    count++;
    if (count <= limit) {
      if (args['--json']) console.log(JSON.stringify(row.values));
      else console.log(row.values.map((v) => (v === undefined || v === null ? '' : String(v))).join('\t'));
    }
  }
  if (Number.isFinite(limit) && count > limit) console.error(`... (${count} rows total)`);
  else console.error(`rows: ${count}`);
}

async function cmdSheets(args) {
  const input = args[0];
  if (!input) fail('usage: sheetfold sheets <file.xlsx>');
  for (const sheet of await listSheets(input)) console.log(`${sheet.name}\t${sheet.entry}`);
}

async function cmdVerify(args) {
  const input = args[0];
  if (!input) fail('usage: sheetfold verify <manifest.json>');
  const manifest = loadManifest(input);
  const problems = await verifySet(input);
  if (problems.length) {
    for (const problem of problems) console.log(`FAIL ${problem}`);
    process.exit(1);
  }
  let rows = 0;
  for await (const row of importSet(input)) {
    if (row.index !== rows) fail(`row index gap at ${rows}`);
    rows++;
  }
  if (rows !== manifest.totalRows) fail(`read ${rows} rows, manifest says ${manifest.totalRows}`);
  console.log(`OK: ${manifest.parts.length} parts, ${rows} rows, hashes and indexes consistent`);
}

const { positional, flags } = parseArgs(process.argv.slice(2));
const [command, ...rest] = positional;

switch (command) {
  case 'split':
    await cmdSplit({ ...flags, _: rest, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  case 'read':
    await cmdRead({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  case 'sheets':
    await cmdSheets({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  case 'verify':
    await cmdVerify({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  default:
    console.log(`sheetfold — bounded-memory xlsx read/write/split

usage:
  sheetfold split <input.csv|input.jsonl> [--out dir] [--rows-per-file N] [--rows-per-sheet N] [--no-header]
  sheetfold read <file.xlsx> [--sheet name|n] [--limit N] [--json]
  sheetfold sheets <file.xlsx>
  sheetfold verify <manifest.json>
`);
}
