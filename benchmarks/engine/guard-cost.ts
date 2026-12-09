/**
 * What the guard costs an ordinary read: the time `readWorkbook` takes (find
 * the directory, unpack and check every part, scan and count every XML part,
 * lay out the archive ExcelJS reads) as a share of the whole `parseXlsx`, on
 * the sample model and on a generated workbook of 500,000 cells. For the
 * record of a design choice it also times the engine's own scan against
 * saxes, the XML parser ExcelJS uses, over the same parts.
 *
 * Usage: npx tsx benchmarks/engine/guard-cost.ts
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { SaxesParser } from 'saxes';
import { readPackage, XML_PART } from '../../src/engine/common/archive';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { scanXml } from '../../src/engine/common/xml-scan';
import { parseXlsx, readWorkbook } from '../../src/engine/xlsx/parse';
import { workbookSizeCheck } from '../../src/engine/xlsx/size-check';

const RUNS = 7;
const ROOT = join(import.meta.dirname, '..', '..');

function median(values: number[]): number {
  const sorted = [...values];
  sorted.sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)];
}

async function timed(run: () => unknown): Promise<number> {
  const started = performance.now();
  await run();
  return performance.now() - started;
}

async function medianOf(run: () => unknown): Promise<number> {
  await run();
  const times: number[] = [];
  for (let i = 0; i < RUNS; i++) times.push(await timed(run));
  return median(times);
}

/** The median of what a function that times its own work reports. */
function medianReported(run: () => number): number {
  run();
  return median(Array.from({ length: RUNS }, run));
}

/** 50,000 rows of ten cells: numbers, text and formulas, written by ExcelJS as Excel would lay them out. */
async function largeWorkbook(): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let r = 1; r <= 50_000; r++) {
    const row: ExcelJS.CellValue[] = [];
    for (let c = 1; c <= 10; c++) {
      if (c === 1) row.push(`Item ${r}`);
      else if (c >= 8)
        row.push({ formula: `B${r}*C${r}+${c}`, result: r * c } as ExcelJS.CellFormulaValue);
      else row.push(r * c + 0.5);
    }
    sheet.addRow(row);
  }
  return Buffer.from((await workbook.xlsx.writeBuffer()) as ArrayBuffer);
}

/** Milliseconds for saxes to read every XML part of a file, counting elements and attributes as the scan does. */
function saxesPass(file: Buffer): number {
  const pkg = readPackage(file, DEFAULT_LIMITS);
  const texts = pkg.names.filter((name) => XML_PART.test(name)).map((name) => pkg.text(name) ?? '');
  const started = performance.now();
  let elements = 0;
  let attributes = 0;
  for (const text of texts) {
    const parser = new SaxesParser();
    parser.on('opentag', (tag) => {
      elements++;
      attributes += Object.keys(tag.attributes).length;
    });
    parser.write(text).close();
  }
  if (elements + attributes === 0) throw new Error('nothing read');
  return performance.now() - started;
}

/** Milliseconds for the engine's scan, with the workbook counting, over the same parts. */
function scanPass(file: Buffer): number {
  const pkg = readPackage(file, DEFAULT_LIMITS);
  const profile = workbookSizeCheck(DEFAULT_LIMITS);
  const parts = pkg.names.filter((name) => XML_PART.test(name));
  const started = performance.now();
  for (const name of parts)
    scanXml(
      Buffer.from(pkg.content(name) ?? []),
      profile.handlerFor?.(name) ?? (undefined as never),
      DEFAULT_LIMITS.depth,
    );
  profile.finish?.();
  return performance.now() - started;
}

const ms = (n: number): string => `${n < 10 ? n.toFixed(1) : Math.round(n)} ms`;

async function main(): Promise<void> {
  const files: [string, Buffer][] = [
    [
      'sample model (Bayview, 62 KB)',
      readFileSync(join(ROOT, 'examples', 'Bayview Portfolio Model - IC memo.xlsx')),
    ],
    ['500,000 cells (generated)', await largeWorkbook()],
  ];
  console.log('| File | parseXlsx | of which the guard | Share | engine scan | saxes |');
  console.log('| --- | --- | --- | --- | --- | --- |');
  for (const [label, file] of files) {
    const parse = await medianOf(() => parseXlsx(file));
    const guard = await medianOf(() => readWorkbook(file, DEFAULT_LIMITS));
    const scan = medianReported(() => scanPass(file));
    const saxes = medianReported(() => saxesPass(file));
    console.log(
      `| ${label} | ${ms(parse)} | ${ms(guard)} | ${((guard / parse) * 100).toFixed(1)}% | ${ms(scan)} | ${ms(saxes)} |`,
    );
  }
}

void main();
