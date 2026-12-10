/**
 * The merge budget counts what costs (review 9, item 10). Empty cells with
 * only a format stay out of the model, but the reader holds each: a sheet
 * of 97,000 rows with two such cells a row (194,000) counted 293,855 and
 * peaked at 1.42 GB. They count as cells now. A shared formula over a whole
 * column took 24 s where the same formulas written out took 15: the written
 * file's check copied the group's list of cells for every cell it added.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  checkMergeBudget,
  MergeBudgetError,
  mergeCount,
  mergeSize,
} from '../../src/engine/common/limits';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { makeXlsx } from '../helpers';

/** A workbook of `rows` rows of a text and two numbers, and `empty` empty cells with a format after them in each. */
async function withFormattedEmpties(rows: number, empty: number): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await makeXlsx({ S1: [['x', 1, 2]] }));
  const cells = (r: number) =>
    `<c r="A${r}" t="inlineStr"><is><t>r${r}</t></is></c><c r="B${r}"><v>${r}</v></c><c r="C${r}"><v>${r * 2}</v></c>` +
    Array.from(
      { length: empty },
      (_, i) => `<c r="${String.fromCharCode(68 + i)}${r}" s="1"/>`,
    ).join('');
  const sheetData = `<sheetData>${Array.from({ length: rows }, (_, i) => `<row r="${i + 1}">${cells(i + 1)}</row>`).join('')}</sheetData>`;
  const path = 'xl/worksheets/sheet1.xml';
  const xml = (await zip.file(path)?.async('string')) ?? '';
  zip.file(
    path,
    xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, sheetData).replace(/<dimension [^>]*\/>/, ''),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('the merge budget counts empty cells with a format', () => {
  it('each is a cell, and the refusal says how many there are', async () => {
    const model = await xlsxEngine.parse(await withFormattedEmpties(100, 2));
    // the model holds the 300 cells with a value; the budget counts the 200 empty ones too
    let modelled = 0;
    for (const _ in model.sheets[0].cells) modelled++;
    expect(modelled).toBe(300);
    const size = mergeSize(model);
    expect(size.cells).toBe(500);
    expect(size.formatted).toBe(200);
    expect(() => checkMergeBudget([model, model, model], mergeCount(size) - 1)).toThrow(
      MergeBudgetError,
    );
    expect(() => checkMergeBudget([model, model, model], mergeCount(size) - 1)).toThrow(
      /it has 500 cells \(200 of them empty, with only a format\)/,
    );
    expect(() => checkMergeBudget([model, model, model], mergeCount(size))).not.toThrow();
  });

  it('a workbook without them reads as before', async () => {
    const model = await xlsxEngine.parse(await withFormattedEmpties(100, 0));
    expect(model.writtenCells).toBeUndefined();
    expect(mergeSize(model)).toEqual({ cells: 300, formulas: 0, characters: 2 * 9 + 3 * 90 + 4 });
  });

  it('the review’s ordinary workbook, 60,000 rows by 5 columns with one formula column, is over the budget', () => {
    const cells: Record<string, { formula?: string; value: unknown }> = {};
    for (let r = 1; r <= 60_000; r++)
      for (let c = 1; c <= 5; c++)
        cells[`${r}:${c}`] = c === 5 ? { formula: `C${r}*D${r}`, value: 1 } : { value: r + c };
    const size = mergeSize({ sheets: [{ cells }] });
    // 300,000 cells, 60,000 formulas counted twice
    expect(mergeCount(size)).toBeGreaterThan(360_000);
    expect(() => checkMergeBudget([{ sheets: [{ cells }] }], 300_000)).toThrow(MergeBudgetError);
  });
});

describe('a shared formula over a whole column', () => {
  // time: the bar's validate-shared-column (this input); a copy of the list for every
  // cell took about 30 s here, one pass well under a second
  it('the written file’s check reads a group of 150,000 cells in one pass', async () => {
    const zip = await JSZip.loadAsync(await makeXlsx({ S1: [['x', 1, 2]] }));
    const rows = 150_000;
    const cell = (r: number) =>
      r === 1
        ? `<c r="C1"><f t="shared" ref="C1:C${rows}" si="0">B1*2</f><v>2</v></c>`
        : `<c r="C${r}"><f t="shared" si="0"/><v>${r * 2}</v></c>`;
    const sheetData = `<sheetData>${Array.from({ length: rows }, (_, i) => `<row r="${i + 1}"><c r="B${i + 1}"><v>${i + 1}</v></c>${cell(i + 1)}</row>`).join('')}</sheetData>`;
    const path = 'xl/worksheets/sheet1.xml';
    const xml = (await zip.file(path)?.async('string')) ?? '';
    zip.file(
      path,
      xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, sheetData).replace(/<dimension [^>]*\/>/, ''),
    );
    const file = await zip.generateAsync({ type: 'nodebuffer' });
    expect(validatePackage(file, { cells: true })).toEqual([]);
  });

  it('no list is grown by copying it into a map, anywhere in the engine', async () => {
    const { readFileSync, readdirSync } = await import('node:fs');
    const files = readdirSync('src/engine', { recursive: true, encoding: 'utf8' }).filter((name) =>
      name.endsWith('.ts'),
    );
    const copying = /\.set\(([^,]+), \[\.\.\.\(\s*[\w.]+\.get\(\1\) \?\? \[\]\s*\)/;
    const found = files.filter((name) => copying.test(readFileSync(`src/engine/${name}`, 'utf8')));
    expect(found).toEqual([]);
  });
});
