/**
 * The sixth review asked for these beside the guards: a chart or pivot table
 * the draft changed while Main moved the rows it is about, and a sheet the
 * draft deleted that charts and pivot tables point at. Each change is carried
 * with Main's moves, or the write names what it did not keep; never silent,
 * and never a file Excel repairs. (No real workbook here has a slicer; the
 * slicer parts are counted and named like these, nothing-lost.test.ts.)
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { applyEdit } from './builders/edits';

const real = (name: string): Buffer => readFileSync(join(__dirname, '../fixtures/real/xlsx', name));

/** `file` with `part` changed by `edit`. */
async function withPart(file: Buffer, part: string, edit: (xml: string) => string) {
  const zip = await JSZip.loadAsync(file);
  const xml = await must(zip.file(part), part).async('string');
  const next = edit(xml);
  expect(next, `the change to ${part}`).not.toBe(xml);
  zip.file(part, next);
  return zip.generateAsync({ type: 'nodebuffer' });
}

const problemKey = (problem: { where: string; message: string }): string =>
  `${problem.where} ${problem.message}`;

/** Merge a draft into a Main that inserted a row; the merged file's `part`. */
async function mergedPart(
  name: string,
  sheet: string,
  part: string,
  edit: (xml: string) => string,
) {
  const base = real(name);
  const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet, row: 3 }])).buffer;
  const draft = await withPart(base, part, edit);
  const merged = xlsxEngine.merge(
    await parseXlsx(base),
    await parseXlsx(main),
    await parseXlsx(draft),
    {},
  );
  const written = await merged.write({ base, main, branch: draft });
  expect(merged.selfCheck(await parseXlsx(written.buffer)).residue).toEqual([]);
  const before = new Set(
    [base, main, draft].flatMap((file) => validatePackage(file, { cells: true }).map(problemKey)),
  );
  expect(
    validatePackage(written.buffer, { cells: true }).filter(
      (p) => p.kind === 'package' && !before.has(problemKey(p)),
    ),
  ).toEqual([]);
  const zip = await JSZip.loadAsync(written.buffer);
  return {
    xml: await must(zip.file(part), part).async('string'),
    lost: written.lost ?? [],
  };
}

describe('a chart or pivot table the draft changed while Main moved its rows', () => {
  it('a chart restyled: the draft’s style, with the ranges Main moved', async () => {
    const { xml, lost } = await mergedPart(
      'WithThreeCharts.xlsx',
      'Sheet1',
      'xl/charts/chart1.xml',
      (x) => x.replace('<c:chart>', '<c:roundedCorners val="1"/><c:chart>'),
    );
    expect(lost).toEqual([]);
    expect(xml).toContain('<c:roundedCorners val="1"/>');
    expect(xml.match(/<c:f>[^<]*<\/c:f>/g)).toEqual([
      '<c:f>Sheet1!$A$1:$A$7</c:f>',
      '<c:f>Sheet1!$B$1:$B$7</c:f>',
    ]);
  });

  it('a chart’s range shortened: the draft’s range, moved as Main moved the rows', async () => {
    const { xml, lost } = await mergedPart(
      'WithThreeCharts.xlsx',
      'Sheet1',
      'xl/charts/chart1.xml',
      (x) => x.replace('Sheet1!$B$1:$B$6', 'Sheet1!$B$1:$B$5'),
    );
    expect(lost).toEqual([]);
    expect(xml.match(/<c:f>[^<]*<\/c:f>/g)).toEqual([
      '<c:f>Sheet1!$A$1:$A$7</c:f>',
      '<c:f>Sheet1!$B$1:$B$6</c:f>',
    ]);
  });

  it('a pivot table renamed: the draft’s name, over the source Main moved', async () => {
    const { xml, lost } = await mergedPart(
      'ExcelPivotTableSample.xlsx',
      'Tabelle1',
      'xl/pivotTables/pivotTable1.xml',
      (x) => x.replace('name="PivotTable1"', 'name="Sales"'),
    );
    expect(lost).toEqual([]);
    expect(xml).toContain('name="Sales"');
  });
});

describe('a sheet the draft deleted, that charts and pivot tables point at', () => {
  it.each([
    ['ExcelPivotTableSample.xlsx', ['2 pivot tables', '2 pivot caches']],
    ['WithThreeCharts.xlsx', ['3 charts', '2 drawings']],
  ])('%s: what the write drops is named, and the file checks clean', async (name, named) => {
    const base = real(name);
    const model = await parseXlsx(base);
    const merged = xlsxEngine.merge(
      model,
      model,
      applyEdit(model, { kind: 'deleteSheet', sheet: 0 }),
      {},
    );
    const written = await merged.write({ base, main: base, branch: base });
    expect(written.lost).toEqual(named);
    expect(merged.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
    // a name that pointed at the sheet shows #REF!, as Excel makes it (a notice, not a repair)
    expect(written.notices.join('\n')).toMatch(name === 'WithThreeCharts.xlsx' ? /#REF!/ : /./);
    const before = new Set(validatePackage(base, { cells: true }).map(problemKey));
    expect(
      validatePackage(written.buffer, { cells: true }).filter(
        (p) => p.kind === 'package' && !before.has(problemKey(p)),
      ),
    ).toEqual([]);
  });
});
