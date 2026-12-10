/**
 * Guard P (review 7): what changes formula values without changing a cell.
 *
 * | Setting                                  | Changes                         | A merge carrying the draft's change          | An edit in a file that has it          |
 * | ---------------------------------------- | ------------------------------- | -------------------------------------------- | -------------------------------------- |
 * | a hidden row, a filter (row hidden)      | SUBTOTAL, AGGREGATE             | those over the row marked, Excel recalculates | not changed by an edit                 |
 * | a hidden column                          | nothing (SUBTOTAL counts rows)  | carried, nothing marked                      | computed                               |
 * | precision as displayed (fullPrecision=0) | every formula                   | every formula marked, Excel recalculates     | the formulas it reaches marked         |
 * | iteration (iterate, its count and delta) | circular formulas               | every formula marked, Excel recalculates     | a circular formula is never computed   |
 * | the date system (date1904)               | every date                      | not carried: Main's kept, and named          | dates written in the file's own system |
 *
 * Before, a merge carried each of these and marked nothing, and an edit
 * computed in full precision a file that asks for precision as displayed.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemWorkbook } from './builders/items';

type Change = (xml: string) => string;

/** A1 a number; B1 reads it, B2 a SUBTOTAL over A1:A3, B3 a date from A2; cached values Excel's. */
async function book(a1: number, workbook?: Change, sheet?: Change): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    itemWorkbook({
      sheets: [
        {
          name: 'S',
          rows: [
            [a1, 0],
            [2, 0],
            [3, 0],
          ],
        },
      ],
    }),
  );
  let xml = await (zip.file('xl/worksheets/sheet1.xml')?.async('string') ?? '');
  xml = xml
    .replace(/<c r="B1"[^>]*>.*?<\/c>/, `<c r="B1"><f>A1*1.005</f><v>${a1 * 1.005}</v></c>`)
    .replace(/<c r="B2"[^>]*>.*?<\/c>/, `<c r="B2"><f>SUBTOTAL(109,A1:A3)</f><v>${a1 + 5}</v></c>`)
    .replace(/<c r="B3"[^>]*>.*?<\/c>/, `<c r="B3"><f>DATE(2024,1,1)+A2</f><v>45294</v></c>`);
  zip.file('xl/worksheets/sheet1.xml', sheet ? sheet(xml) : xml);
  if (workbook)
    zip.file(
      'xl/workbook.xml',
      workbook(await (zip.file('xl/workbook.xml')?.async('string') ?? '')),
    );
  return zip.generateAsync({ type: 'nodebuffer' });
}

const calcPr =
  (attributes: string): Change =>
  (xml) =>
    /<calcPr/.test(xml)
      ? xml.replace(/<calcPr/, `<calcPr ${attributes}`)
      : xml.replace('</workbook>', `<calcPr ${attributes}/></workbook>`);
const date1904: Change = (xml) =>
  /<workbookPr/.test(xml)
    ? xml.replace(/<workbookPr/, '<workbookPr date1904="1"')
    : xml.replace('<sheets>', '<workbookPr date1904="1"/><sheets>');
const hiddenColumn: Change = (xml) =>
  xml.replace(
    '<sheetData>',
    '<cols><col min="1" max="1" width="9" hidden="1" customWidth="1"/></cols><sheetData>',
  );
const filtered: Change = (xml) =>
  xml
    .replace('<row r="2"', '<row r="2" hidden="1"')
    .replace(
      '</sheetData>',
      '</sheetData><autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter>',
    );

/** Main types A1; the draft changes only the setting. */
async function merged(workbook?: Change, sheet?: Change) {
  const [base, main, draft] = await Promise.all([
    book(1.234),
    book(9.876),
    book(1.234, workbook, sheet),
  ]);
  const result = xlsxEngine.merge(
    await parseXlsx(base),
    await parseXlsx(main),
    await parseXlsx(draft),
    {},
  );
  expect(result.unresolved).toEqual([]);
  const out = await result.write({ base, main, branch: draft });
  expect(result.selfCheck(await parseXlsx(out.buffer)).ok).toBe(true);
  const zip = await JSZip.loadAsync(out.buffer);
  return {
    workbook: await (zip.file('xl/workbook.xml')?.async('string') ?? ''),
    notRecalculated: out.notRecalculated ?? [],
    lost: out.lost ?? [],
  };
}

describe('guard P: a merge carrying the draft’s change to a setting', () => {
  it('a filter hiding a row: the SUBTOTAL over it marked, Excel recalculates', async () => {
    const out = await merged(undefined, filtered);
    expect(out.notRecalculated).toEqual(['S!B2']);
    expect(out.workbook).toMatch(/fullCalcOnLoad="1"/);
  });

  it('a hidden column: carried, nothing marked', async () => {
    const out = await merged(undefined, hiddenColumn);
    expect(out.notRecalculated).toEqual([]);
    expect(out.lost).toEqual([]);
  });

  it.each([
    ['precision as displayed', 'fullPrecision="0"'],
    ['iteration', 'iterate="1" iterateCount="5"'],
  ])('%s: carried, every formula marked, Excel recalculates', async (_name, attributes) => {
    const out = await merged(calcPr(attributes));
    expect(out.workbook).toContain(attributes);
    expect(out.notRecalculated).toEqual(['S!B1', 'S!B2', 'S!B3']);
    expect(out.workbook).toMatch(/fullCalcOnLoad="1"/);
  });

  it('the date system: not carried, Main’s kept, and named', async () => {
    const out = await merged(date1904);
    expect(out.workbook).not.toContain('date1904');
    expect(out.lost).toEqual([
      'The draft’s change to the workbook’s date system (dates counted from 1900 or 1904) is not in the merged file: every date in it would move by four years. Main’s is kept.',
    ]);
  });
});

const edit = async (workbook?: Change) =>
  applyEditsDetailed(await book(1.234, workbook), [
    { kind: 'set', sheet: 'S', addr: 'A1', input: '9.876' },
  ]);

describe('guard P: an edit in a file with a setting', () => {
  it('precision as displayed: the formulas the change reaches keep Excel’s values, marked', async () => {
    const out = await edit(calcPr('fullPrecision="0"'));
    expect(out.notRecalculated).toEqual(['S!B1', 'S!B2']);
  });

  it.each([
    ['no setting', undefined],
    ['iteration, with no circular formula', calcPr('iterate="1"')],
    ['the 1904 date system', date1904],
  ])('%s: computed', async (_name, workbook) => {
    const out = await edit(workbook);
    expect(out.notRecalculated ?? []).toEqual([]);
    const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
    expect(cells['1:2']?.value).toBeCloseTo(9.876 * 1.005, 12);
  });
});
