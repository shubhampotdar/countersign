/**
 * No file Excel would repair leaves the engine (sixth review, should 7, guard
 * J): a fault the validator finds in a written file that none of the files it
 * was written from had fails a merge's self-check, so it is not written, and
 * refuses an edit.
 */
import { describe, expect, it } from 'vitest';
import { InvalidEditError, UnsafeOutputError } from '../../src/engine/common/errors';
import { readPackage } from '../../src/engine/common/archive';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { refuseNewFaults } from '../../src/engine/common/written-faults';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { cellKey } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemParts } from './builders/items';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

/**
 * Table1 over A1:B3 (Name, `header`), and in D1 `formula` when given;
 * without the table when `table` is false; with its column B deleted (the
 * sheet's and the table's) when `table` is 'narrowed'.
 */
function book(header: string, formula: string | null, table: boolean | 'narrowed' = true): Buffer {
  const narrowed = table === 'narrowed';
  const parts = itemParts({
    sheets: [
      {
        name: 'S',
        rows: narrowed
          ? [
              ['Name', 'x'],
              ['a', 0],
              ['b', 0],
            ]
          : [
              ['Name', header, 'x'],
              ['a', 1, 0],
              ['b', 2, 0],
            ],
      },
    ],
  });
  const edit = (name: string, change: (text: string) => string): void => {
    const part = parts.find((candidate) => candidate.name === name);
    if (part) part.content = change(String(part.content));
    else parts.push({ name, content: change('') });
  };
  edit('xl/worksheets/sheet1.xml', (text) =>
    text
      .replace(
        `<c r="${narrowed ? 'B1' : 'C1'}" t="inlineStr"><is><t>x</t></is></c>`,
        formula ? `<c r="D1"><f>${formula}</f><v>3</v></c>` : '',
      )
      .replace(
        '</worksheet>',
        table
          ? '<tableParts count="1"><tablePart r:id="rT"/></tableParts></worksheet>'
          : '</worksheet>',
      ),
  );
  if (!table) return buildZip(parts);
  edit(
    'xl/worksheets/_rels/sheet1.xml.rels',
    () =>
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rT" Type="${R}/table" Target="../tables/table1.xml"/></Relationships>`,
  );
  edit(
    'xl/tables/table1.xml',
    () =>
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:${narrowed ? 'A' : 'B'}3" totalsRowShown="0"><autoFilter ref="A1:${narrowed ? 'A' : 'B'}3"/><tableColumns count="${narrowed ? 1 : 2}"><tableColumn id="1" name="Name"/>${narrowed ? '' : `<tableColumn id="2" name="${header}"/>`}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
  );
  edit('[Content_Types].xml', (text) =>
    text.replace(
      '</Types>',
      `<Override PartName="/xl/tables/table1.xml" ContentType="${TABLE_TYPE}"/></Types>`,
    ),
  );
  return buildZip(parts);
}

describe('a written file Excel would repair', () => {
  it('Main deletes the table’s column Amt, the draft adds a formula naming it: a conflict naming both', async () => {
    const base = book('Amt', null);
    const main = book('Amt', null, 'narrowed');
    const draft = book('Amt', 'SUM(Table1[Amt])');
    const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
    const asked = xlsxEngine.merge(b, m, d, {});
    const conflict = asked.conflicts.find((one) => one.id.startsWith('name|branch|'));
    expect(conflict?.description).toContain('the table column “Table1[Amt]”');
    // kept as merged: #REF! where the column was named, a file Excel opens as it is
    const kept = xlsxEngine.merge(b, m, d, { [conflict?.id ?? '']: 'accept' });
    const written = await kept.write({ base, main, branch: draft });
    const merged = await parseXlsx(written.buffer);
    const formula = Object.values(merged.sheets[0].cells).find((cell) => cell.formula)?.formula;
    expect(formula).toBe('SUM(#REF!)');
    expect(kept.selfCheck(merged).ok).toBe(true);
  });

  it('Main converts the table to a range, the draft adds a formula naming it: a conflict naming both', async () => {
    const base = book('Amt', null);
    const main = book('Amt', null, false);
    const draft = book('Amt', 'SUM(Table1[Amt])');
    const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
    const asked = xlsxEngine.merge(b, m, d, {});
    const conflict = asked.conflicts.find((one) => one.id.startsWith('name|branch|'));
    expect(conflict?.description).toContain('the table “Table1”');
    expect(conflict?.location).toBe('D1');
    // kept as merged: #REF! where the table was named, a file Excel opens as it is
    const kept = xlsxEngine.merge(b, m, d, { [conflict?.id ?? '']: 'accept' });
    const written = await kept.write({ base, main, branch: draft });
    const merged = await parseXlsx(written.buffer);
    expect(merged.sheets[0].cells[cellKey(1, 4)]?.formula).toBe('SUM(#REF!)');
    expect(kept.selfCheck(merged).ok).toBe(true);
  });

  // the ninth review, item 9: a column one side renamed is renamed in the other side's formula
  it.each([
    ['Main adds =SUM(Table1[Amt]), the draft renames Amt', 'main'],
    ['Main renames Amt, the draft adds =SUM(Table1[Amt])', 'branch'],
  ] as const)('%s: the rename is carried, and the file is right', async (_, adder) => {
    const base = book('Amt', null);
    const adding = book('Amt', 'SUM(Table1[Amt])');
    const renaming = book('Amount', null);
    const [main, draft] = adder === 'main' ? [adding, renaming] : [renaming, adding];
    const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base, main, branch: draft });
    const merged = await parseXlsx(written.buffer);
    expect(merged.sheets[0].cells[cellKey(1, 4)]?.formula).toBe('SUM(Table1[Amount])');
    expect(result.selfCheck(merged).ok).toBe(true);
  });

  it('an edit that would write one is refused', async () => {
    await expect(
      applyEditsDetailed(book('Amt', null), [
        { kind: 'set', sheet: 'S', addr: 'D2', input: '=SUM(Table1[Nope])' },
      ]),
    ).rejects.toThrow(InvalidEditError);
  });

  it('a fault the inputs already had does not block', async () => {
    // Main's own file names a column the table does not have; an edit elsewhere is written
    const out = await applyEditsDetailed(book('Amount', 'SUM(Table1[Amt])'), [
      { kind: 'set', sheet: 'S', addr: 'B2', input: '5' },
    ]);
    expect(out.buffer.length).toBeGreaterThan(0);
  });
});

describe('a redline or a stamped copy Word or Excel would repair', () => {
  const sound = buildZip(
    oneSheet('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'),
  );
  // a part with no content type
  const faulty = buildZip([
    ...oneSheet('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'),
    { name: 'xl/extra.bin', content: 'x' },
  ]);

  it('is refused when the fault is new', () => {
    expect(() =>
      refuseNewFaults(
        [sound],
        faulty,
        (bytes) => readPackage(bytes, DEFAULT_LIMITS),
        'The stamped copy',
      ),
    ).toThrow(UnsafeOutputError);
  });

  it('is written when the file it was made from had the fault already', () => {
    expect(() =>
      refuseNewFaults(
        [faulty],
        faulty,
        (bytes) => readPackage(bytes, DEFAULT_LIMITS),
        'The stamped copy',
      ),
    ).not.toThrow();
  });
});
