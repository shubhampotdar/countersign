/**
 * A table's calculated-column and totals-row formulas move with the rows they
 * refer to (sixth review, must 5): after a row edit on another sheet, the
 * table part says what the cells say, so the next row Excel adds to the table
 * gets the right formula. In a merge too, where the draft's rows moved.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemParts } from './builders/items';
import { buildZip } from './builders/zip';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

/** Sheet T with Table1 (Name, Amt, Tax = Amt × Rates!A2) and its totals row; Rates!A2 holds the rate. */
function book(rates: Array<Array<number | string>> = [['rate'], [0.2]]): Buffer {
  const parts = itemParts({
    sheets: [
      {
        name: 'T',
        rows: [
          ['Name', 'Amt', 'Tax'],
          ['a', 10, 0],
          ['b', 20, 0],
          ['Total', 0, 0],
        ],
      },
      { name: 'Rates', rows: rates },
    ],
  });
  const edit = (name: string, change: (text: string) => string): void => {
    const part = parts.find((candidate) => candidate.name === name);
    if (part) part.content = change(String(part.content));
    else parts.push({ name, content: change('') });
  };
  edit('xl/worksheets/sheet1.xml', (text) =>
    text
      .replace('<c r="C2"><v>0</v></c>', '<c r="C2"><f>T!B2*Rates!$A$2</f><v>2</v></c>')
      .replace('<c r="C3"><v>0</v></c>', '<c r="C3"><f>T!B3*Rates!$A$2</f><v>4</v></c>')
      .replace('<c r="C4"><v>0</v></c>', '<c r="C4"><f>SUM(C2:C3)+Rates!$A$2*0</f><v>6</v></c>')
      .replace(
        '</worksheet>',
        '<tableParts count="1"><tablePart r:id="rT"/></tableParts></worksheet>',
      ),
  );
  edit(
    'xl/worksheets/_rels/sheet1.xml.rels',
    () =>
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rT" Type="${R}/table" Target="../tables/table1.xml"/></Relationships>`,
  );
  edit(
    'xl/tables/table1.xml',
    () =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:C4" totalsRowCount="1">' +
      '<autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Name" totalsRowLabel="Total"/><tableColumn id="2" name="Amt"/>' +
      '<tableColumn id="3" name="Tax" totalsRowFunction="custom"><calculatedColumnFormula>Table1[[#This Row],[Amt]]*Rates!$A$2</calculatedColumnFormula>' +
      '<totalsRowFormula>SUM(Table1[Tax])+Rates!$A$2*0</totalsRowFormula></tableColumn></tableColumns>' +
      '<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>',
  );
  edit('[Content_Types].xml', (text) =>
    text.replace(
      '</Types>',
      `<Override PartName="/xl/tables/table1.xml" ContentType="${TABLE_TYPE}"/></Types>`,
    ),
  );
  return buildZip(parts);
}

async function tableFormulas(buffer: Buffer): Promise<string[]> {
  const xml =
    (await (await JSZip.loadAsync(buffer)).file('xl/tables/table1.xml')?.async('string')) ?? '';
  return [...xml.matchAll(/<(calculatedColumnFormula|totalsRowFormula)>([^<]*)</g)].map(
    (match) => match[2],
  );
}

describe('a table’s own formulas move with the rows they read', () => {
  it.each([
    ['inserted', 'insertRow' as const, '$A$3'],
    ['deleted', 'deleteRow' as const, '$A$1'],
  ])('a row %s on the sheet they read', async (_, kind, now) => {
    const out = await applyEditsDetailed(book(), [{ kind, sheet: 'Rates', row: 1 }]);
    expect(await tableFormulas(out.buffer)).toEqual([
      `Table1[[#This Row],[Amt]]*Rates!${now}`,
      `SUM(Table1[Tax])+Rates!${now}*0`,
    ]);
  });

  it('in a merge whose draft inserted a row there, with nothing named', async () => {
    const base = book();
    const draft = await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'Rates', row: 1 }]);
    const [b, m, d] = await Promise.all([
      parseXlsx(base),
      parseXlsx(base),
      parseXlsx(draft.buffer),
    ]);
    const merged = xlsxEngine.merge(b, m, d, {});
    const written = await merged.write({ base, main: base, branch: draft.buffer });
    expect(written.lost ?? []).toEqual([]);
    expect(await tableFormulas(written.buffer)).toEqual(await tableFormulas(draft.buffer));
  });
});
