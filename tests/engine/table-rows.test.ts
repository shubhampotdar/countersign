/**
 * Tables stay whole through row edits (fourth review, item 5): for every
 * table in the real workbooks and a built one with a totals row, each row of
 * the table deleted, every data row deleted, and a row inserted at each of its
 * rows and below it, written by the patch writer, passes the package
 * validator: a header, at least one data row (Excel keeps one empty data row
 * when every one is deleted), the totals row it says it has, a filter that is
 * the table without its totals row, and a sort inside it. A pivot cache whose
 * source is the table keeps a data row too.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../../src/engine/xlsx/a1';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { oneSheet } from './builders/packages';
import { newProblems, writtenOrRefused } from './builders/valid';
import { buildZip } from './builders/zip';

const real = (name: string): Buffer => readFileSync(join(__dirname, '../fixtures/real/xlsx', name));

/** A built sheet S1 with table A1:B5: header, data rows 2 to 4, totals row 5; sorted and filtered. */
function totalsBook(): Buffer {
  const rows = [
    '<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>',
    ...[2, 3, 4].map(
      (r) =>
        `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>n${r}</t></is></c><c r="B${r}"><v>${r}</v></c></row>`,
    ),
    '<row r="5"><c r="A5" t="inlineStr"><is><t>Total</t></is></c><c r="B5"><f>SUBTOTAL(109,T[Amount])</f><v>9</v></c></row>',
  ].join('');
  const table =
    '<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B5" totalsRowCount="1"><autoFilter ref="A1:B4"/><sortState ref="A2:B4"><sortCondition ref="B2:B4"/></sortState><tableColumns count="2"><tableColumn id="1" name="Name" totalsRowLabel="Total"/><tableColumn id="2" name="Amount" totalsRowFunction="sum"/></tableColumns></table>';
  return buildZip(
    oneSheet(
      `<sheetData>${rows}</sheetData><tableParts count="1"><tablePart r:id="rIdT"/></tableParts>`,
    )
      .map((entry) => {
        if (entry.name === 'xl/worksheets/sheet1.xml')
          return {
            ...entry,
            content: String(entry.content).replace(
              '<worksheet ',
              '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
            ),
          };
        if (entry.name === '[Content_Types].xml')
          return {
            ...entry,
            content: String(entry.content).replace(
              '</Types>',
              '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>',
            ),
          };
        return entry;
      })
      .concat([
        {
          name: 'xl/worksheets/_rels/sheet1.xml.rels',
          content:
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        },
        { name: 'xl/tables/table1.xml', content: table },
      ]),
  );
}

interface Table {
  sheet: string;
  r1: number;
  r2: number;
  totals: number;
}

/** Each table of a workbook: its sheet and rows. */
async function tablesOf(bytes: Buffer): Promise<Table[]> {
  const zip = await JSZip.loadAsync(bytes);
  const workbook = must(await zip.file('xl/workbook.xml')?.async('string'), 'workbook');
  const rels = must(await zip.file('xl/_rels/workbook.xml.rels')?.async('string'), 'rels');
  const out: Table[] = [];
  for (const [, name, id] of workbook.matchAll(
    /<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]*)"/g,
  )) {
    const target = must(new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`).exec(rels), id)[1].replace(
      /^\/?(xl\/)?/,
      '',
    );
    const sheetRels = await zip
      .file(`xl/${target.replace(/([^/]*)$/, '_rels/$1.rels')}`)
      ?.async('string');
    for (const [, table] of sheetRels?.matchAll(/Target="\.\.\/tables\/([^"]*)"/g) ?? []) {
      const xml = must(await zip.file(`xl/tables/${table}`)?.async('string'), table);
      const ref = parseRange(must(/<table\b[^>]*?\sref="([^"]*)"/.exec(xml), 'ref')[1]);
      const totals = Number(/totalsRowCount="(\d+)"/.exec(xml)?.[1] ?? 0);
      out.push({ sheet: name, r1: ref.r1, r2: ref.r2, totals });
    }
  }
  return out;
}

/** Row edits around a table: each row deleted, every data row deleted, a row inserted at each row and below it. */
function editsAround(table: Table): Array<[string, CellEdit[]]> {
  const { sheet, r1, r2, totals } = table;
  const out: Array<[string, CellEdit[]]> = [];
  for (let row = r1 + 1; row <= r2; row++)
    out.push([`delete row ${row}`, [{ kind: 'deleteRow', sheet, row }]]);
  const data = r2 - r1 - totals;
  out.push([
    `delete all ${data} data rows`,
    Array.from({ length: data }, (): CellEdit => ({ kind: 'deleteRow', sheet, row: r1 + 1 })),
  ]);
  for (let row = r1 + 1; row <= r2 + 1; row++)
    out.push([`insert row ${row}`, [{ kind: 'insertRow', sheet, row }]]);
  return out;
}

/** The edits refused, by file: each would leave a totals row whose formula names a table the rebuild dropped. */
const REFUSED: Record<string, string[]> = {
  'a table with a totals row': ['S1 delete all 3 data rows'],
};

const FILES = [
  'ExcelPivotTableSample.xlsx',
  'StructuredReferences.xlsx',
  'simple-monthly-budget.xlsx',
];

describe.each([
  ...FILES.map((name): [string, () => Buffer] => [name, () => real(name)]),
  ['a table with a totals row', totalsBook] as [string, () => Buffer],
])('%s', (name, file) => {
  it('keeps every table whole through each row edit around it', async () => {
    const bytes = file();
    const failures: string[] = [];
    const refused: string[] = [];
    for (const table of await tablesOf(bytes))
      for (const [label, edits] of editsAround(table)) {
        // a write that would drop the table its formulas use is refused, saying why
        const out = await writtenOrRefused(applyEditsDetailed(bytes, edits));
        if (!out) {
          refused.push(`${table.sheet} ${label}`);
          continue;
        }
        const problems = newProblems(out.buffer, [bytes], out.notices);
        if (problems.length) failures.push(`${table.sheet} ${label}: ${problems.join('; ')}`);
      }
    expect(failures).toEqual([]);
    expect(refused).toEqual(REFUSED[name] ?? []);
  }, 120_000);
});
