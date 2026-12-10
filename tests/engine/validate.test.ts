/**
 * The package validator (fourth review, check b) finds each fault it is for,
 * and nothing in a package that has none.
 */
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { readWorkbook } from '../../src/engine/xlsx/parse';
import { writtenNotices } from '../../src/engine/xlsx/write';
import { ONE_CELL, oneSheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

const ROWS =
  '<sheetData>' +
  [1, 2, 3, 4]
    .map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r}</v></c></row>`)
    .join('') +
  '</sheetData>';

const messages = (entries: RawEntry[]): string[] =>
  validatePackage(buildZip(entries), { cells: true }).map((problem) => problem.message);

/** A sheet with a table part, `tableXml` its content. */
function withTable(tableXml: string): RawEntry[] {
  return oneSheet(`${ROWS}<tableParts count="1"><tablePart r:id="rIdT"/></tableParts>`)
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
      {
        name: 'xl/tables/table1.xml',
        content: `<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ${tableXml}</table>`,
      },
    ]);
}

const COLUMNS =
  '<tableColumns count="2"><tableColumn id="1" name="1"/><tableColumn id="2" name="1"/></tableColumns>';

describe('the package validator', () => {
  it('finds nothing in a sound workbook with a table', () => {
    expect(
      messages(
        withTable(
          `id="1" name="T" displayName="T" ref="A1:B4"><autoFilter ref="A1:B4"/>${COLUMNS}`,
        ),
      ),
    ).toEqual([]);
  });

  it('finds a relationship to a missing part, an r:id that does not resolve, and a part with no content type', () => {
    const entries = withTable(`id="1" name="T" displayName="T" ref="A1:B4">${COLUMNS}`)
      .filter((entry) => entry.name !== 'xl/tables/table1.xml')
      .map((entry) =>
        entry.name === 'xl/worksheets/sheet1.xml'
          ? {
              ...entry,
              content: String(entry.content).replace(
                '</sheetData>',
                '</sheetData><drawing r:id="rIdNone"/>',
              ),
            }
          : entry,
      )
      .concat([{ name: 'xl/stray.bin', content: 'x' }]);
    expect(messages(entries)).toEqual([
      'no content type covers this part',
      'a content type is declared for a part that is not there',
      '“rIdT” points at “xl/tables/table1.xml”, which is not there',
      'the relationship “rIdNone” it uses is not in its relationships',
    ]);
  });

  it('finds a table with no data row, a filter over its totals row, a wrong column count and a sort outside it', () => {
    expect(messages(withTable(`id="1" name="T" displayName="T" ref="A1:B1">${COLUMNS}`))).toEqual([
      'S1 (xl/tables/table1.xml): the table A1:B1 has no data row (1 header and 0 totals rows)',
    ]);
    const found = messages(
      withTable(
        `id="1" name="T" displayName="T" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B4"><sortState ref="A2:B9"/></autoFilter><tableColumns count="1"><tableColumn id="1" name="1"/></tableColumns>`,
      ),
    );
    expect(found).toEqual([
      "S1 (xl/tables/table1.xml): the table A1:B4's filter is A1:B4, not the table without its totals row",
      'S1 (xl/tables/table1.xml): the table A1:B4 is 2 columns wide but lists 1 (count 1)',
      'S1 (xl/tables/table1.xml): the table A1:B4 sorts A2:B9, outside it',
    ]);
  });

  it('finds a one-cell merge, an empty sqref and a #REF! in a rule', () => {
    const problems = validatePackage(
      buildZip(
        oneSheet(
          `${ROWS}<mergeCells count="1"><mergeCell ref="A2:A2"/></mergeCells>` +
            '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>#REF!&gt;0</formula></cfRule></conditionalFormatting>' +
            '<dataValidations count="1"><dataValidation type="whole" sqref=""><formula1>0</formula1></dataValidation></dataValidations>',
        ),
      ),
    );
    expect(problems).toEqual([
      { kind: 'package', where: 'S1', message: 'a one-cell or empty merge (“A2:A2”)' },
      { kind: 'package', where: 'S1', message: 'an empty sqref (sqref="")' },
      { kind: 'ref', where: 'S1', message: '#REF! in a rule formula: #REF!&gt;0' },
    ]);
  });

  it('finds an array formula off its range, a cm with no metadata and a shared group with no first cell', () => {
    const found = messages(
      oneSheet(
        '<sheetData><row r="1"><c r="A1" cm="1"><f t="array" ref="B1:B2">1</f><v>1</v></c>' +
          '<c r="B1"><f t="shared" si="0"/><v>1</v></c></row></sheetData>',
      ),
    );
    expect(found).toEqual([
      'S1!A1: cm="1" is not in the metadata (0 cell metadata records)',
      "S1!A1: its array formula's range “B1:B2” does not start at it",
      'S1: the shared formula group 0 has no first cell holding its formula',
    ]);
  });
});

describe('the check of a written file', () => {
  it('names a written file grown past a limit instead of failing the write', () => {
    const input = buildZip(oneSheet(ONE_CELL));
    const limits = { ...DEFAULT_LIMITS, uncompressedBytes: 600 };
    expect(writtenNotices(readWorkbook(input, DEFAULT_LIMITS), input, limits)).toEqual([
      expect.stringMatching(
        /^The written file is over the engine’s limits, so it was not checked for what Excel would repair, and the engine will not read it again: The file unpacks to /,
      ),
    ]);
  });
});
