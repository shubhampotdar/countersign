/**
 * Columns inserted, deleted and moved on the patch writer (after round 11):
 * Main's package is patched, not rebuilt. Each cell moves with its column,
 * its style index with it; every formula and address moves as Excel moves it
 * (reference-places.test.ts holds each place on the list); each column's own
 * settings in <cols> (width, style, hiding, outline level) move with it, a
 * deleted column's go with it, and a column the draft inserted has the
 * draft's.
 *
 * The book: labels in A, numbers in B:D, E = SUM(B:D) of its row, F = B*2;
 * B2 bold; C 20 wide, D hidden, E grouped, F bold as a column. Main types
 * over A1; the draft changes the columns.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { cellKey, type WorkbookModel } from '../../src/engine/xlsx/types';
import { columnAttributes } from '../../src/engine/xlsx/col-attributes';
import { newProblems } from './builders/valid';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const STYLES = `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

const letter = (c: number): string => String.fromCodePoint(64 + c);

interface Column {
  /** each row's cell, as written in the column (the row number filled in) */
  cell: (r: number, at: (c: number) => string) => string;
  /** the column's own <col> attributes */
  col?: string;
}

const label: Column = { cell: (r) => `<c r="A${r}" t="inlineStr"><is><t>r${r}</t></is></c>` };
const numbers = (start: number): Column => ({
  cell: (r, at) =>
    `<c r="${at(0)}${r}"${r === 2 && start === 10 ? ' s="1"' : ''}><v>${start + r}</v></c>`,
});
const B = 1;
const C = 2;
const D = 3;

/** The columns of the starting point, each knowing its own place by the letters `at` gives. */
function book(
  order: Array<Column | 'new'>,
  overrides: Record<string, string> = {},
  formulas = true,
  tail = '',
): Buffer {
  // where each original column (by index) sits in this order
  const placeOf = (index: number): string => {
    const at = order.findIndex((column) => column === ORIGINAL[index]);
    return at < 0 ? '#REF!' : letter(at + 1);
  };
  const columns: Column[] = order.map((column) =>
    column === 'new'
      ? {
          cell: (r, at) => `<c r="${at(0)}${r}"><v>${900 + r}</v></c>`,
          col: 'width="30" customWidth="1"',
        }
      : column,
  );
  const rows: string[] = [];
  for (let r = 1; r <= 4; r++) {
    const cells = columns.map((column, i) => {
      const own = letter(i + 1);
      const written = column.cell(r, () => own);
      return written.replace(/r="[A-Z]+(\d+)"/, `r="${own}$1"`);
    });
    // E: the sum of B:D, F: B doubled, after the columns, wherever they are
    const sumAt = letter(columns.length + 1);
    const doubleAt = letter(columns.length + 2);
    const first = placeOf(B);
    const last = placeOf(D);
    if (formulas) {
      cells.push(`<c r="${sumAt}${r}"><f>SUM(${first}${r}:${last}${r})</f></c>`);
      cells.push(`<c r="${doubleAt}${r}"><f>${placeOf(B)}${r}*2</f></c>`);
    }
    const key = `A${r}`;
    const typed = overrides[key];
    if (typed !== undefined && cells[0].includes(`r="A${r}"`))
      cells[0] = `<c r="A${r}" t="inlineStr"><is><t>${typed}</t></is></c>`;
    rows.push(`<row r="${r}">${cells.join('')}</row>`);
  }
  const cols = columns
    .map((column, i) => (column.col ? `<col min="${i + 1}" max="${i + 1}" ${column.col}/>` : ''))
    .join('');
  const sumCol = columns.length + 1;
  const doubleCol = columns.length + 2;
  const colTail = `<col min="${sumCol}" max="${sumCol}" width="9" outlineLevel="1"/><col min="${doubleCol}" max="${doubleCol}" width="9" style="1"/>`;
  const entries = oneSheet(
    `<cols>${cols}${colTail}</cols><sheetData>${rows.join('')}</sheetData>${tail}`,
  );
  const types = entries.find((entry) => entry.name === '[Content_Types].xml');
  const rels = entries.find((entry) => entry.name === 'xl/_rels/workbook.xml.rels');
  if (!types || !rels) throw new Error('the builder writes both');
  types.content = String(types.content).replace(
    '</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
  );
  rels.content = String(rels.content).replace(
    '</Relationships>',
    '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
  );
  return buildZip([...entries, { name: 'xl/styles.xml', content: STYLES }]);
}

const ORIGINAL: Column[] = [
  label,
  numbers(10),
  { ...numbers(20), col: 'width="20" customWidth="1"' },
  { ...numbers(30), col: 'width="9" hidden="1"' },
];

interface Case {
  name: string;
  draft: Array<Column | 'new'>;
  /** the merged sheet's formulas in row 1, by address */
  formulas: Record<string, string>;
  /** the merged sheet's values in row 2, by address */
  values: Record<string, number | string>;
  /** each column's settings in the merged file, as `name=value` joined, by column */
  cols: Record<number, string>;
}

const CASES: Case[] = [
  {
    name: 'a column inserted at C',
    draft: [label, ORIGINAL[B], 'new', ORIGINAL[C], ORIGINAL[D]],
    formulas: { F1: 'SUM(B1:E1)', G1: 'B1*2' },
    values: { A2: 'r2', B2: 12, C2: 902, D2: 22, E2: 32 },
    cols: {
      3: 'customWidth=1 width=30',
      4: 'customWidth=1 width=20',
      5: 'hidden=1 width=9',
      6: 'outlineLevel=1 width=9',
      7: 'style=1 width=9',
    },
  },
  {
    name: 'column C deleted',
    draft: [label, ORIGINAL[B], ORIGINAL[D]],
    formulas: { D1: 'SUM(B1:C1)', E1: 'B1*2' },
    values: { A2: 'r2', B2: 12, C2: 32 },
    cols: { 3: 'hidden=1 width=9', 4: 'outlineLevel=1 width=9', 5: 'style=1 width=9' },
  },
];

/** A sheet filter over `ref` showing the rows whose value in its column `colId` (from 0) is `value`. */
const filter = (ref: string, colId: number, value: number): string =>
  `<autoFilter ref="${ref}"><filterColumn colId="${colId}"><filters><filter val="${value}"/></filters></filterColumn></autoFilter>`;

/** A column's settings as the case says them: its attributes, sorted, `min` and `max` left out. */
const said = (attributes: Record<string, string> | undefined): string =>
  Object.entries(attributes ?? {})
    .map(([name, value]) => `${name}=${value}`)
    .toSorted()
    .join(' ');

async function merged(draftBook: Buffer, formulas = true, tail = '', mainTail = tail) {
  const base = book(ORIGINAL, {}, formulas, tail);
  const main = book(ORIGINAL, { A1: 'main' }, formulas, mainTail);
  const models: WorkbookModel[] = await Promise.all(
    [base, main, draftBook].map((file) => parseXlsx(file)),
  );
  const result = xlsxEngine.merge(models[0], models[1], models[2], {});
  const written = await result.write({ base, main, branch: draftBook });
  return { base, main, result, written };
}

describe('columns on the patch writer', () => {
  it.each(CASES)(
    '$name: patched, cells, styles, formulas and column settings moved',
    async (one) => {
      const { base, main, result, written } = await merged(book(one.draft));
      expect(result.conflicts).toEqual([]);
      expect(written.writer).toBe('patch');
      expect(newProblems(written.buffer, [base, main], written.notices)).toEqual([]);
      const read = await parseXlsx(written.buffer);
      const sheet = read.sheets[0];
      expect(sheet.cells[cellKey(1, 1)]?.value).toBe('main');
      for (const [at, formula] of Object.entries(one.formulas)) {
        const c = at.charCodeAt(0) - 64;
        expect(sheet.cells[cellKey(1, c)]?.formula, at).toBe(formula);
      }
      for (const [at, value] of Object.entries(one.values)) {
        const c = at.charCodeAt(0) - 64;
        expect(sheet.cells[cellKey(2, c)]?.value, at).toBe(value);
      }
      const zip = await JSZip.loadAsync(written.buffer);
      const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
      const columns = columnAttributes(xml);
      for (const [c, settings] of Object.entries(one.cols))
        expect(said(columns.get(Number(c))), `column ${letter(Number(c))}`).toBe(settings);
      // the bold cell moved with its column, its style index with it
      expect(/<c r="B2" s="1"/.test(xml)).toBe(true);
      expect(result.selfCheck(read).ok).toBe(true);
    },
  );

  it('a column inserted inside a sheet filter Main changed: Main’s filter widened, each filtered column still its own', async () => {
    // filtering C (the filter's third column, colId 2) on 23; Main filters it on 24 instead, so
    // Main's filter is kept, and C moves to D: colId 3
    const draft = book(
      [label, ORIGINAL[B], 'new', ORIGINAL[C], ORIGINAL[D]],
      {},
      false,
      filter('A1:E4', 3, 23),
    );
    const { result, written } = await merged(
      draft,
      false,
      filter('A1:D4', 2, 23),
      filter('A1:D4', 2, 24),
    );
    expect(result.conflicts).toEqual([]);
    expect(written.writer).toBe('patch');
    const zip = await JSZip.loadAsync(written.buffer);
    const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
    expect(xml).toContain(
      '<autoFilter ref="A1:E4"><filterColumn colId="3"><filters><filter val="24"/>',
    );
  });

  it('a column moved (cut and inserted after D): patched, its values where the draft has them', async () => {
    // no formulas over the moved column: a move reads as a deletion and an insertion, so a
    // formula over it would change (the merge's business, not the writer's)
    const draft = book([label, ORIGINAL[C], ORIGINAL[D], ORIGINAL[B]], {}, false);
    const { result, written } = await merged(draft, false);
    expect(result.conflicts).toEqual([]);
    expect(written.writer).toBe('patch');
    const read = await parseXlsx(written.buffer);
    const sheet = read.sheets[0];
    expect(sheet.cells[cellKey(1, 1)]?.value).toBe('main');
    expect([2, 3, 4].map((c) => sheet.cells[cellKey(3, c)]?.value)).toEqual([23, 33, 13]);
    expect(result.selfCheck(read).ok).toBe(true);
  });
});
