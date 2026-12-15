/**
 * A row or column inserted or deleted on a sheet that another sheet's
 * formulas read is a change to that sheet only (review 8, the coordinator's
 * decision on the right-or-marked table's finding). The reading sheet's
 * formulas point elsewhere afterwards, but they are the same formulas, moved:
 * its rows are matched with a reference to another sheet counted by its sheet
 * and shape (align.ts), and its formulas compared after every sheet's moves
 * (diff.ts).
 *
 * In the draft, a row and a column inserted and deleted where a formula reads
 * another sheet: the diff shows that line on the sheet read and nothing on any
 * other sheet but formulas that lost their target (#REF!); a merge with a Main
 * that changed the reading formula's row asks nothing. Over every real
 * workbook with formulas that read another sheet, at lines inside the data
 * read (a blank line past the data has nothing to be matched by, in any diff):
 * of the nineteen, one reads another sheet, FormulaEvalTestData_Copy.xlsx,
 * and only past that sheet's data (misc!R1000:R2000), so none is tried today;
 * and over generated workbooks: a data sheet read by a summary sheet in every
 * way a reference can.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { scanRefs } from '../../src/engine/xlsx/formula';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { applyEdit, type Edit } from './builders/edits';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { isKind } from '../../src/engine/common/file-kinds';

const DIR = join(__dirname, '../fixtures/real/xlsx');

type LineEdit = Extract<Edit, { axis: 'row' | 'col' }>;

/** A formula on one sheet reading another: where it is and where it reads. */
interface Reading {
  reader: number;
  r: number;
  c: number;
  read: number;
  row: number;
  col: number;
}

/** The first formula reading each other sheet inside its data, for each sheet, at most `most`. */
function readings(model: WorkbookModel, most = 4): Reading[] {
  const out: Reading[] = [];
  const seen = new Set<string>();
  const index = new Map(model.sheets.map((sheet, i) => [sheet.name.toLowerCase(), i]));
  for (const [reader, sheet] of model.sheets.entries()) {
    const cells = Object.values(sheet.cells).toSorted((x, y) => x.r - y.r || x.c - y.c);
    for (const cell of cells) {
      if (!cell.formula) continue;
      for (const ref of scanRefs(cell.formula)) {
        const read = ref.sheet === undefined ? undefined : index.get(ref.sheet.toLowerCase());
        if (read === undefined || read === reader || seen.has(`${reader}>${read}`)) continue;
        if (ref.kind === 'cols' || ref.kind === 'rows') continue;
        const target = model.sheets[read];
        if (ref.r1 > target.rowCount || ref.c1 > target.colCount) continue;
        seen.add(`${reader}>${read}`);
        out.push({ reader, r: cell.r, c: cell.c, read, row: ref.r1, col: ref.c1 });
        if (out.length >= most) return out;
      }
    }
  }
  return out;
}

/** A line inserted or deleted. */
const isMove = (line: { status: string }) =>
  line.status === 'inserted' || line.status === 'deleted';

/** The line moved on the sheet read, and nothing else; then a merge that asks nothing. */
function check(base: WorkbookModel, reading: Reading, edit: LineEdit): void {
  const draft = applyEdit(base, edit);
  const diff = diffWorkbooks(base, draft);
  const readName = base.sheets[reading.read].name;
  for (const sheet of diff.sheets) {
    const along = edit.axis === 'row' ? sheet.rows : sheet.cols;
    const across = edit.axis === 'row' ? sheet.cols : sheet.rows;
    if (sheet.oldName === readName) {
      expect(
        along.filter(isMove).map((line) => line.status),
        `${readName}: the line itself`,
      ).toContain(edit.kind === 'insert' ? 'inserted' : 'deleted');
      continue;
    }
    const where = sheet.oldName ?? sheet.newName;
    expect(along.filter(isMove), `${where}: lines`).toEqual([]);
    expect(across.filter(isMove), `${where}: lines across`).toEqual([]);
    const changed = sheet.changes.filter(
      (change) =>
        (change.type === 'input' || change.type === 'formula') &&
        !change.after?.formula?.includes('#REF!'),
    );
    expect(
      changed.map(
        (change) =>
          `${change.type} at ${change.newR}:${change.newC} ${change.before?.formula} → ${change.after?.formula}`,
      ),
      `${where}: cells`,
    ).toEqual([]);
  }
  // Main changes the reading formula's row: the merge asks nothing
  const main = applyEdit(base, {
    kind: 'value',
    sheet: reading.reader,
    r: reading.r,
    c: base.sheets[reading.reader].colCount + 1,
    value: 42,
  });
  const merged = xlsxEngine.merge(base, main, draft, {});
  expect(merged.conflicts.map((conflict) => `${conflict.kind} ${conflict.id}`)).toEqual([]);
}

/** A row and a column inserted and deleted where `reading` reads. */
const lineEdits = (reading: Reading): Array<[string, LineEdit]> =>
  (['insert', 'delete'] as const).flatMap((kind): Array<[string, LineEdit]> => [
    [`a row ${kind}ed`, { kind, axis: 'row', sheet: reading.read, at: reading.row }],
    [`a column ${kind}ed`, { kind, axis: 'col', sheet: reading.read, at: reading.col }],
  ]);

const CASES: Array<[string, string, Reading, LineEdit]> = [];
for (const name of readdirSync(DIR).filter((file) => isKind(file, 'xlsx'))) {
  const model = await parseXlsx(readFileSync(join(DIR, name)));
  for (const reading of readings(model)) {
    const where = `${model.sheets[reading.reader].name} reading ${model.sheets[reading.read].name}`;
    for (const [what, edit] of lineEdits(reading))
      CASES.push([name, `${where}: ${what}`, reading, edit]);
  }
}

describe('a line inserted or deleted on a sheet another sheet reads', () => {
  const models = new Map<string, Promise<WorkbookModel>>();
  const modelOf = (name: string) => {
    let model = models.get(name);
    if (!model) models.set(name, (model = parseXlsx(readFileSync(join(DIR, name)))));
    return model;
  };

  if (CASES.length)
    it.each(CASES)('%s, %s', async (name, _what, reading, edit) => {
      check(await modelOf(name), reading, edit);
    });

  // a data sheet S1 (labels in A, numbers in B to D, a formula in E) and a summary sheet S2 reading it
  const READS: Array<(n: number, k: number) => string> = [
    (n) => `SUM(S1!B2:B${n + 1})`,
    (_n, k) => `S1!B${k + 1}*2`,
    (_n, k) => `S1!$C$${k + 1}`,
    (n) => `VLOOKUP("item 3",S1!A2:D${n + 1},3,FALSE)`,
    (n, k) => `INDEX(S1!D2:D${n + 1},${k})`,
    (_n, k) => `AVERAGE(S1!B${k + 1}:D${k + 1})`,
    (n) => `COUNTIF('S1'!B2:B${n + 1},">2")`,
    (n) => `SUMPRODUCT(S1!B2:B${n + 1},S1!C2:C${n + 1})`,
  ];
  const generated = fc.record({
    n: fc.integer({ min: 3, max: 12 }),
    k: fc.integer({ min: 1, max: 3 }),
    reads: fc.subarray([...READS.keys()], { minLength: 2 }),
    labels: fc.boolean(),
    // a formula of the summary's own beside each reading one, which alone would pair its rows
    own: fc.boolean(),
    edit: fc.record({
      kind: fc.constantFrom('insert' as const, 'delete' as const),
      axis: fc.constantFrom('row' as const, 'col' as const),
      at: fc.integer({ min: 1, max: 12 }),
    }),
  });

  it('on generated workbooks, at any line inside the data read', async () => {
    await fc.assert(
      fc.asyncProperty(generated, async ({ n, k, reads, labels, own, edit }) => {
        const data = [
          `<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Q1</t></is></c><c r="C1" t="inlineStr"><is><t>Q2</t></is></c><c r="D1" t="inlineStr"><is><t>Q3</t></is></c></row>`,
          ...Array.from({ length: n }, (_, i) => {
            const r = i + 2;
            return `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>item ${i + 1}</t></is></c><c r="B${r}"><v>${i + 1}</v></c><c r="C${r}"><v>${(i + 1) * 10}</v></c><c r="D${r}"><v>${(i + 1) * 100}</v></c><c r="E${r}"><f>B${r}+C${r}</f><v>${(i + 1) * 11}</v></c></row>`;
          }),
        ].join('');
        const summary = reads
          .map((which, i) => {
            const r = i + 1;
            const label = labels ? `<c r="A${r}" t="inlineStr"><is><t>line ${r}</t></is></c>` : '';
            const formula = READS[which](n, Math.min(k, n)).replaceAll('"', '&quot;');
            return `<row r="${r}">${label}<c r="B${r}"><f>${formula}</f><v>0</v></c>${own ? `<c r="C${r}"><f>B${r}+1</f><v>1</v></c>` : ''}</row>`;
          })
          .join('');
        const file = buildZip(
          workbookParts([
            worksheet(`<sheetData>${data}</sheetData>`),
            worksheet(`<sheetData>${summary}</sheetData>`),
          ]),
        );
        const base = await parseXlsx(file);
        const reading: Reading = { reader: 1, r: 1, c: 2, read: 0, row: 1, col: 1 };
        const limit = edit.axis === 'row' ? n + 1 : 5;
        check(base, reading, { ...edit, sheet: 0, at: Math.min(edit.at, limit) });
      }),
      { numRuns: 60 },
    );
  }, 120_000);
});

describe('the self-check of a merge where each side deletes a row on another sheet', () => {
  // found by writers-accept.test.ts's random merges: the draft deletes misc's row 2, the only
  // row reaching column F, so the file read back ends at E; the check took F as deleted and
  // moved every reference past it, here and on EverythingTests, one column left
  const file = readFileSync(join(DIR, 'FormulaEvalTestData_Copy.xlsx'));
  const deleting = (sheet: string, row: number) =>
    applyEditsDetailed(file, [{ kind: 'deleteRow', sheet, row }]).then((out) => out.buffer);

  it.each([
    ['EverythingTests', 1, 'misc', 2],
    ['misc', 2, 'EverythingTests', 1],
  ] as const)('Main on %s row %i, the draft on %s row %i: clean', async (ms, mr, ds, dr) => {
    const files = { base: file, main: await deleting(ms, mr), branch: await deleting(ds, dr) };
    const [base, main, branch] = await Promise.all(
      [files.base, files.main, files.branch].map((one) => parseXlsx(one)),
    );
    const merged = xlsxEngine.merge(base, main, branch, {});
    expect(merged.conflicts).toEqual([]);
    const written = await parseXlsx((await merged.write(files)).buffer);
    expect(merged.selfCheck(written).residue).toEqual([]);
  });
});
