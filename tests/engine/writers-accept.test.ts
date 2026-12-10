/**
 * Anything a writer produces from a file the engine accepted, the engine
 * accepts (third review, items 6 and 9): every real workbook through row
 * inserts and deletes, through merges of generated column, row, sheet and
 * value edits, and through merges where both sides changed something.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { must } from '../helpers';
import { applyEdit, type Edit } from './builders/edits';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const DIR = join(__dirname, '../fixtures/real/xlsx');
const FILES = readdirSync(DIR).filter((name) => name.endsWith('.xlsx'));

/** A file edit a person makes in the app: a value typed, a row inserted or deleted. */
function fileEdit(model: WorkbookModel): fc.Arbitrary<CellEdit> {
  const sheet = fc.constantFrom(...model.sheets.map((one) => one));
  return sheet.chain((one) => {
    const row = fc.integer({ min: 1, max: Math.max(1, Math.min(one.rowCount + 1, 80)) });
    return fc.oneof(
      row.map((r): CellEdit => ({ kind: 'insertRow', sheet: one.name, row: r })),
      row.map((r): CellEdit => ({ kind: 'deleteRow', sheet: one.name, row: r })),
      fc.tuple(row, fc.integer({ min: -50, max: 50 })).map(([r, n]): CellEdit => ({
        kind: 'set',
        sheet: one.name,
        addr: `A${r}`,
        input: String(n),
      })),
    );
  });
}

/** A model-level edit, for what the app cannot edit in a file: columns, and a sheet deleted (one added needs a file holding it). */
function modelEdit(model: WorkbookModel): fc.Arbitrary<Edit> {
  const sheet = fc.nat(model.sheets.length - 1);
  const cols = Math.max(1, Math.min(...model.sheets.map((one) => one.colCount)));
  return fc.oneof(
    fc.record({
      kind: fc.constantFrom('insert' as const, 'delete' as const),
      axis: fc.constant('col' as const),
      sheet,
      at: fc.integer({ min: 1, max: cols }),
    }),
    fc.record({ kind: fc.constant('deleteSheet' as const), sheet }),
  );
}

/** Read back, as a person's next upload would be. */
async function accepted(buffer: Buffer): Promise<WorkbookModel> {
  return parseXlsx(buffer);
}

describe('a row delete that empties a range list', () => {
  const rows = [1, 2, 3, 4, 5]
    .map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r}</v></c></row>`)
    .join('');
  const sheet =
    `<sheetData>${rows}</sheetData>` +
    '<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>' +
    '<conditionalFormatting sqref="A2"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="A2 A4"><cfRule type="cellIs" priority="2" operator="lessThan"><formula>9</formula></cfRule></conditionalFormatting>' +
    '<dataValidations count="2"><dataValidation type="whole" sqref="B2"><formula1>0</formula1></dataValidation><dataValidation type="whole" sqref="B5"><formula1>1</formula1></dataValidation></dataValidations>' +
    '<hyperlinks><hyperlink ref="A2" location="S1!A1"/></hyperlinks>';

  it('removes each element left with no range, fixes the counts, and reads its own output', async () => {
    const out = await applyEditsDetailed(buildZip(oneSheet(sheet)), [
      { kind: 'deleteRow', sheet: 'S1', row: 2 },
    ]);
    await expect(accepted(out.buffer)).resolves.toBeDefined();
    const zip = await JSZip.loadAsync(out.buffer);
    const xml = await must(zip.file('xl/worksheets/sheet1.xml'), 'the sheet').async('string');
    expect(xml).not.toMatch(/(sqref|ref)=""/);
    expect(xml).not.toMatch(/<mergeCells|<hyperlinks/);
    expect(xml).toMatch(/<dataValidations count="1"><dataValidation type="whole" sqref="B4">/);
    expect(xml.match(/<conditionalFormatting /g)).toHaveLength(1);
    expect(xml).toMatch(/<conditionalFormatting sqref="A3">/);
  });
});

describe.each(FILES)('%s', (name) => {
  const buf = readFileSync(join(DIR, name));

  it('accepts every row edit it writes', async () => {
    const model = await parseXlsx(buf);
    await fc.assert(
      fc.asyncProperty(fileEdit(model), async (edit) => {
        const out = await applyEditsDetailed(buf, [edit]);
        await expect(accepted(out.buffer)).resolves.toBeDefined();
      }),
      { numRuns: 4 },
    );
  }, 120_000);

  it('keeps every constant, dates included, through a row delete', async () => {
    const model = await parseXlsx(buf);
    for (const sheet of model.sheets.filter((one) => one.rowCount > 1)) {
      const row = Math.ceil(sheet.rowCount / 2);
      const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: sheet.name, row }]);
      const after = must(
        (await accepted(out.buffer)).sheets.find((one) => one.name === sheet.name),
        `the sheet ${sheet.name}`,
      );
      for (const cell of Object.values(sheet.cells)) {
        if (cell.formula || cell.r === row) continue;
        const r = cell.r > row ? cell.r - 1 : cell.r;
        expect(
          after.cells[`${r}:${cell.c}`]?.value,
          `${sheet.name} row ${cell.r} column ${cell.c}`,
        ).toEqual(cell.value);
      }
    }
  }, 120_000);

  it('accepts what a merge of generated column and sheet edits writes', async () => {
    const model = await parseXlsx(buf);
    await fc.assert(
      fc.asyncProperty(modelEdit(model), async (edit) => {
        const merged = xlsxEngine.merge(model, model, applyEdit(model, edit), {});
        const out = await merged.write({ base: buf, main: buf, branch: buf });
        await expect(accepted(out.buffer)).resolves.toBeDefined();
      }),
      { numRuns: 3 },
    );
  }, 120_000);

  it('accepts what a merge of changes on both sides writes, and checks it clean', async () => {
    const model = await parseXlsx(buf);
    await fc.assert(
      fc.asyncProperty(fileEdit(model), fileEdit(model), async (mainEdit, branchEdit) => {
        const files = {
          base: buf,
          main: (await applyEditsDetailed(buf, [mainEdit])).buffer,
          branch: (await applyEditsDetailed(buf, [branchEdit])).buffer,
        };
        const [base, main, branch] = await Promise.all([
          parseXlsx(files.base),
          parseXlsx(files.main),
          parseXlsx(files.branch),
        ]);
        const merged = xlsxEngine.merge(base, main, branch, {});
        const out = await merged.write(files);
        const written = await accepted(out.buffer);
        // an undecided conflict leaves Main's side, which the check reports; decided or none, it is clean
        if (!merged.unresolved.length) expect(merged.selfCheck(written).residue).toEqual([]);
      }),
      { numRuns: 3 },
    );
  }, 240_000);
});
