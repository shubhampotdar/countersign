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
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { buildDiffContext } from '../../src/engine/xlsx/diff';
import { diffItems } from '../../src/engine/xlsx/items-diff';
import { applyEditsDetailed, writeXlsxTiered, type CellEdit } from '../../src/engine/xlsx/write';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { must } from '../helpers';
import { applyEdit, type Edit } from './builders/edits';
import { oneSheet } from './builders/packages';
import { refusedEdit } from './builders/refused-edits';
import { newProblems, writtenOrRefused } from './builders/valid';
import { buildZip } from './builders/zip';
import { isKind } from '../../src/engine/common/file-kinds';

const DIR = join(__dirname, '../fixtures/real/xlsx');
const FILES = readdirSync(DIR).filter((name) => isKind(name, 'xlsx'));

/** A file edit a person makes in the app: a value typed, a row inserted or deleted. */
function fileEdit(model: WorkbookModel, file: Buffer): fc.Arbitrary<CellEdit> {
  const sheet = fc.constantFrom(...model.sheets.map((one) => one));
  // what the engine refuses on purpose has its own tests
  const refused = refusedEdit(model, file);
  return sheet.chain((one) => {
    const row = fc.integer({ min: 1, max: Math.max(1, Math.min(one.rowCount + 1, 80)) });
    return fc
      .oneof(
        row.map((r): CellEdit => ({ kind: 'insertRow', sheet: one.name, row: r })),
        row.map((r): CellEdit => ({ kind: 'deleteRow', sheet: one.name, row: r })),
        fc.tuple(row, fc.integer({ min: -50, max: 50 })).map(([r, n]): CellEdit => ({
          kind: 'set',
          sheet: one.name,
          addr: `A${r}`,
          input: String(n),
        })),
      )
      .filter((edit) => !refused(edit));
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

/** Read back, as a person's next upload would be, after the package validator finds nothing new in it. */
async function accepted(
  out: { buffer: Buffer; notices?: readonly string[] },
  ...from: Uint8Array[]
): Promise<WorkbookModel> {
  expect(newProblems(out.buffer, from, out.notices)).toEqual([]);
  return parseXlsx(out.buffer);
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
    await expect(accepted(out)).resolves.toBeDefined();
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
      fc.asyncProperty(fileEdit(model, buf), async (edit) => {
        // an edit that deletes a table's header row is refused: the rebuild would drop the table its formulas use
        const out = await writtenOrRefused(
          applyEditsDetailed(buf, [edit]),
          /header row of the table/,
        );
        if (out) await expect(accepted(out, buf)).resolves.toBeDefined();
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
        (await accepted(out, buf)).sheets.find((one) => one.name === sheet.name),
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
        const draft = applyEdit(model, edit);
        const merged = xlsxEngine.merge(model, model, draft, {});
        // the draft is a model only (no file holds its column edit): Main's file is not the draft's, so
        // none is given (the writer under the merge's `write`, which takes the draft's file as optional),
        // and what the engine does not compare is Main's
        const result = mergeWorkbooks(model, model, draft, {});
        // refused before writing, saying why: a sheet removed while a formula elsewhere reads its table,
        // or a table column deleted that one names (a model-only edit leaves it named, where Excel
        // would have broken it)
        const out = await writtenOrRefused(
          writeXlsxTiered(
            result.model,
            result.plan,
            { base: buf, main: buf },
            DEFAULT_LIMITS,
            model,
            undefined,
            draft,
          ),
          /the table|repaired on opening|^$/,
          /names no (table of the workbook|column of )/,
        );
        if (out === null) return;
        // a rebuild that drops a table its formulas use is refused, saying what to do instead
        const check = merged.selfCheck(await parseXlsx(out.buffer));
        if (check.wayThrough) {
          expect(check.wayThrough).toContain('cannot be merged by Countersign yet');
          expect(check.ok).toBe(false);
          expect(check.residue.every((line) => line.includes('names no table'))).toBe(true);
          return;
        }
        await expect(accepted(out, buf)).resolves.toBeDefined();
      }),
      { numRuns: 3 },
    );
  }, 120_000);

  it('accepts what a merge of changes on both sides writes, and checks it clean', async () => {
    // the starting point, read once: a merge reads it and leaves it as it was
    const base = await parseXlsx(buf);
    // a side whose edit is refused (it deletes a table's header row) is not a version to merge
    const refusedOr = (edit: CellEdit) =>
      writtenOrRefused(applyEditsDetailed(buf, [edit]), /header row of the table/);
    // each edit written once, the same edit drawn for both sides (or again) taking that file
    const writes = new Map<string, ReturnType<typeof refusedOr>>();
    const written = (edit: CellEdit) => {
      const key = JSON.stringify(edit);
      if (!writes.has(key)) writes.set(key, refusedOr(edit));
      return must(writes.get(key), key);
    };
    await fc.assert(
      fc.asyncProperty(fileEdit(base, buf), fileEdit(base, buf), async (mainEdit, branchEdit) => {
        const [mainOut, branchOut] = [await written(mainEdit), await written(branchEdit)];
        if (!mainOut || !branchOut) return;
        const files = { base: buf, main: mainOut.buffer, branch: branchOut.buffer };
        const [main, branch] = await Promise.all([parseXlsx(files.main), parseXlsx(files.branch)]);
        const merged = xlsxEngine.merge(base, main, branch, {});
        const out = await merged.write(files);
        const read = await accepted(out, files.base, files.main, files.branch);
        // an undecided conflict leaves Main's side, which the check reports; decided or none, it is clean
        if (!merged.unresolved.length) expect(merged.selfCheck(read).residue).toEqual([]);
      }),
      { numRuns: 3 },
    );
  }, 240_000);
});

/** Row numbers of a range such as "A3:D10" after a row edit, as Excel moves them. */
function movedRows(ref: string, edit: { kind: 'insertRow' | 'deleteRow'; row: number }) {
  const [top, bottom] = [...ref.matchAll(/\d+/g)].map((m) => Number(m[0]));
  const end = bottom ?? top;
  const move = (n: number, last: boolean): number => {
    if (edit.kind === 'insertRow') return n >= edit.row ? n + 1 : n;
    return n > edit.row || (last && n === edit.row) ? n - 1 : n;
  };
  return [move(top, false), move(end, true)];
}

/** Relationship ids and their targets. */
const targets = (rels: string): Map<string, string> =>
  new Map(
    [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [
      /Id="([^"]+)"/.exec(m[0])?.[1] ?? '',
      /Target="([^"]+)"/.exec(m[0])?.[1] ?? '',
    ]),
  );

/** The sheet each table part belongs to, by the workbook's and sheets' relationships. */
async function tableSheets(zip: JSZip): Promise<Map<string, string>> {
  const text = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
  const workbookRels = targets(await text('xl/_rels/workbook.xml.rels'));
  const out = new Map<string, string>();
  for (const m of (await text('xl/workbook.xml')).matchAll(/<sheet\b[^>]*>/g)) {
    const sheetName = /name="([^"]+)"/.exec(m[0])?.[1] ?? '';
    const target = workbookRels.get(/r:id="([^"]+)"/.exec(m[0])?.[1] ?? '') ?? '';
    const file =
      target
        .replace(/^\/?(xl\/)?/, '')
        .split('/')
        .at(-1) ?? '';
    for (const tableTarget of targets(await text(`xl/worksheets/_rels/${file}.rels`)).values())
      if (/tables\//.test(tableTarget))
        out.set(`xl/tables/${tableTarget.split('/').at(-1)}`, sheetName.replace(/&amp;/g, '&'));
  }
  return out;
}

/** Each sheet part's notes by cell, and the cells their boxes in the legacy drawing show. */
async function notesAndBoxes(zip: JSZip): Promise<Array<[string[], string[]]>> {
  const out: Array<[string[], string[]]> = [];
  for (const rels of zip.file(/^xl\/worksheets\/_rels\/[^/]+\.rels$/)) {
    const text = await rels.async('string');
    const target = (type: RegExp) =>
      [...text.matchAll(/<Relationship\b[^>]*>/g)]
        .map((m) => m[0])
        .find((rel) => type.test(rel))
        ?.match(/Target="(?:\.\.\/)?([^"]+)"/)?.[1]
        ?.replace(/^\/?(xl\/)?/, 'xl/');
    const comments = target(/\/comments"/);
    const vml = target(/\/vmlDrawing"/);
    if (!comments || !vml) continue;
    const refs = [
      ...(await must(zip.file(comments), comments).async('string')).matchAll(
        /<comment ref="([A-Z]+)(\d+)"/g,
      ),
    ].map((m) => `${m[2]}:${m[1]}`);
    const boxes = [
      ...(await must(zip.file(vml), vml).async('string')).matchAll(
        /<v:shape\b[\s\S]*?<\/v:shape>/g,
      ),
    ]
      .map((m) => m[0])
      .filter((shape) => /ObjectType="Note"/.test(shape))
      .map((shape) => {
        const row = Number(/<x:Row>(\d+)/.exec(shape)?.[1]) + 1;
        const col = Number(/<x:Column>(\d+)/.exec(shape)?.[1]);
        let letters = '';
        for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26))
          letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
        return `${row}:${letters}`;
      });
    out.push([refs.toSorted(), boxes.toSorted()]);
  }
  return out;
}

describe.each(FILES)('%s: a row edit keeps its parts, pointing at the right rows', (name) => {
  const buf = readFileSync(join(DIR, name));

  it.each([
    ['insertRow', 2],
    ['deleteRow', 2],
    ['insertRow', 5],
    ['deleteRow', 6],
  ] as const)(
    '%s at row %i, on every sheet',
    async (kind, row) => {
      const before = await parseXlsx(buf);
      const tablesBefore = new Map<string, string>();
      const zipBefore = await JSZip.loadAsync(buf);
      for (const file of zipBefore.file(/^xl\/tables\/[^/]+\.xml$/))
        tablesBefore.set(
          file.name,
          must(/<table\b[^>]*\bref="([^"]+)"/.exec(await file.async('string')), 'ref')[1],
        );
      const owners = await tableSheets(zipBefore);
      for (const sheet of before.sheets) {
        if (row > sheet.rowCount) continue;
        const edit = { kind, sheet: sheet.name, row };
        const out = await applyEditsDetailed(buf, [edit]);
        if (out.writer === 'rebuild') {
          // only what Excel itself would not do, or a table's header row cut
          expect(out.reason).toMatch(/header row of the table|inside a pivot table|every row/);
          continue;
        }
        const after = await parseXlsx(out.buffer);
        // the items only moved with their rows: inserting changes none; deleting removes what was on the row.
        // The diff's item lists, as the diff makes them (diffWorkbooks spreads these in whole), without the
        // cells, column settings and package residue it also compares, which nothing here reads
        const { transforms } = buildDiffContext(before, after);
        const diff = diffItems(before, after, (sheetName) =>
          transforms.get(sheetName.toLowerCase()),
        );
        for (const list of [
          'definedNames',
          'cellNotes',
          'dataValidations',
          'conditionalFormats',
        ] as const)
          for (const change of diff[list])
            if (kind === 'insertRow') expect.fail(`${list}: ${JSON.stringify(change)}`);
            else
              expect(
                change.change === 'removed' || `${change.after}`.includes('#REF!'),
                JSON.stringify(change),
              ).toBe(true);
        // tables of the edited sheet follow their rows; the others stay
        const zipAfter = await JSZip.loadAsync(out.buffer);
        for (const [path, ref] of tablesBefore) {
          const now = must(
            /<table\b[^>]*\bref="([^"]+)"/.exec(
              await must(zipAfter.file(path), path).async('string'),
            ),
            'ref',
          )[1];
          const onSheet = owners.get(path) === sheet.name;
          const rows = [...now.matchAll(/\d+/g)].map((m) => Number(m[0]));
          expect(rows).toEqual(
            onSheet ? movedRows(ref, edit) : [...ref.matchAll(/\d+/g)].map((m) => Number(m[0])),
          );
        }
        for (const [notes, boxes] of await notesAndBoxes(zipAfter)) expect(boxes).toEqual(notes);
      }
    },
    120_000,
  );
});
