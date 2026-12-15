/**
 * A value typed into an empty cell that has a format of its own (Tables.xlsx:
 * a styled column), while the other side typed elsewhere: the format did not
 * change, and the merge's model has it as the written file does, though the
 * format's side has no cell there (found by properties.test.ts law 4).
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';

const file = readFileSync(join(__dirname, '../fixtures/real/xlsx/Tables.xlsx'));

describe.each<[string, CellEdit, CellEdit]>([
  [
    'A2, Main typing A1',
    { kind: 'set', sheet: 'Exp1', addr: 'A1', input: '0' },
    { kind: 'set', sheet: 'Exp1', addr: 'A2', input: '0' },
  ],
  [
    'C1, Main deleting row 2',
    { kind: 'deleteRow', sheet: 'Exp1', row: 2 },
    { kind: 'set', sheet: 'Exp1', addr: 'C1', input: '0' },
  ],
])('the draft typing into %s', (_, mainEdit, draftEdit) => {
  it('merges to a model the written file reads back as', async () => {
    const [mainFile, draftFile] = await Promise.all(
      [mainEdit, draftEdit].map(async (edit) => (await applyEditsDetailed(file, [edit])).buffer),
    );
    const [base, main, draft] = await Promise.all(
      [file, mainFile, draftFile].map(async (bytes) => parseXlsx(bytes)),
    );
    const merged = xlsxEngine.merge(base, main, draft, {});
    expect(merged.conflicts).toEqual([]);
    const out = await merged.write({ base: file, main: mainFile, branch: draftFile });
    const diff = diffWorkbooks(merged.model, await parseXlsx(out.buffer));
    expect(diff.sheets.flatMap((sheet) => sheet.changes.map((change) => change.type))).toEqual([]);
  });
});
