/**
 * Both sides replacing the same rows, columns or paragraphs, differently, is a
 * conflict: the result holds one side's version, never both (third review,
 * item 1), and the self-check accepts either decision.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import type { MergeConflict } from '../../src/engine/types';
import { makeXlsx, type Spec } from '../helpers';
import { buildZip } from './builders/zip';
import { documentParts } from './builders/packages';

const ROWS = 8;
const COLS = 4;

/** A sheet "S" of ROWS x COLS numbers, `value` giving each. */
function sheet(value: (r: number, c: number) => number): Spec {
  return {
    S: Array.from({ length: ROWS }, (_, i) =>
      Array.from({ length: COLS }, (__, j) => value(i + 1, j + 1)),
    ),
  };
}

const plain = (r: number, c: number): number => r * 100 + c;
/** Rows 3 and 6 rewritten in full: nothing left to pair them with the starting point's. */
const rewritten = (shift: number) => (r: number, c: number) =>
  r === 3 || r === 6 ? -(r * 100 + c) * shift : plain(r, c);

const decideAll = (conflicts: MergeConflict[], choice: string): Record<string, string> =>
  Object.fromEntries(conflicts.map((conflict) => [conflict.id, choice]));

describe('both sides replace the same rows', async () => {
  const files = {
    base: await makeXlsx(sheet(plain)),
    main: await makeXlsx(sheet(rewritten(1))),
    branch: await makeXlsx(sheet(rewritten(2))),
  };
  const [base, main, branch] = await Promise.all([
    parseXlsx(files.base),
    parseXlsx(files.main),
    parseXlsx(files.branch),
  ]);

  it('is a conflict per replaced row, and the result keeps the row count', () => {
    const merged = xlsxEngine.merge(base, main, branch, {});
    const kinds = merged.conflicts.map((conflict) => conflict.kind);
    expect(kinds).toEqual(['row-replace', 'row-replace']);
    expect(merged.model.sheets[0].rowCount).toBe(ROWS);
  });

  it.each(['main', 'branch'])(
    'holds only %s’s rows when that is decided, and checks clean',
    async (choice) => {
      const first = xlsxEngine.merge(base, main, branch, {});
      const merged = xlsxEngine.merge(base, main, branch, decideAll(first.conflicts, choice));
      const cells = merged.model.sheets[0].cells;
      const shift = choice === 'main' ? 1 : 2;
      expect(cells['3:1']?.value).toBe(-301 * shift);
      expect(cells['6:4']?.value).toBe(-604 * shift);
      expect(merged.model.sheets[0].rowCount).toBe(ROWS);
      const written = await merged.write(files);
      const check = merged.selfCheck(await parseXlsx(written.buffer));
      expect(check.residue).toEqual([]);
    },
  );

  it('is no conflict when both put the same rows in their place', () => {
    const merged = xlsxEngine.merge(base, main, main, {});
    expect(merged.conflicts).toEqual([]);
    expect(merged.model.sheets[0].rowCount).toBe(ROWS);
  });
});

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const doc = (clause: string) =>
  buildZip(documentParts(p('1. Parties.') + p(clause) + p('3. Term: twelve months.')));

describe('both sides replace the same paragraph', async () => {
  const files = {
    base: doc('2. Rent: the Tenant pays 1,000 euros each month.'),
    main: doc('2. Payment: monthly instalments of EUR 1,100 are due on the first business day.'),
    branch: doc('2. Consideration: a yearly sum of 15,000 payable quarterly in advance.'),
  };
  const [base, main, branch] = await Promise.all([
    parseDocx(files.base),
    parseDocx(files.main),
    parseDocx(files.branch),
  ]);

  it('is one conflict, and the result has three paragraphs', () => {
    const merged = docxEngine.merge(base, main, branch, {});
    expect(merged.conflicts.map((conflict) => conflict.kind)).toEqual(['paragraph-replace']);
    expect(merged.model.blocks).toHaveLength(3);
  });

  it.each(['main', 'branch'])(
    'holds only %s’s clause when that is decided, and checks clean',
    async (choice) => {
      const first = docxEngine.merge(base, main, branch, {});
      const merged = docxEngine.merge(base, main, branch, decideAll(first.conflicts, choice));
      const written = await merged.write(files);
      const after = await parseDocx(written.buffer);
      expect(after.blocks.map((block) => block.text)).toEqual([
        '1. Parties.',
        (choice === 'main' ? main : branch).blocks[1].text,
        '3. Term: twelve months.',
      ]);
      expect(merged.selfCheck(after).residue).toEqual([]);
    },
  );

  it('is no conflict when both put the same paragraph in its place', () => {
    const merged = docxEngine.merge(base, main, main, {});
    expect(merged.conflicts).toEqual([]);
    expect(merged.model.blocks).toHaveLength(3);
  });
});

describe('a row replaced in the app on both sides', async () => {
  // as a person does it in the editor: delete the row, insert one, type into it
  const base = await makeXlsx({
    S: [
      ['a', 1],
      ['b', 2],
      ['c', 3],
    ],
  });
  const side = async (text: string) =>
    (
      await applyEditsDetailed(base, [
        { kind: 'deleteRow', sheet: 'S', row: 2 },
        { kind: 'insertRow', sheet: 'S', row: 2 },
        { kind: 'set', sheet: 'S', addr: 'A2', input: text },
      ])
    ).buffer;
  const files = { base, main: await side('Main wording'), branch: await side('Draft wording') };
  const models = await Promise.all([
    parseXlsx(files.base),
    parseXlsx(files.main),
    parseXlsx(files.branch),
  ]);

  it.each(['main', 'branch'])('checks clean when %s’s row is chosen', async (choice) => {
    const first = xlsxEngine.merge(...models, {});
    expect(first.conflicts.map((conflict) => conflict.kind)).toEqual(['row-replace']);
    const merged = xlsxEngine.merge(...models, decideAll(first.conflicts, choice));
    const written = await parseXlsx((await merged.write(files)).buffer);
    expect(written.sheets[0].cells['2:1']?.value).toBe(
      choice === 'main' ? 'Main wording' : 'Draft wording',
    );
    expect(merged.selfCheck(written).residue).toEqual([]);
  });
});
