/**
 * Two different sheets that would take one name (the sixteenth review,
 * should 3 and minor 3). Sheet names do not depend on case. Main renaming T
 * to "q2" while the draft renamed S to "Q2" gave no question, and a file that
 * could not be read back; Main renaming T to "Q2" while the draft added a new
 * "Q2" was called "both added", and its draft option dropped T's data. Now
 * each is one question: one sheet keeps the name, the other its own name (or
 * "Q2 (2)" for an added sheet), and no sheet's content is lost.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { itemParts } from './builders/items';
import { buildZip } from './builders/zip';

type Rows = Array<Array<string | number>>;
const book = (sheets: Array<[string, Rows]>) =>
  buildZip(itemParts({ sheets: sheets.map(([name, rows]) => ({ name, rows })) }));
const S: Rows = [
  ['Name', 'Amount'],
  ['A', 1],
  ['B', 2],
];
const T: Rows = [
  ['Name', 'Amount'],
  ['X', 7],
  ['Y', 8],
];
const NEW: Rows = [['New'], ['Z']];
const BASE = book([
  ['S', S],
  ['T', T],
]);

/** Each sheet of the merged file as its name and the first value of its second row. */
async function merged(main: Buffer, draft: Buffer, choice?: 'main' | 'branch') {
  const [b, m, d] = await Promise.all([BASE, main, draft].map((file) => xlsxEngine.parse(file)));
  const asked = xlsxEngine.merge(b, m, d, {});
  const result = choice
    ? xlsxEngine.merge(b, m, d, Object.fromEntries(asked.conflicts.map((c) => [c.id, choice])))
    : asked;
  const written = await result.write({ base: BASE, main, branch: draft });
  const back = await xlsxEngine.parse(written.buffer);
  return {
    conflicts: asked.conflicts,
    sheets: back.sheets.map((sheet) => `${sheet.name}:${String(sheet.cells['2:1']?.value)}`),
    check: result.selfCheck(back),
  };
}

describe('two sheets, one name (the sixteenth review, should 3 and minor 3)', () => {
  it('Main renames T to "q2", the draft S to "Q2": asked; each option keeps both sheets', async () => {
    const main = book([
      ['S', S],
      ['q2', T],
    ]);
    const draft = book([
      ['Q2', S],
      ['T', T],
    ]);
    const out = await merged(main, draft);
    expect(out.conflicts.map((c) => [c.id, c.kind])).toEqual([['nameclash|q2', 'sheet-rename']]);
    const mains = await merged(main, draft, 'main');
    expect(mains.sheets).toEqual(['S:A', 'q2:X']);
    expect(mains.check.ok).toBe(true);
    const drafts = await merged(main, draft, 'branch');
    expect(drafts.sheets).toEqual(['Q2:A', 'T:X']);
    expect(drafts.check.ok).toBe(true);
  });

  it('minor 3: Main renames T to "Q2", the draft adds a "Q2": asked as a name, not as both added; T’s data stays', async () => {
    const main = book([
      ['S', S],
      ['Q2', T],
    ]);
    const draft = book([
      ['S', S],
      ['T', T],
      ['Q2', NEW],
    ]);
    const out = await merged(main, draft);
    expect(out.conflicts.map((c) => c.kind)).toEqual(['sheet-rename']);
    const mains = await merged(main, draft, 'main');
    expect(mains.sheets).toEqual(['S:A', 'Q2:X', 'Q2 (2):Z']);
    expect(mains.check.ok).toBe(true);
    const drafts = await merged(main, draft, 'branch');
    expect(drafts.sheets).toEqual(['S:A', 'T:X', 'Q2:Z']);
    expect(drafts.check.ok).toBe(true);
  });

  it('Main adds a "Q2", the draft renames S to "Q2": asked; each option keeps both sheets', async () => {
    const main = book([
      ['S', S],
      ['T', T],
      ['Q2', NEW],
    ]);
    const draft = book([
      ['Q2', S],
      ['T', T],
    ]);
    const out = await merged(main, draft);
    expect(out.conflicts.map((c) => c.kind)).toEqual(['sheet-rename']);
    expect((await merged(main, draft, 'main')).sheets).toEqual(['S:A', 'T:X', 'Q2:Z']);
    const drafts = await merged(main, draft, 'branch');
    expect(drafts.sheets).toEqual(['Q2:A', 'T:X', 'Q2 (2):Z']);
    expect(drafts.check.ok).toBe(true);
  });
});
