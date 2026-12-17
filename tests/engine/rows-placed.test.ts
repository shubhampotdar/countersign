/**
 * Rows a side put in or took out, placed where they are (the real-file run,
 * report 2, item 11). Three workbooks merged edits that do not touch, yet
 * the merge asked conflicts or the self-check reported rows gone:
 *
 * - Enron test_model_from_Erin: a block of formulas reading rows above it
 *   changed every relative signature when a row was put in above, and one
 *   coincidental exact pair (=A111 at one row reads as =A95 at another) or an
 *   empty row anchored the block, which read as deleted and put back.
 * - A local-transport tool: below a deleted row, a column of one formula
 *   shape could not tell where the row went; the formula's text can.
 * - An inventory workbook: rows of one formula filled down, every row changed
 *   (a range down the sheet ends a row sooner), and a row deleted read as the
 *   last row deleted; what each row reads on another sheet places it.
 */
import { describe, expect, it } from 'vitest';
import { alignSequences, type AlignPair } from '../../src/engine/common/align';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { CellEdit } from '../../src/engine/xlsx/edits';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';

const text = (pairs: AlignPair[]): string =>
  pairs
    .map((p) => (p.a === null ? `+${p.b}` : p.b === null ? `-${p.a}` : `${p.a}=${p.b}`))
    .join(' ');

/** What each line reads elsewhere, alike: old line i reads i, new line j reads j, and from 3 on j + 1. */
const readsAlike = (i: number, j: number) => i === (j >= 3 ? j + 1 : j);

describe('the sequence alignment', () => {
  it('never anchors on an empty line', () => {
    // old: x0..x3 then an empty line; new: an empty line, then x0'..x3' (each changed)
    const a = ['x0', 'x1', 'x2', 'x3', ''];
    const b = ['', 'y0', 'y1', 'y2', 'y3'];
    const similarity = (i: number, j: number) => (a[i] && b[j] && a[i][1] === b[j][1] ? 0.9 : 0);
    const pairs = alignSequences(a, b, { similarity, blank: '' });
    // the empty lines stay apart; each x pairs with its y
    expect(text(pairs)).toContain('0=1');
    expect(text(pairs)).toContain('3=4');
  });

  it('drops a displaced anchor and pairs the lines around it by similarity', () => {
    // 'k' happens to match across, 8 lines away; the rest are alike in order, and 'k' is wholly
    // like the lines its neighbours' pairing gives it (as =A111 is to the row below a deletion)
    const a = ['s', 'a1', 'a2', 'a3', 'a4', 'a5', 'a6', 'a7', 'a8', 'k', 'e'];
    const b = ['s', 'k', 'b1', 'b2', 'b3', 'b4', 'b5', 'b6', 'b7', 'b8', 'e'];
    // 'k' is wholly like the line beside it on the other side's diagonal (b8 after it, a1 before)
    const similarity = (i: number, j: number) =>
      (a[i] === 'k' && j === i) || (b[j] === 'k' && i === j) ? 1 : a[i][1] === b[j][1] ? 0.9 : 0;
    const before = text(alignSequences(a, b, { similarity }));
    expect(before).toContain('9=1');
    const after = alignSequences(a, b, { similarity, uncross: true });
    expect(text(after)).not.toContain('9=1');
    // the lines around it pair again: before, 9 deleted and 8 put in around the one anchor
    expect(after.filter((p) => p.a !== null && p.b !== null).length).toBeGreaterThanOrEqual(9);
  });

  it('slides a deleted line among equal ones to where the lines around it are alike', () => {
    const a = ['h', 'r', 'r', 'r', 'r', 'r', 'r', 't'];
    const b = ['h', 'r', 'r', 'r', 'r', 'r', 't'];
    const pairs = alignSequences(a, b, { similarity: () => 0, alike: readsAlike });
    expect(text(pairs)).toContain('-3');
  });
});

const run = async (base: Buffer, edits: CellEdit[]) =>
  (await applyEditsDetailed(base, edits)).buffer;

async function merged(base: Buffer, mainEdits: CellEdit[], draftEdits: CellEdit[]) {
  const [main, draft] = await Promise.all([run(base, mainEdits), run(base, draftEdits)]);
  const [b, m, d] = await Promise.all([base, main, draft].map((f) => xlsxEngine.parse(f)));
  const result = xlsxEngine.merge(b, m, d, {});
  const written = await result.write({ base, main, branch: draft });
  const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
  return { result, check, mainDiff: xlsxEngine.diff(b, m), draftDiff: xlsxEngine.diff(b, d) };
}

describe('merges of rows put in and taken out apart', () => {
  it('a column of one formula, a row deleted below rows put in: no conflict, nothing gone', async () => {
    // Data: 12 numbers; Calc: a title, then rows reading the numbers, each one row on
    const rows: (string | number | null)[][] = [['Title', null]];
    for (let r = 1; r <= 12; r++) rows.push([`n${r}`, r * 10]);
    rows.push([null, null]);
    for (let r = 2; r <= 13; r++) rows.push([null, `=IF(B${r}="","",B${r}*2+MAX(B$2:B$13))`]);
    const base = await makeXlsx({ Calc: rows });
    const { result, check, draftDiff } = await merged(
      base,
      [{ kind: 'insertRow', sheet: 'Calc', row: 5 }],
      [{ kind: 'deleteRow', sheet: 'Calc', row: 20 }],
    );
    expect(draftDiff.summary).toMatch(/^1 row deleted/);
    expect(result.conflicts).toEqual([]);
    expect(check.residue).toEqual([]);
  });

  it('rows of one formula filled down, read from another sheet: a row deleted is that row', async () => {
    // Record: 40 entries; Code: each row reads its entry and counts down the whole block
    const record: (string | number | null)[][] = [['Name']];
    for (let r = 2; r <= 41; r++) record.push([`item ${r}`]);
    const code: (string | number | null)[][] = [['Key', 'Count']];
    for (let r = 2; r <= 41; r++)
      code.push([`=IF(Record!A${r}="","",Record!A${r})`, `=COUNTIF($A$2:$A$41,A${r})`]);
    const base = await makeXlsx({ Record: record, Code: code });
    const { result, check, draftDiff, mainDiff } = await merged(
      base,
      [{ kind: 'insertRow', sheet: 'Code', row: 10 }],
      [{ kind: 'deleteRow', sheet: 'Code', row: 25 }],
    );
    const draftCode = draftDiff.sheets.find((s) => s.oldName === 'Code');
    expect(draftCode?.rows.filter((e) => e.new === null).map((e) => e.old)).toEqual([25]);
    const mainCode = mainDiff.sheets.find((s) => s.oldName === 'Code');
    expect(mainCode?.rows.filter((e) => e.old === null).map((e) => e.new)).toEqual([10]);
    expect(result.conflicts).toEqual([]);
    expect(check.residue).toEqual([]);
  });
});
