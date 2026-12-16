/**
 * Both sides make the same move, or the same sort, while a formula on
 * another sheet points into the moved rows: the merge writes the pointer at
 * the record, and the self-check passes (the seventeenth review, should 1:
 * the draft's moved copy was left out though the orders agreed, and the
 * check, mapping the draft's pointer through it, refused "expected =S1!B6,
 * merged file has =S1!B6").
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Rec = readonly [name: string, amount: number];

const text = (at: string, v: string) => `<c r="${at}" t="inlineStr"><is><t>${v}</t></is></c>`;

/** Records on S1; S2!B1 points at Carol's amount. */
function book(recs: readonly Rec[]): Buffer {
  const rows = [`<row r="1">${text('A1', 'Name')}${text('B1', 'Amount')}</row>`];
  recs.forEach(([name, amount], k) =>
    rows.push(
      `<row r="${k + 2}">${text(`A${k + 2}`, name)}<c r="B${k + 2}"><v>${amount}</v></c></row>`,
    ),
  );
  const at = recs.findIndex(([name]) => name === 'Carol') + 2;
  const pointer = `<sheetData><row r="1">${text('A1', 'Carol')}<c r="B1"><f>S1!B${at}</f><v>${recs[at - 2][1]}</v></c></row></sheetData>`;
  return buildZip(
    workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`), worksheet(pointer)]),
  );
}

const BASE: Rec[] = [
  ['Alice', 100],
  ['Bob', 200],
  ['Carol', 300],
  ['Dave', 400],
  ['Erin', 500],
];
const carolToEnd = (recs: readonly Rec[]): Rec[] => [
  ...recs.filter(([name]) => name !== 'Carol'),
  ...recs.filter(([name]) => name === 'Carol'),
];
const edited = (recs: readonly Rec[], who: string, amount: number): Rec[] =>
  recs.map((rec) => (rec[0] === who ? [who, amount] : rec));

describe('the same move on both sides, a formula pointing into it', () => {
  it.each([
    ['both move Carol to the end', carolToEnd(BASE), carolToEnd(BASE)],
    ['both sort descending', BASE.toReversed(), BASE.toReversed()],
    [
      'both move Carol to the end, Main edits Dave',
      edited(carolToEnd(BASE), 'Dave', 444),
      carolToEnd(BASE),
    ],
  ])('%s', async (_, main, draft) => {
    const files = [book(BASE), book(main), book(draft)];
    const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.unresolved).toEqual([]);
    const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
    const back = await xlsxEngine.parse(written.buffer);
    const [records, pointers] = back.sheets;
    const names = Object.values(records.cells)
      .filter((cell) => cell.c === 1 && cell.r > 1)
      .toSorted((x, y) => x.r - y.r)
      .map((cell) => cell.value);
    // every record once
    expect(names.toSorted()).toEqual(BASE.map(([name]) => name).toSorted());
    const carol = names.indexOf('Carol') + 2;
    expect(pointers.cells['1:2']?.formula?.replaceAll("'", '')).toBe(`S1!B${carol}`);
    expect(result.selfCheck(back).residue).toEqual([]);
  });
});

/** A footer pick =C4 below the records, read through a sort or a move. */
function footed(recs: readonly Rec[], pick = 'B4'): Buffer {
  const rows = [`<row r="1">${text('A1', 'Name')}${text('B1', 'Amount')}</row>`];
  recs.forEach(([name, amount], k) =>
    rows.push(
      `<row r="${k + 2}">${text(`A${k + 2}`, name)}<c r="B${k + 2}"><v>${amount}</v></c></row>`,
    ),
  );
  const r = recs.length + 3;
  rows.push(`<row r="${r}">${text(`A${r}`, 'Pick')}<c r="B${r}"><f>${pick}</f><v>0</v></c></row>`);
  return buildZip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`)]));
}

describe('a formula pointing at a record the other side sorted or moved (should 2)', () => {
  it.each([
    // the draft edits the pick; Main sorts, leaving it as typed (Excel moves no reference on a sort)
    [
      'Main sorts, the draft edits the pick',
      footed(BASE.toReversed()),
      footed(BASE, 'B4*2'),
      'B4*2',
    ],
    // Main edits the pick; the draft moves Carol to the end, leaving the pick as typed
    [
      'the draft moves Carol, Main edits the pick',
      footed(BASE, 'B4+1'),
      footed(carolToEnd(BASE)),
      'B6+1',
    ],
  ])('%s: no #REF!, no question, the edit on its record', async (_, main, draft, want) => {
    const base = footed(BASE);
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    const back = await xlsxEngine.parse(written.buffer);
    const sheet = back.sheets[0];
    const pick = Object.values(sheet.cells).find((cell) => cell.value === 'Pick');
    const formula = sheet.cells[`${pick?.r}:2`]?.formula ?? '';
    expect(formula).not.toContain('#REF!');
    // the edit applies to Carol, where the merged file has her
    const carol = Object.values(sheet.cells).find((cell) => cell.value === 'Carol')?.r;
    expect(formula).toBe(want.replace(/\d+/, String(carol)));
    expect(result.selfCheck(back).residue).toEqual([]);
    // and a notice says the formula followed the moved record
    expect(result.notices?.join(' ')).toContain(
      `A formula pointing at a record that was moved points at it where it went, with any edit to the formula: 'S1'!B${pick?.r} (=${formula}).`,
    );
  });
});
