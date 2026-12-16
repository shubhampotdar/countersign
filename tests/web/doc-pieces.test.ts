/**
 * A changed paragraph's word changes, cut where its formatting changes and, in a table, where its
 * cells meet. The engine diffs a table as one text, its rows on lines and its cells between " | ";
 * cut by the cells' own lengths (never by looking for a bar, which a cell may hold itself), each
 * word change lands in its cell and a table can be drawn as rows and cells.
 */
import { describe, expect, it } from 'vitest';
import type { Segment } from '../../src/engine/browser';
import {
  piecesOf,
  sameShape,
  tableCells,
  withRuns,
  type Piece,
} from '../../src/web/components/doc-diff/pieces';

const seg = (op: Segment['op'], text: string): Segment => ({ op, text });
const said = (cell: Piece[]): string => cell.map((p) => `${p.op}:${p.text}`).join(' ');

describe('a table’s word changes, by cell', () => {
  const before = [
    ['Item', 'Rent'],
    ['Office', '100'],
  ];
  const after = [
    ['Item', 'Rent'],
    ['Office', '120'],
  ];
  // as the engine diffs "Item | Rent\nOffice | 100" against "… 120"
  const segments = [seg('eq', 'Item | Rent\nOffice | '), seg('del', '100'), seg('ins', '120')];

  it('each change lands in its own cell, on each side, with the cells’ bars and lines gone', () => {
    const pieces = piecesOf(segments);
    const was = tableCells(pieces, before, after, 'before');
    const now = tableCells(pieces, before, after, 'after');
    expect(was.map((row) => row.map(said))).toEqual([
      ['eq:Item', 'eq:Rent'],
      ['eq:Office', 'del:100'],
    ]);
    expect(now.map((row) => row.map(said))).toEqual([
      ['eq:Item', 'eq:Rent'],
      ['eq:Office', 'ins:120'],
    ]);
  });

  it('read as a redline, a cell holds what was deleted and what was put in, in order', () => {
    const both = tableCells(piecesOf(segments), before, after, 'both');
    expect(said(both[1][1])).toBe('del:100 ins:120');
    expect(sameShape(before, after)).toBe(true);
  });

  it('a cell holding " | " itself stays one cell: cut by the cells’ lengths', () => {
    const rows = [['a | b', 'c']];
    const cells = tableCells(piecesOf([seg('eq', 'a | b | c')]), rows, rows, 'after');
    expect(cells[0].map(said)).toEqual(['eq:a | b', 'eq:c']);
  });

  it('a row put in: the new shape is said, and the new row is all insertion', () => {
    const grown = [...after, ['Store', '30']];
    const pieces = piecesOf([...segments, seg('ins', '\nStore | 30')]);
    expect(sameShape(before, grown)).toBe(false);
    const now = tableCells(pieces, before, grown, 'after');
    expect(now[2].map(said)).toEqual(['ins:Store', 'ins:30']);
  });

  it('an empty cell is an empty list, not a missing one', () => {
    const rows = [['', 'x']];
    const cells = tableCells(piecesOf([seg('eq', ' | x')]), rows, rows, 'after');
    expect(cells[0].map(said)).toEqual(['', 'eq:x']);
  });
});

describe('a changed paragraph keeps its bold, italic and underline', () => {
  it('each word change takes the formatting of the words it is cut from, on its own side', () => {
    const segments = [
      seg('eq', 'The rent is '),
      seg('del', '100'),
      seg('ins', '120'),
      seg('eq', '.'),
    ];
    const beforeRuns = [{ text: 'The rent is ' }, { text: '100', b: true }, { text: '.' }];
    const afterRuns = [{ text: 'The rent is ' }, { text: '120.', i: true }];
    const styled = withRuns(piecesOf(segments), beforeRuns, afterRuns, 'both');
    expect(styled.map((p) => [p.op, p.text, p.b ?? false, p.i ?? false])).toEqual([
      ['eq', 'The rent is ', false, false],
      ['del', '100', true, false],
      ['ins', '120', false, true],
      ['eq', '.', false, true],
    ]);
  });

  it('one side read alone takes that side’s formatting for unchanged words', () => {
    const segments = [seg('eq', 'Pay now')];
    const styled = withRuns(
      piecesOf(segments),
      [{ text: 'Pay now', u: true }],
      [{ text: 'Pay now' }],
      'before',
    );
    expect(styled[0].u).toBe(true);
  });

  it('runs that do not add up to the words are not trusted: plain words', () => {
    const styled = withRuns(
      piecesOf([seg('eq', 'Pay now')]),
      [{ text: 'Pay', b: true }],
      [{ text: 'Pay', b: true }],
      'both',
    );
    expect(styled).toEqual([{ op: 'eq', text: 'Pay now', at: { before: 0, after: 0 } }]);
  });
});
