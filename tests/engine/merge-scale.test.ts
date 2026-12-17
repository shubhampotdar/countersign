/**
 * The work of a workbook merge grows with the cells and the lines, never
 * with the positions of a line (16,384 in a row reaching XFD, 1,048,576 in a
 * column reaching the last row) and never with the pairs of lines inserted
 * into one gap. Each test here would take hours if it did.
 */
import { describe, expect, it } from 'vitest';
import type { AlignPair } from '../../src/engine/common/align';
import { ConflictLog } from '../../src/engine/common/conflicts';
import { MAX_COL, MAX_ROW } from '../../src/engine/xlsx/a1';
import { lineSummary } from '../../src/engine/xlsx/conflicts';
import { mergeAxis } from '../../src/engine/xlsx/merge-axis';
import { cellKey, type CellModel, type SheetModel } from '../../src/engine/xlsx/types';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/** Fast enough to mean "does not walk the positions or the pairs". */
const QUICKLY_MS = 5000;

function sheet(cells: Array<[number, number, string]>): SheetModel {
  const out: SheetModel = { name: 'S', rowCount: 0, colCount: 0, cells: {} };
  for (const [r, c, value] of cells) {
    const cell: CellModel = { r, c, value };
    out.cells[cellKey(r, c)] = cell;
    out.rowCount = Math.max(out.rowCount, r);
    out.colCount = Math.max(out.colCount, c);
  }
  return out;
}

function timed<T>(run: () => T): { value: T; ms: number } {
  const started = cpuStart();
  const value = run();
  return { value, ms: cpuMsSince(started) };
}

/** Every second inserted line holds the same content on both sides. */
const content = (side: string, i: number): string => (i % 2 ? `${side} ${i}` : `both ${i}`);

describe('the lines of a merge', () => {
  it('pairs the lines both sides inserted into one gap without comparing every pair', () => {
    const inserted = 20_000;
    // a heading row reaching column XFD, then each side's inserted rows; every
    // second row holds the same content on both sides, and is inserted once
    const side = (name: string): SheetModel =>
      sheet([
        [1, 1, 'Heading'],
        [1, MAX_COL, 'edge'],
        ...Array.from({ length: inserted }, (_, i): [number, number, string] => [
          i + 2,
          MAX_COL,
          content(name, i),
        ]),
      ]);
    const pairs: AlignPair[] = [
      { a: 0, b: 0, kind: 'exact' },
      ...Array.from({ length: inserted }, (_, i): AlignPair => ({
        a: null,
        b: i + 1,
        kind: 'inserted',
      })),
    ];
    const { value: result, ms } = timed(() =>
      mergeAxis(
        {
          axis: 'row',
          sheetName: 'S',
          base: sheet([
            [1, 1, 'Heading'],
            [1, MAX_COL, 'edge'],
          ]),
          main: side('main'),
          branch: side('draft'),
          mainPairs: pairs,
          branchPairs: pairs,
          editedByMain: new Set(),
          editedByBranch: new Set(),
        },
        new ConflictLog({}),
      ),
    );
    expect(ms).toBeLessThan(QUICKLY_MS);
    // the heading, each side's own rows, and the shared rows once
    expect(result.origins).toHaveLength(1 + inserted * 1.5);
    expect(result.inserted).toBe(inserted * 1.5);
    // Main's rows first, a shared one paired with the draft's twin, in the draft's order
    expect(result.origins.slice(0, 3)).toEqual([
      { base: 1, main: 1, branch: 1 },
      { main: 2, branch: 2, appended: true },
      { main: 3, appended: true },
    ]);
    // rows past the end of the data, holding something: a run added at the end (merge-axis.ts)
    expect(result.origins.at(-1)).toEqual({ branch: inserted + 1, appended: true });
  });

  it('summarises a column of a sheet reaching the last row from its cells', () => {
    const tall = sheet([
      ...Array.from({ length: MAX_COL }, (_, i): [number, number, string] => [
        1,
        i + 1,
        `top ${i}`,
      ]),
      [MAX_ROW, 1, 'bottom'],
    ]);
    const { value: summaries, ms } = timed(() =>
      Array.from({ length: MAX_COL }, (_, i) => lineSummary(tall, 'col', i + 1)),
    );
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(summaries[0]).toBe('top 0 · bottom');
    expect(summaries[MAX_COL - 1]).toBe(`top ${MAX_COL - 1}`);
    expect(lineSummary(tall, 'row', 2)).toBe('(empty)');
  });
});
