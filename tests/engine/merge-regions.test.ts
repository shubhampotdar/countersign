/**
 * The C6 merge property, brought forward (third review, item 9): when both
 * sides replace overlapping rows or paragraphs, the merge is a conflict, and
 * whichever side is chosen the result holds exactly that side's new content,
 * never both. Replacements that do not overlap both arrive.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import type { MergeConflict } from '../../src/engine/types';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { CellModel, WorkbookModel } from '../../src/engine/xlsx/types';
import { makeXlsx } from '../helpers';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';
import { newProblems } from './builders/valid';

const COLS = 3;

/** One side's replacement: `count` lines from `at` (0-based) give way to `added` new ones. */
interface Replace {
  at: number;
  count: number;
  added: number;
}

const replacement = (lines: number): fc.Arbitrary<Replace> =>
  fc.integer({ min: 0, max: lines - 1 }).chain((at) =>
    fc.record({
      at: fc.constant(at),
      count: fc.integer({ min: 1, max: Math.min(3, lines - at) }),
      added: fc.integer({ min: 1, max: 3 }),
    }),
  );

const CASE = fc
  .integer({ min: 4, max: 9 })
  .chain((lines) =>
    fc.record({ lines: fc.constant(lines), main: replacement(lines), branch: replacement(lines) }),
  );

const overlap = (a: Replace, b: Replace): boolean => a.at < b.at + b.count && b.at < a.at + a.count;

/** The lines of a side: the base's with its replacement made; new lines tagged by side. */
function sideLines(lines: number, edit: Replace, tag: number): number[] {
  const base = Array.from({ length: lines }, (_, i) => i + 1);
  const added = Array.from({ length: edit.added }, (_, j) => tag + j);
  return [...base.slice(0, edit.at), ...added, ...base.slice(edit.at + edit.count)];
}

const MAIN = 1000;
const BRANCH = 2000;
const sideOf = (n: number): 'main' | 'branch' | 'base' =>
  n >= BRANCH ? 'branch' : n >= MAIN ? 'main' : 'base';

/** What a merge of either engine gives this test. */
interface MergedForTest {
  conflicts: MergeConflict[];
  write: (files: {
    base: Buffer;
    main: Buffer;
    branch: Buffer;
  }) => Promise<{ buffer: Buffer; notices?: string[] }>;
  selfCheck: (written: never) => { residue: string[] };
}

const decideAll = (conflicts: MergeConflict[], choice: string): Record<string, string> =>
  Object.fromEntries(conflicts.map((conflict) => [conflict.id, choice]));

/** What the merged lines hold of each side's new lines. */
function newLines(merged: number[]): Record<'main' | 'branch', number[]> {
  return {
    main: merged.filter((n) => sideOf(n) === 'main'),
    branch: merged.filter((n) => sideOf(n) === 'branch'),
  };
}

/** The properties every merge of two replacements has, given how it reads its lines. */
function expectRegionRule(
  { main, branch }: { main: Replace; branch: Replace },
  merge: (decisions: Record<string, string>) => { conflicts: MergeConflict[]; lines: number[] },
): void {
  const all = (edit: Replace, tag: number) => Array.from({ length: edit.added }, (_, j) => tag + j);
  const first = merge({});
  if (!overlap(main, branch)) {
    expect(first.conflicts).toEqual([]);
    expect(newLines(first.lines)).toEqual({ main: all(main, MAIN), branch: all(branch, BRANCH) });
    return;
  }
  expect(first.conflicts.length).toBeGreaterThan(0);
  const undecided = newLines(first.lines);
  expect(undecided.main.length && undecided.branch.length).toBe(0);
  for (const choice of ['main', 'branch'] as const) {
    const decided = newLines(merge(decideAll(first.conflicts, choice)).lines);
    expect(decided).toEqual(
      choice === 'main'
        ? { main: all(main, MAIN), branch: [] }
        : { main: [], branch: all(branch, BRANCH) },
    );
  }
}

/** A workbook whose sheet "S" has one row per line, each cell naming its line. */
function book(lines: number[]): WorkbookModel {
  const cells: Record<string, CellModel> = {};
  lines.forEach((line, i) => {
    for (let c = 1; c <= COLS; c++) cells[`${i + 1}:${c}`] = { r: i + 1, c, value: line * 10 + c };
  });
  return { sheets: [{ name: 'S', rowCount: lines.length, colCount: COLS, cells }] };
}

/** The lines a merged sheet holds, read back from its first column. */
function rowLines(model: WorkbookModel): number[] {
  const sheet = model.sheets[0];
  return Array.from({ length: sheet.rowCount }, (_, i) => sheet.cells[`${i + 1}:1`]?.value)
    .filter((value): value is number => typeof value === 'number')
    .map((value) => Math.floor(value / 10));
}

const WORDS = ['amber', 'birch', 'cobalt', 'dune', 'ember', 'fjord', 'garnet', 'harbor', 'iris'];
/** A paragraph's text, sharing no word with any other line's. */
const lineText = (line: number): string =>
  `${line} ${WORDS[line % WORDS.length]}${line} ${WORDS[(line * 7) % WORDS.length]}${line * 3}`;

const docxFile = (lines: number[]): Buffer =>
  buildZip(
    documentParts(
      lines.map((line) => `<w:p><w:r><w:t>${lineText(line)}</w:t></w:r></w:p>`).join(''),
    ),
  );
const docx = (lines: number[]) => parseDocx(docxFile(lines));

const xlsxFile = (lines: number[]): Promise<Buffer> =>
  makeXlsx({
    S: lines.map((line) => Array.from({ length: COLS }, (_, j) => line * 10 + j + 1)),
  });

/** The three versions' lines of a case. */
const versions = (test: { lines: number; main: Replace; branch: Replace }) => ({
  base: sideLines(test.lines, { at: 0, count: 0, added: 0 }, 0),
  main: sideLines(test.lines, test.main, MAIN),
  branch: sideLines(test.lines, test.branch, BRANCH),
});

describe('both sides replacing lines', () => {
  it('rows: overlapping replacements are a conflict, and a decision keeps one side', () => {
    fc.assert(
      fc.property(CASE, (test) => {
        const base = book(sideLines(test.lines, { at: 0, count: 0, added: 0 }, 0));
        const main = book(sideLines(test.lines, test.main, MAIN));
        const branch = book(sideLines(test.lines, test.branch, BRANCH));
        expectRegionRule(test, (decisions) => {
          const merged = xlsxEngine.merge(base, main, branch, decisions);
          return { conflicts: merged.conflicts, lines: rowLines(merged.model) };
        });
      }),
      { numRuns: 200 },
    );
  });

  it('paragraphs: overlapping replacements are a conflict, and a decision keeps one side', async () => {
    await fc.assert(
      fc.asyncProperty(CASE, async (test) => {
        const [base, main, branch] = await Promise.all([
          docx(sideLines(test.lines, { at: 0, count: 0, added: 0 }, 0)),
          docx(sideLines(test.lines, test.main, MAIN)),
          docx(sideLines(test.lines, test.branch, BRANCH)),
        ]);
        expectRegionRule(test, (decisions) => {
          const merged = docxEngine.merge(base, main, branch, decisions);
          const lines = merged.model.blocks.map((block) => Number(block.text.split(' ')[0]));
          return { conflicts: merged.conflicts, lines };
        });
      }),
      { numRuns: 120 },
    );
  }, 120_000);

  it('a decided replacement writes a file that reads back and checks clean, either way', async () => {
    const overlapping = CASE.filter((test) => overlap(test.main, test.branch));
    await fc.assert(
      fc.asyncProperty(overlapping, async (test) => {
        const lines = versions(test);
        const engines = [
          {
            engine: docxEngine,
            files: {
              base: docxFile(lines.base),
              main: docxFile(lines.main),
              branch: docxFile(lines.branch),
            },
            parse: parseDocx,
          },
          {
            engine: xlsxEngine,
            files: {
              base: await xlsxFile(lines.base),
              main: await xlsxFile(lines.main),
              branch: await xlsxFile(lines.branch),
            },
            parse: parseXlsx,
          },
        ] as const;
        for (const { engine, files, parse } of engines) {
          const models = await Promise.all([
            parse(files.base),
            parse(files.main),
            parse(files.branch),
          ]);
          const merge = (decisions: Record<string, string>) =>
            (engine.merge as (...args: unknown[]) => MergedForTest)(...models, decisions);
          const first = merge({});
          for (const choice of ['main', 'branch']) {
            const merged = merge(decideAll(first.conflicts, choice));
            const written = await merged.write(files);
            expect(
              newProblems(written.buffer, [files.base, files.main, files.branch], written.notices),
            ).toEqual([]);
            expect(merged.selfCheck((await parse(written.buffer)) as never).residue).toEqual([]);
          }
        }
      }),
      { numRuns: 25 },
    );
  }, 240_000);
});
