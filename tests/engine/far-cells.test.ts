/**
 * A sheet that reaches its far corner (XFD1048576) holds 17 billion
 * positions, nearly all empty. The guard accepts it: Excel writes such files,
 * and reading one costs only its cells. Every operation after the read must
 * cost only the cells too, never the positions: a diff, a merge, each writer,
 * the self-check, the interactions and the checks.
 */
import { describe, expect, it } from 'vitest';
import { ConflictLog } from '../../src/engine/common/conflicts';
import { MAX_COL, MAX_ROW } from '../../src/engine/xlsx/a1';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { mergeCells } from '../../src/engine/xlsx/merge-cells';
import type { Origin, PlanSheet } from '../../src/engine/xlsx/plan';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { cellKey, type WorkbookModel } from '../../src/engine/xlsx/types';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/**
 * Fast enough to mean "does not walk the positions": walking them takes hours,
 * and each step here takes under 2 s on its own. The headroom is for a busy
 * machine (the whole suite in parallel took one to 5.7 s), not for slower code.
 */
const QUICKLY_MS = 60_000;

type Cells = Record<string, number | string>;

/** A one-sheet workbook (sheet "S1") holding `cells`, keyed by A1 references. */
function workbook(cells: Cells, styled: string[] = []): Buffer {
  const rows = new Map<number, string[]>();
  const add = (ref: string, xml: string): void => {
    const r = Number(/\d+$/.exec(ref)?.[0]);
    rows.set(r, [...(rows.get(r) ?? []), xml]);
  };
  for (const [ref, value] of Object.entries(cells))
    add(
      ref,
      typeof value === 'number'
        ? `<c r="${ref}"><v>${value}</v></c>`
        : `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`,
    );
  for (const ref of styled) add(ref, `<c r="${ref}" s="0"/>`);
  const ordered = [...rows.entries()].toSorted((x, y) => x[0] - y[0]);
  const sheetData = ordered.map(([r, xml]) => `<row r="${r}">${xml.join('')}</row>`).join('');
  return buildZip(oneSheet(`<sheetData>${sheetData}</sheetData>`));
}

async function timed<T>(run: () => T | Promise<T>): Promise<{ value: T; ms: number }> {
  const started = cpuStart();
  const value = await run();
  return { value, ms: cpuMsSince(started) };
}

const valueAt = (model: WorkbookModel, r: number, c: number): unknown =>
  model.sheets[0].cells[cellKey(r, c)]?.value;

const BASE: Cells = { A1: 'Label', B1: 1, B2: 2, XFD1048576: 'corner' };

interface Sides {
  base: Buffer;
  main: Buffer;
  branch: Buffer;
}

async function mergeAndWrite(sides: Sides) {
  const [base, main, branch] = await Promise.all([
    parseXlsx(sides.base),
    parseXlsx(sides.main),
    parseXlsx(sides.branch),
  ]);
  const merged = await timed(() => xlsxEngine.merge(base, main, branch, {}));
  const written = await timed(() => merged.value.write(sides));
  const reread = await parseXlsx(written.value.buffer);
  const checked = await timed(() => merged.value.selfCheck(reread));
  const interactions = await timed(() => merged.value.interactions?.() ?? []);
  return { merged, written, reread, checked, interactions };
}

/** Every position of a full sheet, in place on all three sides. */
const inPlace = (length: number): Origin[] =>
  Array.from({ length }, (_, i) => ({ base: i + 1, main: i + 1, branch: i + 1 }));

// each test runs up to four timed steps, so its own limit is above theirs together
describe('a sheet reaching its far corner', { timeout: 300_000 }, () => {
  it('has its cells merged in time proportional to its cells, in reading order', async () => {
    const [base, main, branch] = await Promise.all([
      parseXlsx(workbook(BASE)),
      parseXlsx(workbook({ ...BASE, B1: 10 })),
      parseXlsx(workbook({ ...BASE, B2: 20, A3: 'added' })),
    ]);
    const planSheet: PlanSheet = {
      name: 'S1',
      kind: 'three-way',
      baseName: 'S1',
      mainName: 'S1',
      branchName: 'S1',
      rows: inPlace(MAX_ROW),
      cols: inPlace(MAX_COL),
      styleFrom: {},
    };
    const counts = { fromMain: 0, fromBranch: 0, both: 0 };
    const changedBy = { main: [], branch: [] };
    const sources = { base, main, branch };
    const { value: sheets, ms } = await timed(() =>
      mergeCells([planSheet], sources, new ConflictLog({}), counts, changedBy),
    );
    expect(ms).toBeLessThan(QUICKLY_MS);
    const merged = { sheets };
    expect([valueAt(merged, 1, 2), valueAt(merged, 2, 2), valueAt(merged, 3, 1)]).toEqual([
      10,
      20,
      'added',
    ]);
    expect(valueAt(merged, MAX_ROW, MAX_COL)).toBe('corner');
    // B1 from Main; B2 and the new A3 from the draft
    expect(counts).toEqual({ fromMain: 1, fromBranch: 2, both: 0 });
    // a style source for each position a side holds a cell at (A1, B1, B2, A3, the corner), no other
    expect(Object.keys(planSheet.styleFrom)).toEqual([
      '1:1',
      '1:2',
      '2:2',
      '3:1',
      `${MAX_ROW}:${MAX_COL}`,
    ]);
  });

  it('is diffed in time proportional to its cells', async () => {
    const before = await parseXlsx(workbook(BASE));
    const after = await parseXlsx(workbook({ ...BASE, B2: 3 }));
    const { value: diff, ms } = await timed(() => diffWorkbooks(before, after));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.sheets[0].changes.map((change) => change.newAddr)).toEqual(['B2']);
    for (const check of xlsxEngine.checks) {
      const run = await timed(() => check.run({ kind: 'xlsx', base: before, head: after, diff }));
      expect(run.ms).toBeLessThan(QUICKLY_MS);
    }
  });

  it('merges a change from each side and patches Main in place', async () => {
    const outcome = await mergeAndWrite({
      base: workbook(BASE),
      main: workbook({ ...BASE, B1: 10 }),
      branch: workbook({ ...BASE, B2: 20 }),
    });
    expect(outcome.merged.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.written.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.checked.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.interactions.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.written.value.writer).toBe('patch');
    expect(outcome.checked.value.ok).toBe(true);
    expect(valueAt(outcome.reread, 1, 2)).toBe(10);
    expect(valueAt(outcome.reread, 2, 2)).toBe(20);
    expect(valueAt(outcome.reread, 1_048_576, 16_384)).toBe('corner');
  });

  it('merges a row the draft inserted, regenerating the rows of Main', async () => {
    // the draft inserts a row at 2, styled across three columns but holding one value
    const { XFD1048576: corner, ...top } = BASE;
    const branch = workbook({ A1: top.A1, B1: top.B1, A2: 'New', B3: top.B2, XFD1048576: corner }, [
      'C2',
      'D2',
    ]);
    const outcome = await mergeAndWrite({
      base: workbook(BASE),
      main: workbook({ ...BASE, B1: 10 }),
      branch,
    });
    expect(outcome.merged.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.written.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.written.value.writer).toBe('patch');
    expect(outcome.written.value.restructured).toEqual(['S1']);
    expect(outcome.checked.value.ok).toBe(true);
    expect(valueAt(outcome.reread, 2, 1)).toBe('New');
    expect(valueAt(outcome.reread, 3, 2)).toBe(2);
    expect(valueAt(outcome.reread, 1, 2)).toBe(10);
  });

  it('merges a column the draft inserted, patching the sheet', async () => {
    // the corner cell starts one column in, so the inserted column moves it to the corner
    const { XFD1048576: corner, ...top } = BASE;
    const base = { ...top, XFC1048576: corner };
    const outcome = await mergeAndWrite({
      base: workbook(base),
      main: workbook({ ...base, B1: 10 }),
      branch: workbook({ A1: 'Label', B1: 'New', C1: 1, C2: 2, XFD1048576: corner }),
    });
    expect(outcome.merged.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.written.ms).toBeLessThan(QUICKLY_MS);
    expect(outcome.written.value.writer).toBe('patch');
    expect(outcome.checked.value.ok).toBe(true);
    expect(valueAt(outcome.reread, 1, 3)).toBe(10);
    expect(valueAt(outcome.reread, 1, 2)).toBe('New');
  });
});
