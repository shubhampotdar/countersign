/**
 * Calibration against Excel's stored values (recalc.ts, `calibrate`). Before
 * a change is recalculated, the unchanged version (the file before an edit,
 * Main in a merge) is computed in full, and each formula the change feeds
 * is held to the value Excel stored for it. One the engine reproduces is
 * recalculated; one it does not keeps Excel's value, marked not recalculated,
 * and so does everything it feeds. A formula a volatile function feeds, or
 * with no stored value, gets no verdict and today's rules.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

/**
 * One row: A1 an input; B1 `b` with Excel's stored value `stored`; C1 B1+1
 * (what B1 feeds), stored from it; D1 A1*3, stored right; E1 a cell no
 * formula reads, for a merge's other side.
 */
function row(a: number, b: string, stored: string, e = 0): Buffer {
  const typed = /^(TRUE|FALSE)$/.test(stored)
    ? ` t="b"><f>${b}</f><v>${stored === 'TRUE' ? 1 : 0}</v>`
    : `><f>${b}</f><v>${stored}</v>`;
  const c = /^(TRUE|FALSE)$/.test(stored) ? 'N(B1)+1' : 'B1+1';
  const cValue = /^(TRUE|FALSE)$/.test(stored) ? Number(stored === 'TRUE') + 1 : Number(stored) + 1;
  return buildZip(
    oneSheet(
      `<sheetData><row r="1"><c r="A1"><v>${a}</v></c><c r="B1"${typed}</c>` +
        `<c r="C1"><f>${c}</f><v>${cValue}</v></c><c r="D1"><f>A1*3</f><v>${a * 3}</v></c>` +
        `<c r="E1"><v>${e}</v></c></row></sheetData>`,
    ),
  );
}

const valuesOf = async (file: Buffer) => {
  const cells = (await parseXlsx(file)).sheets[0].cells;
  return { B1: cells['1:2']?.value, C1: cells['1:3']?.value, D1: cells['1:4']?.value };
};

describe('calibration in an edit', () => {
  it('a formula whose stored value the engine does not reproduce keeps it, marked, with what it feeds', async () => {
    // Excel stored 999 for A1*2 with A1 = 5: whatever Excel computes there, the engine does not
    const out = await applyEditsDetailed(row(5, 'A1*2', '999'), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '6' },
    ]);
    expect(await valuesOf(out.buffer)).toEqual({ B1: 999, C1: 1000, D1: 18 });
    expect(out.notRecalculated).toEqual(["'S1'!B1", "'S1'!C1"]);
  });

  it('a formula whose stored value it reproduces is recalculated', async () => {
    const out = await applyEditsDetailed(row(5, 'A1*2', '10'), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '6' },
    ]);
    expect(await valuesOf(out.buffer)).toEqual({ B1: 12, C1: 13, D1: 18 });
    expect(out.notRecalculated ?? []).toEqual([]);
  });

  it('a function the engine computes otherwise on any input (ISREF) is seen by calibration', async () => {
    const out = await applyEditsDetailed(row(5, 'ISREF(A1)', 'TRUE'), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '6' },
    ]);
    expect((await valuesOf(out.buffer)).B1).toBe(true);
    expect(out.notRecalculated).toEqual(["'S1'!B1", "'S1'!C1"]);
  });
});

describe('calibration in a merge, against Main', () => {
  it('the draft changes an input of a formula Main’s file holds a value for that the engine does not reproduce', async () => {
    const base = row(5, 'A1*2', '999');
    const main = row(5, 'A1*2', '999', 1);
    const draft = row(6, 'A1*2', '999');
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base, main, branch: draft });
    expect(await valuesOf(written.buffer)).toEqual({ B1: 999, C1: 1000, D1: 18 });
    expect(written.notRecalculated).toEqual(["'S1'!B1", "'S1'!C1"]);
  });

  it('and one it reproduces is recalculated', async () => {
    // the draft's file holds what Excel stores for A1*2 with A1 = 6: every input file is calibrated
    // against (nested-subtotals.test.ts), so a draft storing 10 there would keep Main's, marked
    const base = row(5, 'A1*2', '10');
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(row(5, 'A1*2', '10', 1)),
      await parseXlsx(row(6, 'A1*2', '12')),
      {},
    );
    const written = await result.write({
      base,
      main: row(5, 'A1*2', '10', 1),
      branch: row(6, 'A1*2', '12'),
    });
    expect(await valuesOf(written.buffer)).toEqual({ B1: 12, C1: 13, D1: 18 });
    expect(written.notRecalculated ?? []).toEqual([]);
  });
});
