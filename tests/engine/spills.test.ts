/**
 * Dynamic-array spills, and legacy array formulas, in files that arrive with
 * them (the tenth review, not reached). After an edit to what a spill reads,
 * each of its cells, and what reads them, holds the new value or is named as
 * possibly out of date; a typed value into any cell the array covers is
 * refused, as Excel refuses part of an array (before, it was written inside
 * the range and the array kept its old values unmarked); a row edit through
 * it is refused, one outside moves it whole; a merge where Main changed what
 * it reads keeps Main's values and checks clean.
 *
 * Generated: n inputs in A2:A(n+1), a spill in B (SORT, dynamic; or A*2,
 * entered as a legacy array), its total in C2 and a cell reading its second
 * value in D2.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { InvalidEditError } from '../../src/engine/common/errors';
import type { CellModel } from '../../src/engine/xlsx/types';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

interface Shape {
  inputs: number[];
  dynamic: boolean;
}

const shape: fc.Arbitrary<Shape> = fc.record({
  inputs: fc.array(fc.integer({ min: 1, max: 50 }), { minLength: 3, maxLength: 6 }),
  dynamic: fc.boolean(),
});

/** The spill's values for these inputs. */
const spilled = (s: Shape, inputs = s.inputs): number[] =>
  s.dynamic ? inputs.toSorted((a, b) => a - b) : inputs.map((v) => v * 2);

/** The workbook as Excel saved it for these inputs, a note in F1 when asked. */
function build(s: Shape, inputs = s.inputs, note = false): Buffer {
  const n = inputs.length;
  const values = spilled(s, inputs);
  const formula = s.dynamic ? `_xlfn._xlws.SORT(A2:A${n + 1})` : `A2:A${n + 1}*2`;
  const total = values.reduce((sum, v) => sum + v, 0);
  const anchor = s.dynamic ? `_xlfn.ANCHORARRAY(B2)` : `B2:B${n + 1}`;
  const rows = inputs.map((v, i) => {
    const r = i + 2;
    const b =
      i === 0
        ? `<c r="B2"${s.dynamic ? ' cm="1"' : ''}><f t="array" ref="B2:B${n + 1}">${formula}</f><v>${values[0]}</v></c>` +
          `<c r="C2"><f>SUM(${anchor})</f><v>${total}</v></c><c r="D2"><f>B3*10</f><v>${values[1] * 10}</v></c>`
        : `<c r="B${r}"><v>${values[i]}</v></c>`;
    return `<row r="${r}"><c r="A${r}"><v>${v}</v></c>${b}</row>`;
  });
  const first = note ? '<row r="1"><c r="F1" t="inlineStr"><is><t>checked</t></is></c></row>' : '';
  return buildZip(oneSheet(`<sheetData>${first}${rows.join('')}</sheetData>`));
}

/** Each spill cell and each reader holds the value for `inputs`, or is named. */
function check(
  s: Shape,
  inputs: number[],
  cells: Record<string, CellModel>,
  notices: string[],
  what: string,
) {
  const named = notices.join(' ');
  const values = spilled(s, inputs);
  const want = new Map<string, number>(values.map((v, i) => [`B${i + 2}`, v]));
  want.set(
    'C2',
    values.reduce((sum, v) => sum + v, 0),
  );
  want.set('D2', values[1] * 10);
  for (const [ref, value] of want) {
    const r = Number(ref.slice(1));
    const c = ref.charCodeAt(0) - 64;
    const cell = cells[`${r}:${c}`];
    expect(String(cell?.value), `${ref} ${what}`).not.toMatch(/^#/);
    if (!named.includes(`!${ref}`)) expect(cell?.value, `${ref} ${what}`).toBe(value);
  }
}

describe('spills and array formulas in files that arrive with them', () => {
  it('generated: an input edited, the spill and its readers right or named', async () => {
    await fc.assert(
      fc.asyncProperty(shape, fc.nat(), fc.integer({ min: 1, max: 99 }), async (s, k, value) => {
        const at = k % s.inputs.length;
        const out = await applyEditsDetailed(build(s), [
          { kind: 'set', sheet: 'S1', addr: `A${at + 2}`, input: String(value) },
        ]);
        const inputs = s.inputs.map((v, i) => (i === at ? value : v));
        const model = await xlsxEngine.parse(out.buffer);
        check(s, inputs, model.sheets[0].cells, out.notices, JSON.stringify({ s, at, value }));
        expect(model.sheets[0].cells['2:2']?.spill).toBe(`B2:B${s.inputs.length + 1}`);
      }),
      { numRuns: 40 },
    );
  });

  it('generated: a value typed into any cell the array covers is refused, and nothing written', async () => {
    await fc.assert(
      fc.asyncProperty(shape, fc.nat(), async (s, k) => {
        const file = build(s);
        const copy = Buffer.from(file);
        const at = (k % s.inputs.length) + 2;
        const edits: CellEdit[] = [
          { kind: 'set', sheet: 'S1', addr: 'F9', input: '1' },
          { kind: 'set', sheet: 'S1', addr: `B${at}`, input: '7' },
        ];
        await expect(applyEditsDetailed(file, edits)).rejects.toThrow(InvalidEditError);
        await expect(applyEditsDetailed(file, edits)).rejects.toThrow(
          /part of the array formula at B2:B/,
        );
        expect(file.equals(copy)).toBe(true);
      }),
      { numRuns: 25 },
    );
  });

  it('generated: a row edit through the array is refused; one below it leaves it whole', async () => {
    await fc.assert(
      fc.asyncProperty(shape, fc.nat(), fc.boolean(), async (s, k, insert) => {
        const n = s.inputs.length;
        const inside = insert ? 3 + (k % (n - 1)) : 2 + (k % n);
        const kind = insert ? 'insertRow' : 'deleteRow';
        await expect(
          applyEditsDetailed(build(s), [{ kind, sheet: 'S1', row: inside }]),
        ).rejects.toThrow(/part of the array formula at B2:B/);
        const out = await applyEditsDetailed(build(s), [{ kind, sheet: 'S1', row: n + 3 }]);
        const cells = (await xlsxEngine.parse(out.buffer)).sheets[0].cells;
        expect(cells['2:2']?.spill).toBe(`B2:B${n + 1}`);
        check(s, s.inputs, cells, out.notices, JSON.stringify({ s, kind }));
      }),
      { numRuns: 25 },
    );
  });

  it('generated: Main edits an input, the draft types a note: Main’s values, a clean check', async () => {
    await fc.assert(
      fc.asyncProperty(shape, fc.nat(), fc.integer({ min: 1, max: 99 }), async (s, k, value) => {
        const at = k % s.inputs.length;
        const inputs = s.inputs.map((v, i) => (i === at ? value : v));
        const files = [build(s), build(s, inputs), build(s, s.inputs, true)];
        const [base, main, draft] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
        const result = xlsxEngine.merge(base, main, draft, {});
        expect(result.conflicts).toEqual([]);
        const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
        const again = await xlsxEngine.parse(written.buffer);
        const what = JSON.stringify({ s, at, value });
        check(s, inputs, again.sheets[0].cells, result.notices ?? [], what);
        expect(again.sheets[0].cells['1:6']?.value, what).toBe('checked');
        expect(result.selfCheck(again).ok, what).toBe(true);
      }),
      { numRuns: 25 },
    );
  });
});
