/**
 * Cube and web functions (the tenth review, not reached): CUBEVALUE and its
 * kin read a data connection, WEBSERVICE a web address; the engine can do
 * neither, so after an edit or a merge each keeps the value Excel saved and
 * is named as possibly out of date, never recalculated to an error. A formula
 * that reads one is computed from Excel's value or named; a plain formula of
 * the inputs alone is computed as Excel would.
 *
 * Generated: three inputs, a row of these functions (some reading an input),
 * a row of formulas reading them and the inputs, and an edit to one input
 * (as an edit, and as Main's change in a merge with a draft that typed a note).
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { toA1 } from '../../src/engine/xlsx/a1';
import type { CellModel } from '../../src/engine/xlsx/types';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

interface External {
  /** the formula, given the input column it reads (1..3) */
  formula: (input: number) => string;
  /** the value Excel saved, given that input's value */
  saved: (value: number) => number | string;
  reads: boolean;
}

const EXTERNALS: readonly External[] = [
  {
    formula: (k) => `_xlfn.WEBSERVICE("http://example.test/q?n="&${toA1(1, k)})`,
    saved: (v) => `<a>${v}</a>`,
    reads: true,
  },
  { formula: () => '_xlfn.CUBEVALUE("Conn","[Measures].[Sales]")', saved: () => 42, reads: false },
  { formula: () => '_xlfn.CUBEMEMBER("Conn","[Date].[2024]")', saved: () => '2024', reads: false },
  {
    formula: () => '_xlfn.CUBESETCOUNT(_xlfn.CUBESET("Conn","[Date].Children"))',
    saved: () => 12,
    reads: false,
  },
  {
    formula: (k) =>
      `_xlfn.FILTERXML(_xlfn.WEBSERVICE("http://example.test/x?n="&${toA1(1, k)}),"//a")`,
    saved: (v) => String(v),
    reads: true,
  },
  { formula: (k) => `_xlfn.ENCODEURL(${toA1(1, k)})`, saved: (v) => String(v), reads: true },
  { formula: () => '_xlfn.CUBEKPIMEMBER("Conn","Margin",1)', saved: () => 'Margin', reads: false },
];

interface Shape {
  inputs: [number, number, number];
  /** row 2: which external, and which input it reads */
  externals: Array<{ kind: number; input: number }>;
  /** row 3: each a formula of an external above it (by column) and an input */
  dependents: Array<{ external: number; input: number; len: boolean }>;
}

const shape: fc.Arbitrary<Shape> = fc
  .record({
    inputs: fc.tuple(
      fc.integer({ min: 1, max: 9 }),
      fc.integer({ min: 1, max: 9 }),
      fc.integer({ min: 1, max: 9 }),
    ),
    externals: fc.array(
      fc.record({ kind: fc.nat(EXTERNALS.length - 1), input: fc.integer({ min: 1, max: 3 }) }),
      {
        minLength: 1,
        maxLength: 5,
      },
    ),
    dependents: fc.array(
      fc.record({ external: fc.nat(4), input: fc.integer({ min: 1, max: 3 }), len: fc.boolean() }),
      { maxLength: 4 },
    ),
  })
  .map((s) => ({
    ...s,
    dependents: s.dependents.map((d) => ({ ...d, external: d.external % s.externals.length })),
  }));

const xmlText = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function cellXml(r: number, c: number, formula: string, value: number | string): string {
  const ref = toA1(r, c);
  return typeof value === 'number'
    ? `<c r="${ref}"><f>${xmlText(formula)}</f><v>${value}</v></c>`
    : `<c r="${ref}" t="str"><f>${xmlText(formula)}</f><v>${xmlText(value)}</v></c>`;
}

/** The workbook as Excel saved it, and each formula cell's saved value by address. */
function build(s: Shape, inputs = s.inputs, note = false) {
  const saved = new Map<string, number | string>();
  const externalValue = s.externals.map((e) => EXTERNALS[e.kind].saved(inputs[e.input - 1]));
  const row1 = inputs.map((v, i) => `<c r="${toA1(1, i + 1)}"><v>${v}</v></c>`).join('');
  const row2 = s.externals
    .map((e, i) => {
      saved.set(toA1(2, i + 1), externalValue[i]);
      return cellXml(2, i + 1, EXTERNALS[e.kind].formula(e.input), externalValue[i]);
    })
    .join('');
  const row3 = s.dependents
    .map((d, i) => {
      const ext = toA1(2, d.external + 1);
      const input = toA1(1, d.input);
      const base = externalValue[d.external];
      const formula = d.len ? `LEN(${ext})+${input}` : `N(${ext})*2+${input}`;
      const value =
        (d.len ? String(base).length : (typeof base === 'number' ? base : 0) * 2) +
        inputs[d.input - 1];
      saved.set(toA1(3, i + 1), value);
      return cellXml(3, i + 1, formula, value);
    })
    .join('');
  // row 4: the inputs' sum, a formula the engine computes
  saved.set('A4', inputs[0] + inputs[1] + inputs[2]);
  const row4 = cellXml(4, 1, 'SUM(A1:C1)', inputs[0] + inputs[1] + inputs[2]);
  const row5 = note ? '<row r="5"><c r="A5" t="inlineStr"><is><t>checked</t></is></c></row>' : '';
  const file = buildZip(
    oneSheet(
      `<sheetData><row r="1">${row1}</row><row r="2">${row2}</row>${row3 ? `<row r="3">${row3}</row>` : ''}<row r="4">${row4}</row>${row5}</sheetData>`,
    ),
  );
  return { file, saved };
}

/** Every external keeps Excel's value; nothing is an error; the sum is computed; the rest computed or named. */
function check(
  s: Shape,
  cells: Record<string, CellModel>,
  notices: string[],
  edited: [number, number],
  what: string,
) {
  const named = notices.join(' ');
  const { saved } = build(s);
  for (const [i] of s.externals.entries()) {
    const ref = toA1(2, i + 1);
    expect(cells[`2:${i + 1}`]?.value, `${ref} ${what}`).toEqual(saved.get(ref));
  }
  for (const cell of Object.values(cells)) {
    if (!cell.formula) continue;
    expect(String(cell.value), `${toA1(cell.r, cell.c)} ${what}`).not.toMatch(
      /^#(NAME\?|ERROR!|VALUE!|N\/A)/,
    );
  }
  const inputs = [...s.inputs];
  inputs[edited[0] - 1] = edited[1];
  expect(cells['4:1']?.value, `A4 ${what}`).toBe(inputs[0] + inputs[1] + inputs[2]);
  for (const [i, d] of s.dependents.entries()) {
    const ref = toA1(3, i + 1);
    const cell = cells[`3:${i + 1}`];
    const external = s.externals[d.external];
    const base = saved.get(toA1(2, d.external + 1)) as number | string;
    const value =
      (d.len ? String(base).length : (typeof base === 'number' ? base : 0) * 2) +
      inputs[d.input - 1];
    // computed from Excel's value of the external, or named as possibly out of date
    const fedByEdit =
      d.input === edited[0] || (EXTERNALS[external.kind].reads && external.input === edited[0]);
    if (named.includes(`!${ref}`)) continue;
    if (fedByEdit) expect(cell?.value, `${ref} ${what}`).toBe(value);
    else expect(cell?.value, `${ref} ${what}`).toBe(saved.get(ref));
  }
}

const edit = fc.tuple(fc.integer({ min: 1, max: 3 }), fc.integer({ min: 10, max: 99 }));

describe('cube and web functions keep Excel’s value, and what reads them is computed or named', () => {
  it('generated: an edit to an input', async () => {
    await fc.assert(
      fc.asyncProperty(shape, edit, async (s, [col, value]) => {
        const out = await applyEditsDetailed(build(s).file, [
          { kind: 'set', sheet: 'S1', addr: toA1(1, col), input: String(value) },
        ]);
        const model = await xlsxEngine.parse(out.buffer);
        check(
          s,
          model.sheets[0].cells,
          out.notices,
          [col, value],
          JSON.stringify({ s, col, value }),
        );
      }),
      { numRuns: 40 },
    );
  });

  it('generated: Main’s edit to an input in a merge', async () => {
    await fc.assert(
      fc.asyncProperty(shape, edit, async (s, [col, value]) => {
        const inputs = [...s.inputs] as Shape['inputs'];
        inputs[col - 1] = value;
        const files = [build(s).file, build(s, inputs).file, build(s, s.inputs, true).file];
        const [base, main, draft] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
        const result = xlsxEngine.merge(base, main, draft, {});
        expect(result.conflicts).toEqual([]);
        const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
        const again = await xlsxEngine.parse(written.buffer);
        const what = JSON.stringify({ s, col, value });
        // Main computed its own values for what its edit fed: the merge keeps them where only the draft's note differs
        const cells = again.sheets[0].cells;
        for (const [i] of s.externals.entries())
          expect(cells[`2:${i + 1}`]?.value, `${toA1(2, i + 1)} ${what}`).toEqual(
            main.sheets[0].cells[`2:${i + 1}`]?.value,
          );
        expect(cells['5:1']?.value, what).toBe('checked');
        expect(cells['4:1']?.value, what).toBe(inputs[0] + inputs[1] + inputs[2]);
        expect(result.selfCheck(again).ok, what).toBe(true);
      }),
      { numRuns: 25 },
    );
  });
});
