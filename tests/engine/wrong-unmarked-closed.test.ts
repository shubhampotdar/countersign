/**
 * The "wrong but unmarked" list closed (diff plan E4, unsure-inputs.ts). On
 * new inputs these formulas differ from Excel without calibration seeing it:
 * an approximate lookup over data not in order, AND, OR and PRODUCT of
 * nothing, REPLACE and SUBSTITUTE given fractions, SUMPRODUCT given text, an
 * error as a criterion, DAY, MONTH and YEAR of day 0, and SUBTOTAL and
 * AGGREGATE skipping hidden rows. Where a change gives one such inputs it
 * keeps Excel's value, marked; on inputs where the engine and Excel agree it
 * is recalculated as before.
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = number | string | boolean;
type Cell = Value | { error: string } | { f: string; v: Value };

const escape = (text: string) =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');

function cellXml(addr: string, cell: Cell): string {
  if (typeof cell === 'object' && 'error' in cell)
    return `<c r="${addr}" t="e"><v>${cell.error}</v></c>`;
  const [f, v] = typeof cell === 'object' ? [`<f>${escape(cell.f)}</f>`, cell.v] : ['', cell];
  if (typeof v === 'number') return `<c r="${addr}">${f}<v>${v}</v></c>`;
  if (typeof v === 'boolean') return `<c r="${addr}" t="b">${f}<v>${v ? 1 : 0}</v></c>`;
  return f
    ? `<c r="${addr}" t="str">${f}<v>${escape(v)}</v></c>`
    : `<c r="${addr}" t="inlineStr"><is><t>${escape(v)}</t></is></c>`;
}

/** One sheet "S1" of these cells, with these rows hidden. */
function book(cells: Record<string, Cell>, hidden: number[] = []): Buffer {
  const rows = new Map<number, string[]>();
  for (const [addr, cell] of Object.entries(cells)) {
    const r = Number(/\d+/.exec(addr)?.[0]);
    rows.set(r, [...(rows.get(r) ?? []), cellXml(addr, cell)]);
  }
  const xml = [...rows.entries()]
    .toSorted((x, y) => x[0] - y[0])
    .map(
      ([r, xs]) => `<row r="${r}"${hidden.includes(r) ? ' hidden="1"' : ''}>${xs.join('')}</row>`,
    )
    .join('');
  return buildZip(workbookParts([worksheet(`<sheetData>${xml}</sheetData>`)]));
}

/** The formula in Z1 after `addr` is set to `input`: marked, or recalculated to its value. */
async function after(
  cells: Record<string, Cell>,
  addr: string,
  input: string,
  hidden: number[] = [],
) {
  const out = await applyEditsDetailed(book(cells, hidden), [
    { kind: 'set', sheet: 'S1', addr, input },
  ]);
  const marked = (out.notRecalculated ?? []).map((ref) => ref.replaceAll("'", ''));
  const model = await parseXlsx(out.buffer);
  return { marked: marked.includes('S1!Z1'), value: model.sheets[0].cells['1:26']?.value };
}

const UNSORTED = { A1: 30, A2: 10, A3: 20, A4: 40, B1: 'c', B2: 'a', B3: 'b', B4: 'd' };
const SORTED = { A1: 10, A2: 20, A3: 30, A4: 40, B1: 'a', B2: 'b', B3: 'c', B4: 'd' };

describe('approximate lookups', () => {
  it('VLOOKUP over a first column not in order is marked', async () => {
    const out = await after(
      { ...UNSORTED, D1: 25, Z1: { f: 'VLOOKUP(D1,A1:B4,2)', v: 'a' } },
      'D1',
      '15',
    );
    expect(out.marked).toBe(true);
  });

  it('VLOOKUP over a sorted first column is recalculated', async () => {
    const out = await after(
      { ...SORTED, D1: 25, Z1: { f: 'VLOOKUP(D1,A1:B4,2,TRUE)', v: 'b' } },
      'D1',
      '35',
    );
    expect(out).toEqual({ marked: false, value: 'c' });
  });

  it('an exact VLOOKUP over data not in order is recalculated', async () => {
    const out = await after(
      { ...UNSORTED, D1: 30, Z1: { f: 'VLOOKUP(D1,A1:B4,2,FALSE)', v: 'c' } },
      'D1',
      '20',
    );
    expect(out).toEqual({ marked: false, value: 'b' });
  });

  it('a column with a value twice, or an empty cell between values, is not in order', async () => {
    const twice = { ...SORTED, A3: 20 };
    expect(
      (await after({ ...twice, D1: 25, Z1: { f: 'VLOOKUP(D1,A1:B4,2)', v: 'c' } }, 'D1', '35'))
        .marked,
    ).toBe(true);
    const { A3: _gap, ...gap } = SORTED;
    expect(
      (await after({ ...gap, D1: 25, Z1: { f: 'VLOOKUP(D1,A1:B4,2)', v: 'b' } }, 'D1', '35'))
        .marked,
    ).toBe(true);
  });

  it('MATCH: approximate over data not in order marked, exact not, descending with -1 recalculated', async () => {
    expect(
      (await after({ ...UNSORTED, D1: 25, Z1: { f: 'MATCH(D1,A1:A4)', v: 3 } }, 'D1', '15')).marked,
    ).toBe(true);
    expect(
      await after({ ...UNSORTED, D1: 30, Z1: { f: 'MATCH(D1,A1:A4,0)', v: 1 } }, 'D1', '40'),
    ).toEqual({ marked: false, value: 4 });
    const down = { A1: 40, A2: 30, A3: 20, A4: 10 };
    expect(
      await after({ ...down, D1: 25, Z1: { f: 'MATCH(D1,A1:A4,-1)', v: 2 } }, 'D1', '15'),
    ).toEqual({ marked: false, value: 3 });
  });

  it('HLOOKUP and LOOKUP read their first row and searched vector', async () => {
    const row = { A1: 30, B1: 10, C1: 20, A2: 'c', B2: 'a', C2: 'b', D1: 25 };
    expect(
      (await after({ ...row, Z1: { f: 'HLOOKUP(D1,A1:C2,2)', v: 'b' } }, 'D1', '15')).marked,
    ).toBe(true);
    expect(
      (
        await after(
          { ...UNSORTED, D1: 25, Z1: { f: 'LOOKUP(D1,A1:A4,B1:B4)', v: 'b' } },
          'D1',
          '15',
        )
      ).marked,
    ).toBe(true);
    // over a sorted vector: right (or marked for a reason of its own, never wrong)
    const sorted = await after(
      { ...SORTED, D1: 25, Z1: { f: 'LOOKUP(D1,A1:A4,B1:B4)', v: 'b' } },
      'D1',
      '35',
    );
    expect(sorted.marked || sorted.value === 'c').toBe(true);
  });
});

describe('the rest of the list', () => {
  it('AND and OR of references holding no logical value are marked; given one, recalculated', async () => {
    const cells = { E1: true, E2: 'y', Z1: { f: 'AND(E1:E2)', v: true } as Cell };
    expect((await after(cells, 'E1', 'z')).marked).toBe(true);
    expect((await after({ ...cells, Z1: { f: 'OR(E1:E2)', v: true } }, 'E1', 'z')).marked).toBe(
      true,
    );
    expect(await after(cells, 'E1', 'FALSE')).toEqual({ marked: false, value: false });
    // a comparison is a logical value
    expect((await after({ ...cells, Z1: { f: 'AND(E1="z")', v: false } }, 'E1', 'z')).marked).toBe(
      false,
    );
  });

  it('PRODUCT of references holding no number is marked; with one, recalculated', async () => {
    const cells = { E1: 2, E2: 'y', Z1: { f: 'PRODUCT(E1:E2)', v: 2 } as Cell };
    expect((await after(cells, 'E1', 'z')).marked).toBe(true);
    expect(await after(cells, 'E1', '4')).toEqual({ marked: false, value: 4 });
  });

  it('REPLACE with a fractional start, SUBSTITUTE with a fractional instance: marked', async () => {
    const replace = { F1: 2, Z1: { f: 'REPLACE("abcdef",F1,2,"x")', v: 'axdef' } as Cell };
    expect((await after(replace, 'F1', '2.5')).marked).toBe(true);
    expect(await after(replace, 'F1', '3')).toEqual({ marked: false, value: 'abxef' });
    const substitute = { F1: 1, Z1: { f: 'SUBSTITUTE("a-b-c","-","+",F1)', v: 'a+b-c' } as Cell };
    expect((await after(substitute, 'F1', '1.5')).marked).toBe(true);
    expect(await after(substitute, 'F1', '2')).toEqual({ marked: false, value: 'a-b+c' });
  });

  it('SUMPRODUCT given a range holding text is marked', async () => {
    const cells = {
      A1: 1,
      A2: 2,
      B1: 3,
      B2: 4,
      Z1: { f: 'SUMPRODUCT(A1:A2,B1:B2)', v: 11 } as Cell,
    };
    expect((await after(cells, 'B2', 'n/a')).marked).toBe(true);
    expect(await after(cells, 'B2', '5')).toEqual({ marked: false, value: 13 });
  });

  it('an error as a criterion is marked', async () => {
    const na = { error: '#N/A' };
    const cells = { A1: 1, A2: 2, G1: 1, Z1: { f: 'COUNTIF(A1:A2,G1)', v: 1 } as Cell };
    expect((await after({ ...cells, G1: na }, 'A1', '3')).marked).toBe(true);
    expect(await after(cells, 'G1', '2')).toEqual({ marked: false, value: 1 });
    const ifs = {
      A1: 1,
      A2: 2,
      B1: 5,
      B2: 6,
      G1: na,
      Z1: { f: 'SUMIFS(B1:B2,A1:A2,G1)', v: 0 } as Cell,
    };
    expect((await after(ifs, 'B1', '7')).marked).toBe(true);
  });

  it('DAY, MONTH and YEAR of day 0 are marked; of a date, recalculated', async () => {
    // 45000 is 15 March 2023
    for (const [f, v] of [
      ['DAY(H1)', 15],
      ['MONTH(H1)', 3],
      ['YEAR(H1)', 2023],
    ] as const) {
      const cells = { H1: 45000, Z1: { f, v } as Cell };
      expect((await after(cells, 'H1', '0')).marked).toBe(true);
      expect((await after(cells, 'H1', '45001')).marked).toBe(false);
    }
  });

  it('SUBTOTAL 101 to 111 and AGGREGATE ignoring hidden rows, over a hidden row, are marked', async () => {
    // row 2 hidden and 0, so the stored value agrees with the engine's until a change gives it a value
    const cells = { A1: 1, A2: 0 };
    for (const f of ['SUBTOTAL(109,A1:A2)', 'AGGREGATE(9,5,A1:A2)'])
      expect((await after({ ...cells, Z1: { f, v: 1 } }, 'A2', '5', [2])).marked).toBe(true);
    // with no row hidden, SUBTOTAL 109 is recalculated (AGGREGATE the engine does not compute at all)
    expect(await after({ ...cells, Z1: { f: 'SUBTOTAL(109,A1:A2)', v: 1 } }, 'A2', '5')).toEqual({
      marked: false,
      value: 6,
    });
    // SUBTOTAL 9 counts hidden rows, as the engine does
    expect(await after({ ...cells, Z1: { f: 'SUBTOTAL(9,A1:A2)', v: 1 } }, 'A2', '5', [2])).toEqual(
      {
        marked: false,
        value: 6,
      },
    );
  });
});
