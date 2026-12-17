/**
 * Values the engine wrote unlike Excel's, with nothing marking them, found on
 * real files (realcheck r17; the files are not in the repository, so each is
 * rebuilt here as the least workbook that shows it):
 *
 * - F9: a merge laying the draft's edit of a record on Main's moved copy of
 *   it kept the stored value of the formula that edit feeds (Enron
 *   Consolidated_2000, Consolidated!U210 =+T210-R210 written 24 over
 *   5825 - 6956). Every formula written is recalculated or marked.
 * - F10: ISBLANK of a name of an empty cell was FALSE, so
 *   IF(OR(ISBLANK(name),ISERROR(name)),"",name) was 0 (CERS3 workbook,
 *   Waste!I18, written as the date 30/12/1899) where Excel gives "".
 * - F11: INDEX given a fractional row gave the range's first cell where
 *   Excel truncates (Verification report template, Accounting!BR4).
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed, recalcXlsxDetailed } from '../../src/engine/xlsx/write';
import type { MergeConflict, Resolutions } from '../../src/engine/types';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = number | string | boolean;
type Cell = Value | { f: string; v: Value };

const escape = (text: string) =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');

function cellXml(addr: string, cell: Cell): string {
  const [f, v] = typeof cell === 'object' ? [`<f>${escape(cell.f)}</f>`, cell.v] : ['', cell];
  if (typeof v === 'number') return `<c r="${addr}">${f}<v>${v}</v></c>`;
  if (typeof v === 'boolean') return `<c r="${addr}" t="b">${f}<v>${v ? 1 : 0}</v></c>`;
  return f
    ? `<c r="${addr}" t="str">${f}<v>${escape(v)}</v></c>`
    : `<c r="${addr}" t="inlineStr"><is><t>${escape(v)}</t></is></c>`;
}

/** A sheet part of these cells. */
function sheet(cells: Record<string, Cell>): string {
  const rows = new Map<number, string[]>();
  for (const [addr, cell] of Object.entries(cells)) {
    const r = Number(/\d+/.exec(addr)?.[0]);
    rows.set(r, [...(rows.get(r) ?? []), cellXml(addr, cell)]);
  }
  const xml = [...rows.entries()]
    .toSorted((x, y) => x[0] - y[0])
    .map(([r, xs]) => `<row r="${r}">${xs.join('')}</row>`)
    .join('');
  return worksheet(`<sheetData>${xml}</sheetData>`);
}

/** A workbook of these sheets (S1, S2, …) and defined names. */
function book(sheets: Array<Record<string, Cell>>, names: Record<string, string> = {}): Buffer {
  const defined = Object.entries(names)
    .map(([name, ref]) => `<definedName name="${name}">${escape(ref)}</definedName>`)
    .join('');
  return buildZip(
    workbookParts(sheets.map(sheet), defined ? `<definedNames>${defined}</definedNames>` : ''),
  );
}

const valueAt = async (file: Buffer, sheetIndex: number, key: string) =>
  (await parseXlsx(file)).sheets[sheetIndex].cells[key]?.value ?? null;

/** Records name, price, cost and margin (=B-C), one per row, in this order. */
function records(order: string[], prices: Record<string, number> = {}): Buffer {
  const cells: Record<string, Cell> = { A1: 'Item', B1: 'Price', C1: 'Cost', D1: 'Margin' };
  order.forEach((name, i) => {
    const r = i + 2;
    const price = prices[name] ?? 100 + name.charCodeAt(0);
    const cost = 50 + name.charCodeAt(0);
    cells[`A${r}`] = name;
    cells[`B${r}`] = price;
    cells[`C${r}`] = cost;
    cells[`D${r}`] = { f: `B${r}-C${r}`, v: price - cost };
  });
  return buildZip(workbookParts([sheet(cells)]));
}

// S1 (Voyage) C16 empty, D1 an input; S2 (Waste) reads C16 through a name, as Excel stored it
const voyageBook = () =>
  book(
    [
      { A1: 'Voyage', D1: 1 },
      {
        I18: { f: 'IF(OR(ISBLANK(VOY_ETD),ISERROR(VOY_ETD)),"",VOY_ETD)', v: '' },
        J18: { f: 'ISBLANK(VOY_ETD)', v: true },
        K18: { f: 'COUNT(VOY_ETD)+S1!D1', v: 1 },
      },
    ],
    { VOY_ETD: 'S1!$C$16' },
  );

// S1 ('Opinion Statement') A2:A100 hold the row's number as text, A1 empty; S2 (Accounting) BR1 a
// row number and BR4 Excel's formula reading it
const verificationBook = () => {
  const opinion: Record<string, Cell> = {};
  for (let r = 2; r <= 100; r++) opinion[`A${r}`] = `line ${r}`;
  return book([
    opinion,
    {
      BR1: 87,
      BR4: { f: 'IF(INDEX(S1!$A:$A,BR$1)="","",INDEX(S1!$A:$A,BR$1))', v: 'line 87' },
    },
  ]);
};

describe('F9: what a merge writes is recalculated or marked', () => {
  it('a draft’s edit laid on a record Main moved recalculates what it feeds', async () => {
    const order = ['apple', 'banana', 'cherry', 'damson', 'elder', 'fig', 'grape', 'kiwi'];
    const base = records(order);
    // Main moves cherry to the end; the draft changes cherry's price where it was
    const main = records([...order.filter((name) => name !== 'cherry'), 'cherry']);
    const branch = records(order, { cherry: 500 });
    const models = await Promise.all([base, main, branch].map((file) => parseXlsx(file)));
    let merged = xlsxEngine.merge(models[0], models[1], models[2], {});
    const decided: Resolutions = {};
    for (const conflict of merged.conflicts as MergeConflict[])
      if (conflict.options[0]) decided[conflict.id] = conflict.options[0].key;
    if (merged.unresolved.length)
      merged = xlsxEngine.merge(models[0], models[1], models[2], decided);
    const written = await merged.write({ base, main, branch });
    const back = (await parseXlsx(written.buffer)).sheets[0];
    const marked = new Set((written.notRecalculated ?? []).map((ref) => ref.replaceAll("'", '')));
    // every formula written holds what its inputs give, or is marked
    const wrong = Object.values(back.cells).filter((cell) => {
      if (!cell.formula || marked.has(`S1!D${cell.r}`)) return false;
      const [price, cost] = [back.cells[`${cell.r}:2`]?.value, back.cells[`${cell.r}:3`]?.value];
      return cell.value !== Number(price) - Number(cost);
    });
    expect(
      wrong.map((cell) => `D${cell.r} =${cell.formula} written ${String(cell.value)}`),
    ).toEqual([]);
    // and cherry's own margin, wherever it went, is the draft's price less its cost
    const cherry = Object.values(back.cells).find(
      (cell) => cell.c === 1 && cell.value === 'cherry',
    );
    expect(cherry && back.cells[`${cherry.r}:2`]?.value).toBe(500);
    expect(cherry && back.cells[`${cherry.r}:4`]?.value).toBe(500 - (50 + 'c'.charCodeAt(0)));
  });
});

describe('F10: a name of an empty cell is that cell', () => {
  it('ISBLANK of it is TRUE, and IF(ISBLANK(name),"",name) is "" when a change reaches it', async () => {
    // a row inserted on the sheet the name points into: every formula using a name is recalculated
    const out = await applyEditsDetailed(voyageBook(), [
      { kind: 'insertRow', sheet: 'S1', row: 2 },
      { kind: 'set', sheet: 'S1', addr: 'D1', input: '5' },
    ]);
    const cells = (await parseXlsx(out.buffer)).sheets[1].cells;
    // "" reads back as empty text or nothing; never 0 (the date 30/12/1899 in a date format)
    expect(['', null]).toContain(cells['18:9']?.value ?? null);
    expect(cells['18:10']?.value).toBe(true);
    // COUNT of a name of an empty cell counts nothing
    expect(cells['18:11']?.value).toBe(5);
    expect(out.notRecalculated ?? []).toEqual([]);
  });
});

describe('F11: INDEX truncates a fractional row', () => {
  it('INDEX(column, 97.7) is row 97', async () => {
    const out = await applyEditsDetailed(verificationBook(), [
      { kind: 'set', sheet: 'S2', addr: 'BR1', input: '97.7' },
    ]);
    expect(out.notRecalculated ?? []).toEqual([]);
    expect(await valueAt(out.buffer, 1, '4:70')).toBe('line 97');
  });
});

// the round-18 clean-copy check: the generated Bayview examples, written without cached values and
// recalculated by the engine, came out with 538 formulas left empty, because INDEX and YEAR read
// as given an empty cell where their argument was a formula with no value yet
describe('the input rules read a formula’s value as the engine computed it', () => {
  it('fills every formula of a file written without values', async () => {
    const file = buildZip(
      workbookParts([
        worksheet(
          '<sheetData>' +
            '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1</f></c>' +
            '<c r="C1"><f>INDEX(D2:F2,1,B1)</f></c><c r="D1"><f>YEAR(B1*1000)</f></c></row>' +
            '<row r="2"><c r="D2"><v>10</v></c><c r="E2"><v>20</v></c><c r="F2"><v>30</v></c></row>' +
            '</sheetData>',
        ),
      ]),
    );
    const out = await recalcXlsxDetailed(file);
    expect(out.notices).toEqual([]);
    expect(await valueAt(out.buffer, 0, '1:3')).toBe(20);
    expect(await valueAt(out.buffer, 0, '1:4')).toBe(1905);
  });
});
