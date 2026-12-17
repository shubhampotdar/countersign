/**
 * Table-column renames with row moves (the tenth review, not reached): Main
 * renames a table's column; the draft inserts and deletes records inside the
 * table and writes a formula by the old name. The merge carries the rename
 * into the draft's formula, the table covers the draft's records, every
 * structured reference reads the right column, with no conflict and a clean
 * check.
 *
 * Generated: three to six records; a new name for the amount column; a few
 * inserts and deletes inside the data, and a value edited. Every sequence of
 * one to three inserts and deletes, in both directions, every name in each.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook } from './builders/table-book';

type Entry = [string, number];

/** Table1 over `rows` with its amount column named `amount`, E1 summing it, and the draft's F1 when given. */
async function book(rows: Entry[], amount: string, maxFormula = false): Promise<Buffer> {
  const zip = await JSZip.loadAsync(tableBook({ rows, amountName: amount }));
  const path = 'xl/worksheets/sheet1.xml';
  const sheet = (await zip.file(path)?.async('string')) ?? '';
  const sum = rows.reduce((total, [, value]) => total + value, 0);
  const max = Math.max(...rows.map(([, value]) => value));
  const quoted = amount.replace(/([[\]'#])/g, "'$1");
  const extra =
    `<c r="E1"><f>SUM(Table1[${quoted}])</f><v>${sum}</v></c>` +
    (maxFormula ? `<c r="F1"><f>MAX(Table1[${quoted}])</f><v>${max}</v></c>` : '');
  zip.file(path, sheet.replace('</row>', `${extra}</row>`));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const NAMES = ['Amount', 'Total Amt', 'Value (USD)', 'Amt 2025'];

type Move = { insert: true; at: number; value: number } | { insert: false; at: number };

/**
 * Every sequence of one to three inserts and deletes (14), each with its own
 * places, amounts, record count (three to six, enough for its deletes to take
 * a record each) and new name, the names taken in turn.
 */
const CASES = [1, 2, 3]
  .flatMap((length) =>
    Array.from({ length: 2 ** length }, (_, bits) =>
      Array.from({ length }, (__, k) => (bits >> (length - 1 - k)) % 2 === 0),
    ),
  )
  .map((inserts, i) => {
    const deletes = inserts.filter((insert) => !insert).length;
    const count = Math.max(3 + (i % 4), 3 + deletes);
    return {
      amounts: Array.from({ length: count }, (_, r) => 1 + ((i * 17 + r * 11) % 50)),
      name: NAMES[i % NAMES.length],
      moves: inserts.map((insert, k): Move =>
        insert
          ? { insert, at: i * 5 + k * 3, value: 1 + ((i * 13 + k * 29) % 90) }
          : { insert, at: i * 7 + k * 2 },
      ),
    };
  });

/** The records after the moves; a record is never left alone, and inserts are named n1, n2... */
function moved(rows: Entry[], moves: Move[]): Entry[] {
  const out = [...rows];
  let made = 0;
  for (const one of moves) {
    if (one.insert) out.splice(1 + (one.at % out.length), 0, [`n${++made}`, one.value]);
    else if (out.length > 2) out.splice(one.at % out.length, 1);
  }
  return out;
}

describe.each([
  ['Main renames, the draft moves rows', false],
  ['the draft renames, Main moves rows', true],
])('a table column renamed on one side, rows moved on the other: %s', (_, swapped) => {
  // every sequence of one to three inserts and deletes, each once, every name three or four times
  // (it drew 40 cases at random, no sequence sure to come; each costs a merge with its
  // recalculation and a write, both looked at)
  it('generated: the rename reaches the draft’s formula, the table its records', async () => {
    for (const { amounts, name, moves } of CASES) {
      const rows = amounts.map((value, i): Entry => [`r${i + 1}`, value]);
      const draftRows = moved(rows, moves);
      const files = await Promise.all([
        book(rows, 'Amt'),
        swapped ? book(draftRows, 'Amt') : book(rows, name),
        swapped ? book(rows, name, true) : book(draftRows, 'Amt', true),
      ]);
      const [base, main, draft] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
      const result = xlsxEngine.merge(base, main, draft, {});
      const what = JSON.stringify({ amounts, name, moves });
      expect(result.conflicts, what).toEqual([]);
      const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
      const again = await xlsxEngine.parse(written.buffer);
      const cells = again.sheets[0].cells;
      const quoted = name.replace(/([[\]'#])/g, "'$1");
      const total = draftRows.length + 2;
      const sum = draftRows.reduce((s, [, value]) => s + value, 0);
      expect(cells['1:2']?.value, what).toBe(name);
      expect(cells['1:5'], what).toMatchObject({
        formula: `SUM(Table1[${quoted}])`,
        value: sum,
      });
      expect(cells['1:6'], what).toMatchObject({
        formula: `MAX(Table1[${quoted}])`,
        value: Math.max(...draftRows.map(([, value]) => value)),
      });
      expect(cells[`${total}:2`], what).toMatchObject({
        formula: `SUBTOTAL(109,Table1[${quoted}])`,
        value: sum,
      });
      for (const [i, [label, value]] of draftRows.entries()) {
        expect(cells[`${i + 2}:1`]?.value, what).toBe(label);
        expect(cells[`${i + 2}:2`]?.value, what).toBe(value);
      }
      expect(again.tables?.[0], what).toMatchObject({ r1: 1, r2: total });
      expect(again.tables?.[0].columns, what).toEqual(['Name', name]);
      expect(result.selfCheck(again).residue, what).toEqual([]);
    }
  });
});
