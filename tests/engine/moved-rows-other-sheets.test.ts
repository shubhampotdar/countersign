/**
 * A row cut and pasted elsewhere keeps its references to other sheets as
 * written, where a sort may shift them with the row. The move finder read
 * them only from the formula's row, so a cut row read as deleted and added,
 * and where both sides moved rows the merge kept both copies (the round-18
 * census, imball0202's summary sheet: "Williams" and "Citizens-Griffith"
 * twice). Both readings find the move now.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const NAMES = ['Alpha', 'Bravo', 'Charlie', 'Delta', 'Echo', 'Foxtrot', 'Golf', 'Hotel'];

/** S1 lists the records, each reading its own line of S2 (`line`, as written); S2 holds the amounts. */
function book(order: string[]): Buffer {
  const rows = order.map((name, k) => {
    const r = k + 1;
    const line = NAMES.indexOf(name) + 1;
    return `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>${name}</t></is></c><c r="B${r}"><f>+S2!B${line}</f><v>${line * 10}</v></c></row>`;
  });
  const amounts = NAMES.map(
    (_, k) => `<row r="${k + 1}"><c r="B${k + 1}"><v>${(k + 1) * 10}</v></c></row>`,
  );
  return buildZip(
    workbookParts([
      worksheet(`<sheetData>${rows.join('')}</sheetData>`),
      worksheet(`<sheetData>${amounts.join('')}</sheetData>`),
    ]),
  );
}

const moved = (order: string[], name: string, to: number) => {
  const out = order.filter((one) => one !== name);
  out.splice(to, 0, name);
  return out;
};

/** The merge decided by `pick` for every question, written and read back: S1's names, its formulas, and the check. */
async function mergedBy(main: string[], draft: string[], pick: 'first' | 'last') {
  const files = [book(NAMES), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const decided: Record<string, string> = {};
  for (const conflict of xlsxEngine.merge(b, m, d, {}).conflicts)
    decided[conflict.id] =
      (pick === 'first' ? conflict.options[0] : conflict.options.at(-1))?.key ?? '';
  const result = xlsxEngine.merge(b, m, d, decided);
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const back = await xlsxEngine.parse(written.buffer);
  const sheet = back.sheets[0];
  const rows: Array<[string, string | undefined]> = [];
  for (let r = 1; sheet.cells[`${r}:1`]; r++)
    rows.push([String(sheet.cells[`${r}:1`].value), sheet.cells[`${r}:2`]?.formula]);
  return { rows, ok: result.selfCheck(back).ok };
}

describe('rows cut and pasted, their references to other sheets kept as written', () => {
  for (const [what, main, draft] of [
    [
      'different records',
      moved(moved(NAMES, 'Golf', 1), 'Delta', 6),
      moved(moved(NAMES, 'Bravo', 5), 'Hotel', 0),
    ],
    ['the same record, to different places', moved(NAMES, 'Golf', 1), moved(NAMES, 'Golf', 7)],
  ] as const)
    it(`both sides move ${what}: every record once, reading its own line of S2, whatever is decided`, async () => {
      for (const pick of ['first', 'last'] as const) {
        const { rows, ok } = await mergedBy(main, draft, pick);
        expect(rows.map(([name]) => name).toSorted()).toEqual(NAMES.toSorted());
        for (const [name, formula] of rows) expect(formula).toBe(`+S2!B${NAMES.indexOf(name) + 1}`);
        expect(ok).toBe(true);
      }
    });
});
