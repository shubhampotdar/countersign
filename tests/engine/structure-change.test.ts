/**
 * A structure change is a change (sixth review, must 2). After a row or
 * column inserted or deleted, or a sheet added, removed or renamed, every
 * formula the dependency graph cannot see through (a 3-D reference, INDIRECT,
 * a defined name) is recalculated or marked, and a name whose range the move
 * resized counts as changed.
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { CellEdit } from '../../src/engine/xlsx/edits';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemParts } from './builders/items';
import { buildZip } from './builders/zip';

const lettered = (n: number) => ({
  name: 'ABC'[n],
  rows: [
    [0, 0],
    [0, n + 1],
    [0, 0],
  ],
});

/** Sheets A, B, C (B2 holds 1, 2, 3 on each) and T reading them three ways. */
function book(): Buffer {
  const parts = itemParts({
    sheets: [lettered(0), lettered(1), lettered(2), { name: 'T', rows: [[0]] }],
    names: [{ name: 'Data', formula: 'B!$A$1:$A$3' }],
  });
  const t = parts.find((part) => part.name === 'xl/worksheets/sheet4.xml');
  if (!t) throw new Error('no sheet T');
  t.content = String(t.content).replace(
    /<sheetData>.*<\/sheetData>/,
    '<sheetData><row r="1"><c r="A1"><f>SUM(A:C!B2)</f><v>6</v></c><c r="B1"><f>INDIRECT(D1&amp;"!B2")</f><v>2</v></c>' +
      '<c r="C1"><f>ROWS(Data)</f><v>3</v></c><c r="D1" t="inlineStr"><is><t>B</t></is></c></row></sheetData>',
  );
  return buildZip(parts);
}

/** T's three formulas after `edit`: each Excel's value, or marked not recalculated. */
async function after(edit: CellEdit, excel: Record<string, number>): Promise<void> {
  const out = await applyEditsDetailed(book(), [edit]);
  const t = (await parseXlsx(out.buffer)).sheets.find((sheet) => sheet.name === 'T');
  const marked = new Set(out.notRecalculated ?? []);
  for (const [addr, value] of Object.entries(excel)) {
    const key = `1:${addr.charCodeAt(0) - 64}`;
    const written = t?.cells[key]?.value;
    expect(
      written === value || marked.has(`T!${addr}`),
      `T!${addr}: written ${JSON.stringify(written)}, Excel ${value}, marked ${[...marked].join(',')}`,
    ).toBe(true);
  }
}

describe('formulas the dependency graph cannot see through, after a structure change', () => {
  it('a row inserted inside B2 and the name Data', () =>
    after({ kind: 'insertRow', sheet: 'B', row: 2 }, { A1: 4, B1: 0, C1: 4 }));

  it('a row deleted on B', () =>
    after({ kind: 'deleteRow', sheet: 'B', row: 1 }, { A1: 4, B1: 0, C1: 2 }));

  it('a row inserted on a sheet nothing names in the text (A, inside the 3-D range)', () =>
    after({ kind: 'insertRow', sheet: 'A', row: 1 }, { A1: 5, B1: 2, C1: 3 }));
});
