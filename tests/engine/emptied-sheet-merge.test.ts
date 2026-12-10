/**
 * Main empties a sheet and the draft adds a row to it (found by the
 * writers-accept property run on 54084 - Greek - beyond BMP.xlsx). A sheet
 * with no cells reads as its rows and its columns deleted, and a cell in a
 * row the draft added did not count as an edit of its column: the merge
 * dropped the draft's row without a word. Now it is a conflict of the
 * existing kind, Main deleted a column the draft edited.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const sheet = (rows: string) => buildZip(oneSheet(`<sheetData>${rows}</sheetData>`));
const BASE = sheet('<row r="1"><c r="A1"><v>7</v></c></row>');
const MAIN = sheet('');
const DRAFT = sheet(
  '<row r="1"><c r="A1"><v>7</v></c></row><row r="2"><c r="A2"><v>0</v></c></row>',
);

async function merge(resolutions: Record<string, string>) {
  const [b, m, d] = await Promise.all([BASE, MAIN, DRAFT].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, resolutions);
  const written = await xlsxEngine.parse(
    (await result.write({ base: BASE, main: MAIN, branch: DRAFT })).buffer,
  );
  return { result, written };
}

describe('a row the draft adds to a sheet Main emptied', () => {
  it('is a conflict, not dropped', async () => {
    const { result } = await merge({});
    expect(result.conflicts.map((conflict) => conflict.kind)).toEqual(['col-delete-edit']);
  });

  it('is written when the draft’s side is kept', async () => {
    const { result } = await merge({});
    const { result: kept, written } = await merge({ [result.conflicts[0].id]: 'keep' });
    expect(
      Object.values(written.sheets[0].cells).map((cell) => [cell.r, cell.c, cell.value]),
    ).toEqual([[1, 1, 0]]);
    expect(kept.selfCheck(written).residue).toEqual([]);
  });
});
