/**
 * A formula a row edit only moves keeps the value Excel stored (found by the
 * fifth review's guard E). Before, every formula on a sheet whose rows moved
 * was recalculated, and where the engine's calculator and Excel's differ
 * (AND of an empty cell: Excel #VALUE!, the engine FALSE) the engine’s
 * value was written without a word. A formula a move can change (a range it
 * resized, ROW) is still recalculated.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { must } from '../helpers';

const t = (at: string, text: string) => `<c r="${at}" t="inlineStr"><is><t>${text}</t></is></c>`;
const v = (at: string, n: number) => `<c r="${at}"><v>${n}</v></c>`;

/** B2 =AND(E2) of an empty cell as Excel stores it (#VALUE!); A3:A5 numbers, C2 their sum, D2 its row. */
const BOOK = buildZip(
  oneSheet(
    '<sheetData><row r="1">' +
      v('A1', 0) +
      '</row><row r="2">' +
      t('A2', 'x') +
      '<c r="B2" t="e"><f>AND(E2)</f><v>#VALUE!</v></c><c r="C2"><f>SUM(A3:A5)</f><v>15</v></c><c r="D2"><f>ROW(A3)</f><v>3</v></c></row>' +
      [3, 4, 5].map((r) => `<row r="${r}">${v(`A${r}`, r + 1)}</row>`).join('') +
      '</sheetData>',
  ),
);

async function sheet(edit: { kind: 'insertRow' | 'deleteRow'; row: number }) {
  const out = await applyEditsDetailed(BOOK, [{ ...edit, sheet: 'S1' }]);
  expect(out.writer).toBe('patch');
  return must(
    (await JSZip.loadAsync(out.buffer)).file('xl/worksheets/sheet1.xml'),
    'the sheet',
  ).async('string');
}

describe('a formula a row edit only moves', () => {
  it('keeps Excel’s value after a row is inserted below it', async () => {
    expect(await sheet({ kind: 'insertRow', row: 6 })).toContain(
      '<c r="B2" t="e"><f>AND(E2)</f><v>#VALUE!</v></c>',
    );
  });

  it('keeps Excel’s value after a row above it is deleted, its reference moved', async () => {
    expect(await sheet({ kind: 'deleteRow', row: 1 })).toContain(
      '<c r="B1" t="e"><f>AND(E1)</f><v>#VALUE!</v></c>',
    );
  });

  it('is recalculated where the move changes it: a range that lost a row, and ROW', async () => {
    const xml = await sheet({ kind: 'deleteRow', row: 4 });
    expect(xml).toContain('<c r="C2"><f>SUM(A3:A4)</f><v>10</v></c>');
    const above = await sheet({ kind: 'insertRow', row: 1 });
    expect(above).toContain('<c r="D3"><f>ROW(A4)</f><v>4</v></c>');
  });
});
