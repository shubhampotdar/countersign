/**
 * Excel will not delete part of an array formula, a spilled array or a data
 * table, nor insert a row inside one (“You can't change part of an array”).
 * An edit that would is refused with that reason; in a merge, one side
 * deleting part of one the other side has is a conflict whose only answer is
 * to keep the row. Before, the cut range was written as plain values, with
 * no notice.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { InvalidEditError } from '../../src/engine/common/errors';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { must } from '../helpers';

const book = (rows: string): Buffer => buildZip(oneSheet(`<sheetData>${rows}</sheetData>`));
const v = (at: string, n: number): string => `<c r="${at}"><v>${n}</v></c>`;
const t = (at: string, text: string): string =>
  `<c r="${at}" t="inlineStr"><is><t>${text}</t></is></c>`;

// B2:B4 holds one array, filled from A2:A4; D5 adds it up
const CSE = book(
  `<row r="1">${t('A1', 'Item')}</row>` +
    `<row r="2">${v('A2', 1)}<c r="B2"><f t="array" ref="B2:B4">A2:A4*2</f><v>2</v></c></row>` +
    `<row r="3">${v('A3', 2)}${v('B3', 4)}</row>` +
    `<row r="4">${v('A4', 3)}${v('B4', 6)}</row>` +
    `<row r="5"><c r="D5"><f>SUM(B2:B4)</f><v>12</v></c></row>`,
);
const SPILL = book(
  `<row r="1">${t('A1', 'Item')}</row>` +
    `<row r="2">${v('A2', 3)}<c r="B2" cm="1"><f t="array" ref="B2:B4">_xlfn._xlws.SORT(A2:A4)</f><v>1</v></c></row>` +
    `<row r="3">${v('A3', 1)}${v('B3', 2)}</row>` +
    `<row r="4">${v('A4', 2)}${v('B4', 3)}</row>`,
);
const TABLE = book(
  `<row r="1">${v('A1', 2)}<c r="B1"><f>A1*10</f><v>20</v></c></row>` +
    `<row r="2"><c r="B2"><f>B1</f><v>20</v></c></row>` +
    `<row r="3">${v('A3', 3)}<c r="B3"><f t="dataTable" ref="B3:B4" dt2D="0" dtr="0" r1="A1"/><v>30</v></c></row>` +
    `<row r="4">${v('A4', 4)}${v('B4', 40)}</row>`,
);

const row = (kind: 'insertRow' | 'deleteRow', at: number): CellEdit => ({
  kind,
  sheet: 'S1',
  row: at,
});

describe('a row edit that would cut an array formula or a data table', () => {
  it.each([
    ['an array formula, its first row deleted', CSE, row('deleteRow', 2), 'array formula at B2:B4'],
    ['an array formula, a middle row deleted', CSE, row('deleteRow', 3), 'array formula at B2:B4'],
    ['an array formula, a row inserted inside', CSE, row('insertRow', 3), 'array formula at B2:B4'],
    [
      'a spilled array, its first row deleted',
      SPILL,
      row('deleteRow', 2),
      'array formula at B2:B4',
    ],
    ['a data table, its first row deleted', TABLE, row('deleteRow', 3), 'data table at B3:B4'],
    ['a data table, its last row deleted', TABLE, row('deleteRow', 4), 'data table at B3:B4'],
  ])('is refused with Excel’s reason: %s', async (_label, file, edit, what) => {
    const error = await applyEditsDetailed(file, [edit]).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(InvalidEditError);
    expect((error as Error).message).toContain(what);
    expect((error as Error).message).toContain("You can't change part of an array");
  });

  it('moves the whole range when the row is inserted above it, as Excel does', async () => {
    const out = await applyEditsDetailed(CSE, [row('insertRow', 2)]);
    const xml = await must(
      (await JSZip.loadAsync(out.buffer)).file('xl/worksheets/sheet1.xml'),
      'xl/worksheets/sheet1.xml',
    ).async('string');
    expect(xml).toContain('<f t="array" ref="B3:B5">A3:A5*2</f>');
  });
});

describe('a merge where one side deleted part of an array formula the other has', () => {
  // the draft, from a program that allowed it: row 2 deleted, the array's other cells left as values
  const draft = book(
    `<row r="1">${t('A1', 'Item')}</row>` +
      `<row r="2">${v('A2', 2)}${v('B2', 4)}</row>` +
      `<row r="3">${v('A3', 3)}${v('B3', 6)}</row>` +
      `<row r="4"><c r="D4"><f>SUM(B2:B3)</f><v>10</v></c></row>`,
  );
  // Main edits a cell elsewhere
  const main = book(
    `<row r="1">${t('A1', 'Item')}${t('C1', 'y')}</row>` +
      `<row r="2">${v('A2', 1)}<c r="B2"><f t="array" ref="B2:B4">A2:A4*2</f><v>2</v></c></row>` +
      `<row r="3">${v('A3', 2)}${v('B3', 4)}</row>` +
      `<row r="4">${v('A4', 3)}${v('B4', 6)}</row>` +
      `<row r="5"><c r="D5"><f>SUM(B2:B4)</f><v>12</v></c></row>`,
  );

  it('is a conflict whose one answer keeps the row, and the array is written whole', async () => {
    const [b, m, d] = await Promise.all([CSE, main, draft].map((file) => parseXlsx(file)));
    const open = xlsxEngine.merge(b, m, d, {});
    const conflict = open.conflicts.find((one) => one.kind === 'row-delete-edit');
    expect(conflict?.description).toContain('array formula at B2:B4');
    expect(conflict?.options.map((option) => option.key)).toEqual(['keep']);
    const merged = xlsxEngine.merge(b, m, d, { [must(conflict, 'a conflict').id]: 'keep' });
    const out = await merged.write({ base: CSE, main, branch: draft });
    const xml = await must(
      (await JSZip.loadAsync(out.buffer)).file('xl/worksheets/sheet1.xml'),
      'xl/worksheets/sheet1.xml',
    ).async('string');
    expect(xml).toContain('<f t="array" ref="B2:B4">A2:A4*2</f>');
    expect(merged.selfCheck(await parseXlsx(out.buffer)).residue).toEqual([]);
    expect(xml).toContain('SUM(B2:B4)');
  });
});
