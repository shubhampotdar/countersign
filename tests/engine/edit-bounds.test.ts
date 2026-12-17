/**
 * Edits from the browser or the API name rows, cells and paragraphs; an edit
 * that names one outside the sheet or the document is refused, with a typed
 * error naming the edit, before anything is allocated for it.
 */
import { describe, expect, it } from 'vitest';
import { buildWordDocument } from '../../scripts/lib/word';
import { InvalidEditError } from '../../src/engine/common/errors';
import { applyParagraphEdits, type ParagraphEdit } from '../../src/engine/docx/write';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { cellKey } from '../../src/engine/xlsx/types';
import { applyEdits, type CellEdit } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/** Far below what allocating a row per edit up to the requested one would take. */
const QUICKLY_MS = 1000;

const workbook = (): Promise<Buffer> =>
  makeXlsx({ Assumptions: [['Rate', 0.05]], Model: [['Value', '=Assumptions!B1*100']] });

async function refusedEdit(apply: () => Promise<unknown>): Promise<InvalidEditError> {
  const started = cpuStart();
  let caught: unknown;
  try {
    await apply();
  } catch (error) {
    caught = error;
  }
  expect(caught).toBeInstanceOf(InvalidEditError);
  expect(cpuMsSince(started)).toBeLessThan(QUICKLY_MS);
  return caught as InvalidEditError;
}

describe('workbook edits outside the sheet', () => {
  const outside: Array<[CellEdit, RegExp]> = [
    [
      { kind: 'set', sheet: 'Assumptions', addr: 'A1048577', input: '1' },
      /^Cannot set Assumptions!A1048577: /,
    ],
    [
      { kind: 'set', sheet: 'Assumptions', addr: 'A99999999999999999', input: '1' },
      /row 99,999,999,999,999,999 is past the last row of a sheet, 1,048,576/,
    ],
    [
      { kind: 'set', sheet: 'Assumptions', addr: 'XFE1', input: '1' },
      /past the last column of a sheet, XFD/,
    ],
    [
      { kind: 'deleteRow', sheet: 'Assumptions', row: 50_000_000 },
      /^Cannot delete row 50,000,000 of Assumptions: /,
    ],
    [{ kind: 'deleteRow', sheet: 'Assumptions', row: 1_048_577 }, /past the last row of a sheet/],
    [{ kind: 'insertRow', sheet: 'Assumptions', row: 0 }, /^Cannot insert row 0 /],
    [{ kind: 'insertRow', sheet: 'Assumptions', row: 2.5 }, /not a whole number/],
    [
      { kind: 'set', sheet: 'Assumptions', addr: 'Rate', input: '1' },
      /“Rate” is not a cell address/,
    ],
    [
      { kind: 'set', sheet: 'Nowhere', addr: 'A1', input: '1' },
      /there is no sheet named “Nowhere”/,
    ],
  ];
  it.each(outside)('refuses %j', async (edit, message) => {
    const file = await workbook();
    const error = await refusedEdit(() => applyEdits(file, [edit]));
    expect(error.message).toMatch(message);
  });

  it('still applies edits at the last row and column', async () => {
    const file = await workbook();
    await expect(
      applyEdits(file, [{ kind: 'set', sheet: 'Assumptions', addr: 'XFD1048576', input: '1' }]),
    ).resolves.toBeInstanceOf(Buffer);
  });
});

const document = (): Promise<Buffer> =>
  buildWordDocument(
    [
      ['h', '1. Term'],
      ['p', 'The term is five years.'],
    ],
    { creator: 'Tests', title: 'Lease' },
  );

describe('document edits outside the document', () => {
  const outside: Array<[ParagraphEdit, RegExp]> = [
    [
      { index: 1e15, text: 'x' },
      /^Cannot change paragraph 1,000,000,000,000,001: the document has 2 paragraphs\.$/,
    ],
    [{ index: -1, text: 'x', op: 'delete' }, /^Cannot delete paragraph 0: /],
    [{ index: 0.5, text: 'x', op: 'insertAfter' }, /^Cannot insert after paragraph 1\.5: /],
  ];
  it.each(outside)('refuses %j', async (edit, message) => {
    const file = await document();
    const error = await refusedEdit(() => applyParagraphEdits(file, [edit]));
    expect(error.message).toMatch(message);
  });
});

describe('recalculation of long sheets', () => {
  it('recalculates a sheet longer than HyperFormula’s default of 40,000 rows', async () => {
    // a number in every row, so the sheet is 40,001 rows long throughout; the one formula
    // read is in the last row, past HyperFormula's default
    const rows: (string | number)[][] = [['Amount', 'Doubled']];
    for (let r = 2; r <= 40_000; r++) rows.push([r]);
    rows.push([40_001, '=A40001*2']);
    const file = await makeXlsx({ Data: rows });
    const edited = await applyEdits(file, [
      { kind: 'set', sheet: 'Data', addr: 'A40001', input: '1' },
    ]);
    const sheet = (await parseXlsx(edited)).sheets[0];
    expect(sheet.cells[cellKey(40_001, 2)].value).toBe(2);
  });
});
