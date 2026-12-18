/**
 * What the twenty-second review could not reach:
 * - a data validation, a conditional format and a defined name over records
 *   one side sorts while the other adds a record inside them: each follows
 *   the records, and the self-check passes;
 * - the self-check holds defined names: a written file whose name reaches
 *   fewer records than the merge gave it fails it;
 * - COUNTIF with a number for its criterion over text that looks like a
 *   date: the one form every locale reads (2023-03-15) is counted as that
 *   date, and a form read by the computer's settings (15/03/2023) is marked.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Rec = [name: string, qty: number, price: number];
const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

/** Records under a header, with a validation on Qty, a format on Price and a name over Price, all to the last record. */
function book(records: Rec[]): Buffer {
  const last = records.length + 1;
  const rows = [
    `<row r="1">${text('A1', 'Name')}${text('B1', 'Qty')}${text('C1', 'Price')}</row>`,
    ...records.map(
      ([name, qty, price], k) =>
        `<row r="${k + 2}">${text(`A${k + 2}`, name)}<c r="B${k + 2}"><v>${qty}</v></c><c r="C${k + 2}"><v>${price}</v></c></row>`,
    ),
  ];
  return buildZip(
    oneSheet(
      `<sheetData>${rows.join('')}</sheetData>` +
        `<conditionalFormatting sqref="C2:C${last}"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>100</formula></cfRule></conditionalFormatting>` +
        `<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="B2:B${last}"><formula1>0</formula1></dataValidation></dataValidations>`,
      `<definedNames><definedName name="Prices">S1!$C$2:$C$${last}</definedName></definedNames>`,
    ),
  );
}

const BASE: Rec[] = [
  ['Anvil', 5, 120],
  ['Bolt', 40, 2],
  ['Clamp', 12, 30],
  ['Drill', 3, 250],
  ['Epoxy', 20, 9],
];
// the draft sorts by quantity, largest first
const SORTED = BASE.toSorted((x, y) => y[1] - x[1]);
// Main adds a record inside them (row 4), each item reaching it, as Excel stretches them
const ADDED: Rec[] = [...BASE.slice(0, 2), ['Bracket', 7, 15], ...BASE.slice(2)];

async function mergedOf(base: Buffer, main: Buffer, draft: Buffer) {
  const result = xlsxEngine.merge(
    await parseXlsx(base),
    await parseXlsx(main),
    await parseXlsx(draft),
    {},
  );
  const out = await result.write({ base, main, branch: draft });
  const model = await parseXlsx(out.buffer);
  return { result, model };
}

describe('a validation, a format and a name over records one side sorts and the other adds to', () => {
  it('each reaches every record, nothing is asked, and the self-check passes', async () => {
    const { result, model } = await mergedOf(book(BASE), book(ADDED), book(SORTED));
    expect(result.unresolved.map((one) => one.description)).toEqual([]);
    const sheet = model.sheets[0];
    const names = new Set<string>();
    for (let r = 2; r <= 7; r++) names.add(String(sheet.cells[`${r}:1`]?.value));
    expect([...names].toSorted()).toEqual(['Anvil', 'Bolt', 'Bracket', 'Clamp', 'Drill', 'Epoxy']);
    expect(sheet.cells['8:1']).toBeUndefined();
    expect(sheet.validations?.map((one) => one.ref)).toEqual(['B2:B7']);
    expect(sheet.conditionalFormats?.map((one) => one.ref)).toEqual(['C2:C7']);
    expect(model.names?.find((one) => one.name === 'Prices')?.formula).toBe('S1!$C$2:$C$7');
    expect(result.selfCheck(model).ok).toBe(true);
  });

  it('the self-check holds the name: one written to reach fewer records fails it', async () => {
    const { result, model } = await mergedOf(book(BASE), book(ADDED), book(SORTED));
    const tampered = {
      ...model,
      names: (model.names ?? []).map((one) =>
        one.name === 'Prices' ? { ...one, formula: 'S1!$C$2:$C$6' } : one,
      ),
    };
    const check = result.selfCheck(tampered);
    expect(check.ok).toBe(false);
    expect(JSON.stringify(check)).toContain('Prices');
  });
});

/** A1:A2 the texts, B1 a date's serial, C1 =COUNTIF(A1:A2,B1); the edit sets B1. */
function dated(a1: string, a2: string): Buffer {
  return buildZip(
    oneSheet(
      `<sheetData><row r="1">${text('A1', a1)}<c r="B1"><v>1</v></c><c r="C1"><f>COUNTIF(A1:A2,B1)</f><v>0</v></c></row>` +
        `<row r="2">${text('A2', a2)}</row></sheetData>`,
    ),
  );
}
const at = async (buffer: Buffer) => {
  const out = await applyEditsDetailed(buffer, [
    { kind: 'set', sheet: 'S1', addr: 'B1', input: '45000' },
  ]);
  const model = await parseXlsx(out.buffer);
  return { count: model.sheets[0].cells['1:3']?.value, marked: out.notRecalculated ?? [] };
};

describe('COUNTIF with a number for its criterion, over text that looks like a date', () => {
  it('2023-03-15, read alike everywhere, is that date: counted, unmarked', async () => {
    // 45000 is 15 March 2023
    expect(await at(dated('2023-03-15', 'other'))).toEqual({ count: 1, marked: [] });
  });

  it('15/03/2023, read by the computer’s settings, is marked', async () => {
    const { marked } = await at(dated('15/03/2023', 'other'));
    expect(marked).toEqual(["'S1'!C1"]);
  });
});
