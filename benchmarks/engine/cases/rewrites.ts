/**
 * Writing a workbook out again: the costliest workbooks of `limits.ts` with
 * one cell typed (`applyEdits`, which recalculates every formula and writes
 * each value that changed) and recalculated (`recalcXlsx`). These mixes cost
 * the most to read, and every formula cell in them is rewritten.
 */
import { applyEdits, recalcXlsx } from '../../../src/engine/xlsx/write';
import { CASES as FILES } from '../limits';
import { operationCase, type OperationCases } from './types';

const WORST = ['worst-workbook-rows', 'worst-workbook-formulas', 'worst-workbook-cells'];

function fileOf(name: string): (typeof FILES)[string] {
  const file = FILES[name];
  if (!file) throw new Error(`No file ${name} in limits.ts`);
  return file;
}

export const CASES: OperationCases = Object.fromEntries(
  WORST.flatMap((name) => {
    const file = fileOf(name);
    return [
      [
        `applyEdits-${name}`,
        operationCase({
          operation: 'applyEdits',
          what: `${file.what}; a number typed in S1!A1`,
          prepare: async () => file.build(),
          run: (buffer: Buffer) =>
            applyEdits(buffer, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '42' }]),
        }),
      ],
      [
        `recalcXlsx-${name}`,
        operationCase({
          operation: 'recalcXlsx',
          what: file.what,
          prepare: async () => file.build(),
          run: (buffer: Buffer) => recalcXlsx(buffer),
        }),
      ],
    ];
  }),
);
