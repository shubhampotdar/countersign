/**
 * Reading a file: the costliest files of `limits.ts`, the mixes built to
 * cost the most, read by the workbook or the document reader.
 */
import { parseDocx } from '../../../src/engine/docx/parse';
import { parseXlsx } from '../../../src/engine/xlsx/parse';
import { CASES as FILES } from '../limits';
import { operationCase, type OperationCases } from './types';

const WORST = [
  'worst-workbook-rows',
  'worst-workbook-formulas',
  'worst-workbook-cells',
  'worst-document',
];

export const CASES: OperationCases = Object.fromEntries(
  WORST.map((name) => {
    const file = FILES[name];
    if (!file) throw new Error(`No file ${name} in limits.ts`);
    return [
      `read-${name}`,
      operationCase({
        operation: file.kind === 'xlsx' ? 'parseXlsx' : 'parseDocx',
        what: file.what,
        prepare: async () => file.build(),
        run: (buffer: Buffer) => (file.kind === 'xlsx' ? parseXlsx(buffer) : parseDocx(buffer)),
      }),
    ];
  }),
);
