/** Checks for workbooks: new formula errors, formulas typed over, balance checks. */
import { plural } from '../common/text';
import { toA1 } from '../xlsx/a1';
import type { SheetDiff, WorkbookDiff } from '../xlsx/diff';
import { rowLabel } from '../xlsx/labels';
import { cellKey, type CellModel, type SheetModel, type WorkbookModel } from '../xlsx/types';
import { isError, numericValue } from '../xlsx/values';
import type { CheckDefinition, CheckFinding } from './types';

type XlsxCheck = CheckDefinition<WorkbookModel, WorkbookDiff>;

/** A balance check passes within half a cent, so rounding in the last decimal is not a failure. */
const BALANCE_TOLERANCE = 0.005;

/** new row or column number -> old one, for the rows or columns both versions have */
function newToOld(entries: SheetDiff['rows'] | undefined): Map<number, number> {
  const out = new Map<number, number>();
  for (const entry of entries ?? []) if (entry.new && entry.old) out.set(entry.new, entry.old);
  return out;
}

function findingAt(sheet: SheetModel, cell: CellModel, message: string): CheckFinding {
  const addr = toA1(cell.r, cell.c);
  return { location: `${sheet.name}!${addr}`, sheet: sheet.name, addr, message };
}

const newFormulaErrors: XlsxCheck = {
  key: 'xlsx.formula-errors',
  name: 'No new formula errors',
  description:
    'Fails if this version introduces cells showing #REF!, #DIV/0!, #VALUE!, #NAME? or #N/A that were fine before.',
  kinds: ['xlsx'],
  run({ base, head, diff }) {
    const findings: CheckFinding[] = [];
    for (const sheet of head.sheets) {
      const sheetDiff = diff.sheets.find((candidate) => candidate.newName === sheet.name);
      const baseSheet = sheetDiff?.oldName
        ? base.sheets.find((candidate) => candidate.name === sheetDiff.oldName)
        : undefined;
      const oldRow = newToOld(sheetDiff?.rows);
      const oldCol = newToOld(sheetDiff?.cols);
      for (const cell of Object.values(sheet.cells)) {
        if (!cell.formula || !isError(cell.value)) continue;
        const row = oldRow.get(cell.r);
        const col = oldCol.get(cell.c);
        const before = baseSheet && row && col ? baseSheet.cells[cellKey(row, col)] : undefined;
        // the same error was there before: not new
        if (before && isError(before.value) && before.value.error === cell.value.error) continue;
        const label = rowLabel(sheet, cell.r, cell.c) ?? toA1(cell.r, cell.c);
        findings.push(findingAt(sheet, cell, `${cell.value.error} in ${label} (=${cell.formula})`));
      }
    }
    if (!findings.length)
      return {
        status: 'passed',
        summary: 'No new #REF!, #DIV/0! or other formula errors',
        findings,
      };
    return {
      status: 'failed',
      summary: `${plural(findings.length, 'new formula error')} introduced`,
      findings,
    };
  },
};

const hardcodedOverwrites: XlsxCheck = {
  key: 'xlsx.hardcoded',
  name: 'No formulas replaced by typed numbers',
  description:
    'Fails if a cell that used to contain a formula now contains a typed-in constant (a classic modelling error).',
  kinds: ['xlsx'],
  run({ diff }) {
    const findings: CheckFinding[] = [];
    for (const sheet of diff.sheets) {
      for (const change of sheet.changes) {
        if (!change.hardcoded) continue;
        findings.push({
          location: `${sheet.newName}!${change.newAddr}`,
          sheet: sheet.newName,
          addr: change.newAddr,
          message: `${change.label ?? change.newAddr}: formula =${change.before?.formula} was replaced by ${change.after?.text}`,
        });
      }
    }
    if (!findings.length)
      return { status: 'passed', summary: 'Every formula is still a formula', findings };
    return {
      status: 'failed',
      summary: `${plural(findings.length, 'formula')} overwritten with a typed value`,
      findings,
    };
  },
};

const balanceChecks: XlsxCheck = {
  key: 'xlsx.balance',
  name: 'Balance checks equal zero',
  description:
    'Every numeric formula on a row labelled “… check” must evaluate to zero (within half a cent).',
  kinds: ['xlsx'],
  run({ head }) {
    const findings: CheckFinding[] = [];
    let checked = 0;
    for (const sheet of head.sheets) {
      for (const cell of Object.values(sheet.cells)) {
        if (!cell.formula) continue;
        const label = rowLabel(sheet, cell.r, cell.c);
        if (!label || !/\bcheck\b/i.test(label)) continue;
        const value = numericValue(cell.value);
        if (value === null) continue;
        checked++;
        if (Math.abs(value) > BALANCE_TOLERANCE)
          findings.push(findingAt(sheet, cell, `${label} is ${cell.text ?? value}, expected 0`));
      }
    }
    if (!checked) return { status: 'neutral', summary: 'No rows labelled “check” found', findings };
    if (!findings.length)
      return {
        status: 'passed',
        summary: `${plural(checked, 'balance check')} all equal zero`,
        findings,
      };
    return {
      status: 'failed',
      summary: `${plural(findings.length, 'balance check')} not zero`,
      findings,
    };
  },
};

export const xlsxChecks: XlsxCheck[] = [newFormulaErrors, hardcodedOverwrites, balanceChecks];
