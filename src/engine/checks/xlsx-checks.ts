/**
 * Checks for workbooks: new formula errors, formulas typed over, balance checks.
 *
 * The checks that read formula values (errors, balances) do not run on a
 * workbook whose formulas the engine does not recalculate (recalc.ts): the
 * values a merge or an edit wrote there were not recalculated, so a pass or
 * a failure would be a guess. Formulas typed over are seen in the formulas,
 * and that check always runs.
 */
import { plural } from '../common/text';
import { toA1 } from '../xlsx/a1';
import type { SheetDiff, WorkbookDiff } from '../xlsx/diff';
import { rowLabel } from '../xlsx/labels';
import { cellKey, type CellModel, type SheetModel, type WorkbookModel } from '../xlsx/types';
import {
  RECALC_SKIPPED,
  RECALC_TOO_MUCH_TEXT,
  notRecalculatedNotice,
  recalcNotice,
  staleCells,
} from '../xlsx/recalc';
import { listText, lostParts } from '../xlsx/parts';
import { isError, numericValue } from '../xlsx/values';
import type { CheckDefinition, CheckFinding, CheckOutcome } from './types';

type XlsxCheck = CheckDefinition<WorkbookModel, WorkbookDiff>;

/** A balance check passes within half a cent, so rounding in the last decimal is not a failure. */
const BALANCE_TOLERANCE = 0.005;

/** new row or column number -> old one, for the rows or columns both versions have */
function newToOld(entries: SheetDiff['rows'] | undefined): Map<number, number> {
  const out = new Map<number, number>();
  for (const entry of entries ?? []) if (entry.new && entry.old) out.set(entry.new, entry.old);
  return out;
}

/** Why a value check did not run, by the notice recalc.ts gives. */
const NOT_RUN: Record<string, string> = {
  [RECALC_SKIPPED]:
    'This check did not run, so it has not passed: the workbook’s formulas reach more cells than the engine recalculates, so the values it would check may be out of date; check them in Excel',
  [RECALC_TOO_MUCH_TEXT]:
    'This check did not run, so it has not passed: the workbook’s formulas hold more text than the engine recalculates, so the values it would check may be out of date; check them in Excel',
};

/** Said when the notice is RECALC_FAILED, or one this file does not know. */
const NOT_RECALCULATED =
  'This check did not run, so it has not passed: the engine could not recalculate the workbook’s formulas, so the values it would check may be out of date; check them in Excel';

/** The outcome of a value check on workbooks whose formulas the engine does not recalculate, or null when it runs. */
function notRun(...models: WorkbookModel[]): CheckOutcome | null {
  const notice = models.map((model) => recalcNotice(model)).find((found) => found !== null);
  if (!notice) {
    // formulas a change may feed that the engine could not recalculate: their values may be out of date
    const stale = models.flatMap(staleCells);
    if (!stale.length) return null;
    return {
      status: 'not-run',
      summary: `This check did not run, so it has not passed: ${notRecalculatedNotice(stale)} Check them in Excel`,
      findings: [],
    };
  }
  return { status: 'not-run', summary: NOT_RUN[notice] ?? NOT_RECALCULATED, findings: [] };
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
    // a new error is judged against the values before, too
    const skipped = notRun(head, base);
    if (skipped) return skipped;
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
    const skipped = notRun(head);
    if (skipped) return skipped;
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

/**
 * What a writer dropped: the charts, pivot tables, pictures, comments, macros
 * and the like the version before has and this one has fewer of. The cell
 * model cannot show them, so without this a rebuild that lost one would pass
 * every other check.
 */
const nothingLost: XlsxCheck = {
  key: 'xlsx.nothing-lost',
  name: 'Nothing is lost in writing',
  description:
    'Fails if this version has fewer charts, pivot tables, pictures, comments, tables, macros or embedded objects than the version before, or, on a sheet, fewer hyperlinks, print headers and footers, form controls, protected ranges, sparklines or extended conditional formats and data validation.',
  kinds: ['xlsx'],
  run({ base, head }) {
    if (!base.parts || !head.parts)
      return {
        status: 'not-run',
        summary:
          'This check did not run, so it has not passed: what one version holds beyond its cells is not known.',
        findings: [],
      };
    const lost = lostParts(base.parts, head.parts);
    const unmerged = head.unmerged ?? [];
    if (unmerged.length)
      return {
        status: 'failed',
        summary: `The merge kept one side’s version of ${unmerged.length === 1 ? 'something' : `${unmerged.length} things`} outside the cells that both sides changed, or could not carry the draft’s change${lost.length ? `, and this version does not have ${listText(lost)} that the version before has` : ''}.`,
        findings: [
          ...unmerged.map((message) => ({ location: 'Workbook', message })),
          ...lost.map((what) => ({ location: 'Workbook', message: `${what} fewer than before` })),
        ],
      };
    if (!lost.length)
      return {
        status: 'passed',
        // what it counts, no more: settings and formats are the self-check's (its notCarried)
        summary:
          'None of the charts, pivot tables, pictures, comments, tables, macros or embedded objects the version before has is missing.',
        findings: [],
      };
    return {
      status: 'failed',
      summary: `This version does not have ${listText(lost)} that the version before has. If nobody removed them on purpose, a writer dropped them: check the file in Excel.`,
      findings: lost.map((what) => ({
        location: 'Workbook',
        message: `${what} fewer than before`,
      })),
    };
  },
};

export const xlsxChecks: XlsxCheck[] = [
  newFormulaErrors,
  hardcodedOverwrites,
  balanceChecks,
  nothingLost,
];
