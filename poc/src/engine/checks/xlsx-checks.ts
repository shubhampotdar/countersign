import type { CheckDefinition, CheckFinding } from './types';
import type { WorkbookModel } from '../xlsx/types';
import type { WorkbookDiff } from '../xlsx/diff';
import { rowLabel } from '../xlsx/diff';
import { toA1 } from '../xlsx/a1';
import { cellKey } from '../xlsx/types';
import { isError, numericValue } from '../xlsx/values';

type XlsxCheck = CheckDefinition<WorkbookModel, WorkbookDiff>;

const plural = (n: number, w: string) => `${n} ${w}${n === 1 ? '' : 's'}`;

export const newFormulaErrors: XlsxCheck = {
  key: 'xlsx.formula-errors',
  name: 'No new formula errors',
  description: 'Fails if this version introduces cells showing #REF!, #DIV/0!, #VALUE!, #NAME? or #N/A that were fine before.',
  kinds: ['xlsx'],
  run({ base, head, diff }) {
    const findings: CheckFinding[] = [];
    for (const s of head.sheets) {
      const sd = diff.sheets.find((x) => x.newName === s.name);
      const baseSheet = sd?.oldName ? base.sheets.find((x) => x.name === sd.oldName) : undefined;
      const rowMap = new Map<number, number>(), colMap = new Map<number, number>();
      sd?.rows.forEach((e) => { if (e.new && e.old) rowMap.set(e.new, e.old); });
      sd?.cols.forEach((e) => { if (e.new && e.old) colMap.set(e.new, e.old); });
      for (const cell of Object.values(s.cells)) {
        if (!cell.formula || !isError(cell.value)) continue;
        const or = rowMap.get(cell.r), oc = colMap.get(cell.c);
        const before = baseSheet && or && oc ? baseSheet.cells[cellKey(or, oc)] : undefined;
        if (before && isError(before.value) && before.value.error === cell.value.error) continue;
        const addr = toA1(cell.r, cell.c);
        findings.push({
          location: `${s.name}!${addr}`, sheet: s.name, addr,
          message: `${cell.value.error} in ${rowLabel(s, cell.r, cell.c) ?? addr} (=${cell.formula})`,
        });
      }
    }
    return findings.length
      ? { status: 'failed', summary: `${plural(findings.length, 'new formula error')} introduced`, findings }
      : { status: 'passed', summary: 'No new #REF!, #DIV/0! or other formula errors', findings };
  },
};

export const hardcodedOverwrites: XlsxCheck = {
  key: 'xlsx.hardcoded',
  name: 'No formulas replaced by typed numbers',
  description: 'Fails if a cell that used to contain a formula now contains a typed-in constant (a classic modelling error).',
  kinds: ['xlsx'],
  run({ diff }) {
    const findings: CheckFinding[] = [];
    for (const s of diff.sheets) {
      for (const c of s.changes) {
        if (!c.hardcoded) continue;
        findings.push({
          location: `${s.newName}!${c.newAddr}`, sheet: s.newName, addr: c.newAddr,
          message: `${c.label ?? c.newAddr}: formula =${c.before?.formula} was replaced by ${c.after?.text}`,
        });
      }
    }
    return findings.length
      ? { status: 'failed', summary: `${plural(findings.length, 'formula')} overwritten with a typed value`, findings }
      : { status: 'passed', summary: 'Every formula is still a formula', findings };
  },
};

export const balanceChecks: XlsxCheck = {
  key: 'xlsx.balance',
  name: 'Balance checks equal zero',
  description: 'Every numeric formula on a row labelled “… check” must evaluate to zero (within half a cent).',
  kinds: ['xlsx'],
  run({ head }) {
    const findings: CheckFinding[] = [];
    let checked = 0;
    for (const s of head.sheets) {
      for (const cell of Object.values(s.cells)) {
        if (!cell.formula) continue;
        const label = rowLabel(s, cell.r, cell.c);
        if (!label || !/\bcheck\b/i.test(label)) continue;
        const n = numericValue(cell.value);
        if (n === null) continue;
        checked++;
        if (Math.abs(n) > 0.005) {
          const addr = toA1(cell.r, cell.c);
          findings.push({ location: `${s.name}!${addr}`, sheet: s.name, addr, message: `${label} is ${cell.text ?? n}, expected 0` });
        }
      }
    }
    if (!checked) return { status: 'neutral', summary: 'No rows labelled “check” found', findings };
    return findings.length
      ? { status: 'failed', summary: `${plural(findings.length, 'balance check')} not zero`, findings }
      : { status: 'passed', summary: `${plural(checked, 'balance check')} all equal zero`, findings };
  },
};

export const xlsxChecks: XlsxCheck[] = [newFormulaErrors, hardcodedOverwrites, balanceChecks];
