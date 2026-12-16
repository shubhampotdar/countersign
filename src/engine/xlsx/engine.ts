/** The workbook engine: Excel files (.xlsx) behind the common FileEngine contract. */
import { xlsxChecks } from '../checks/xlsx-checks';
import { lastPair } from '../common/last-pair';
import { checkMergeBudget, limitsOf } from '../common/limits';
import type { FileEngine } from '../types';
import { toA1 } from './a1';
import { findInteractions } from './deps';
import { buildDiffContext, diffWorkbooks } from './diff';
import { mergeWorkbooks } from './merge';
import { parseXlsx } from './parse';
import { oneAtATime } from '../common/one-at-a-time';
import { selfCheckXlsx } from './selfcheck';
import type { WorkbookModel } from './types';
import { writeXlsxTiered } from './write';

/** How each sheet's rows and columns moved between two versions, kept for the next anchor on the same pair. */
const transformsOf = lastPair(
  (from: WorkbookModel, to: WorkbookModel) => buildDiffContext(from, to).transforms,
);

export const xlsxEngine: FileEngine<'xlsx'> = {
  kind: 'xlsx',
  label: 'Excel workbook',
  mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  parse: parseXlsx,
  diff: (a, b) => diffWorkbooks(a, b),
  merge(base, main, branch, resolutions, mergeOptions) {
    // a merge too large to finish within the bar is refused before any work
    checkMergeBudget([base, main, branch], limitsOf(mergeOptions));
    const result = mergeWorkbooks(base, main, branch, resolutions);
    return {
      model: result.model,
      conflicts: result.conflicts,
      unresolved: result.unresolved,
      stats: result.stats,
      write: (sources, options) =>
        oneAtATime(async () => {
          const written = await writeXlsxTiered(
            result.model,
            result.plan,
            sources,
            limitsOf(options),
            main,
            undefined,
            branch,
          );
          // the file holds the values the merge holds: say when they were not recalculated
          return result.notices
            ? { ...written, notices: [...written.notices, ...result.notices] }
            : written;
        }),
      selfCheck: (written) =>
        // where a decided reading of rows rewrote the versions, they are what the merge read
        selfCheckXlsx(
          base,
          result.inputs?.main ?? main,
          result.inputs?.branch ?? branch,
          written,
          result.conflicts,
          {
            baseToMain: result.diffMain,
            baseToDraft: result.diffBranch,
            contexts: result.contexts,
            plan: result.plan,
            rowsDeleted: result.rowsDeleted,
            rowsDropped: result.rowsDropped,
            rowsKept: result.rowsKept,
          },
        ),
      interactions: () => findInteractions(result.model, result.changedBy),
      // the interactions are found from the areas formulas read, which no budget stops
      interactionsSkipped: undefined,
      changedBy: result.changedBy,
      ...(result.notices ? { notices: result.notices } : {}),
    };
  },
  checks: xlsxChecks,
  mapAnchor(from, to, anchor) {
    if (!anchor.sheet || !anchor.r || !anchor.c) return anchor;
    const transform = transformsOf(from, to).get(anchor.sheet.toLowerCase());
    if (!transform?.newName) return null;
    const r = transform.rows.get(anchor.r);
    const c = transform.cols.get(anchor.c);
    if (!r || !c) return null;
    return { ...anchor, sheet: transform.newName, r, c, addr: toA1(r, c) };
  },
};
