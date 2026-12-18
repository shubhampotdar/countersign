/** The workbook engine: Excel files (.xlsx) behind the common FileEngine contract. */
import { xlsxChecks } from '../checks/xlsx-checks';
import { lastPair } from '../common/last-pair';
import { checkMergeBudget, limitsOf, type ReadOptions } from '../common/limits';
import type { FileEngine } from '../types';
import { toA1 } from './a1';
import { findInteractions } from './deps';
import { buildDiffContext, diffWorkbooks } from './diff';
import { mergeWorkbooks } from './merge';
import { parseXlsx } from './parse';
import { oneAtATime } from '../common/one-at-a-time';
import { WrittenVerdicts, type WrittenVerdict } from '../common/written-faults';
import { selfCheckXlsx } from './selfcheck';
import type { WorkbookModel } from './types';
import { writeXlsxTiered } from './write';

/**
 * The file a merge wrote, read back, with the merge's verdict on it: what it
 * could not merge and what Excel would repair, for the self-check and the
 * merge-time checks that read the same model ("Nothing is lost in writing").
 * Set on the model itself, so a caller holding it sees what this merge found;
 * a file it did not write, or wrote clean, holds none.
 */
function withVerdict(model: WorkbookModel, verdict: WrittenVerdict): WorkbookModel {
  delete model.unmerged;
  delete model.faults;
  delete model.wayThrough;
  if (verdict.unmerged.length) model.unmerged = [...verdict.unmerged];
  if (verdict.faults.length) model.faults = [...verdict.faults];
  if (verdict.faults.length && verdict.wayThrough) model.wayThrough = verdict.wayThrough;
  return model;
}

/** How each sheet's rows and columns moved between two versions, kept for the next anchor on the same pair. */
const transformsOf = lastPair(
  (from: WorkbookModel, to: WorkbookModel) => buildDiffContext(from, to).transforms,
);

export const xlsxEngine: FileEngine<'xlsx'> = {
  kind: 'xlsx',
  label: 'Excel workbook',
  mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  parse: parseXlsx,
  // `options.rowKeys`: the columns rows are matched by (E5); an addition the shared interface may not list yet
  diff: (a, b, options?: ReadOptions) =>
    diffWorkbooks(a, b, undefined, { rowKeys: options?.rowKeys }),
  merge(base, main, branch, resolutions, mergeOptions) {
    // a merge too large to finish within the bar is refused before any work
    checkMergeBudget([base, main, branch], limitsOf(mergeOptions));
    const result = mergeWorkbooks(base, main, branch, resolutions, {
      rowKeys: mergeOptions?.rowKeys,
    });
    // this merge's verdicts on the files it writes: its own, never another merge's
    const verdicts = new WrittenVerdicts();
    return {
      model: result.model,
      conflicts: result.conflicts,
      unresolved: result.unresolved,
      stats: result.stats,
      write: (sources, options) =>
        oneAtATime(async () => {
          const found: WrittenVerdict = { unmerged: [], faults: [] };
          const written = await writeXlsxTiered(
            result.model,
            result.plan,
            sources,
            limitsOf(options),
            main,
            undefined,
            branch,
            found,
          );
          verdicts.record(written.buffer, found);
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
          withVerdict(written, verdicts.of(written)),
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
