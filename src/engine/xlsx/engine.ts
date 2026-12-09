/** The workbook engine: Excel files (.xlsx) behind the common FileEngine contract. */
import { xlsxChecks } from '../checks/xlsx-checks';
import { limitsOf } from '../common/limits';
import type { FileEngine } from '../types';
import { toA1 } from './a1';
import { findInteractions } from './deps';
import { buildDiffContext, diffWorkbooks } from './diff';
import { mergeWorkbooks } from './merge';
import { parseXlsx } from './parse';
import { selfCheckXlsx } from './selfcheck';
import { writeXlsxTiered } from './write';

export const xlsxEngine: FileEngine<'xlsx'> = {
  kind: 'xlsx',
  label: 'Excel workbook',
  mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  parse: parseXlsx,
  diff: (a, b) => diffWorkbooks(a, b),
  merge(base, main, branch, resolutions) {
    const result = mergeWorkbooks(base, main, branch, resolutions);
    return {
      model: result.model,
      conflicts: result.conflicts,
      unresolved: result.unresolved,
      stats: result.stats,
      write: (sources, options) =>
        writeXlsxTiered(result.model, result.plan, sources, limitsOf(options), main),
      selfCheck: (written) => selfCheckXlsx(base, main, branch, written, result.conflicts),
      interactions: () => findInteractions(result.model, result.changedBy),
      changedBy: result.changedBy,
    };
  },
  checks: xlsxChecks,
  mapAnchor(from, to, anchor) {
    if (!anchor.sheet || !anchor.r || !anchor.c) return anchor;
    const transform = buildDiffContext(from, to).transforms.get(anchor.sheet.toLowerCase());
    if (!transform?.newName) return null;
    const r = transform.rows.get(anchor.r);
    const c = transform.cols.get(anchor.c);
    if (!r || !c) return null;
    return { ...anchor, sheet: transform.newName, r, c, addr: toA1(r, c) };
  },
};
