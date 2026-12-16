/**
 * Which formulas of a stored version are marked not recalculated: the cells
 * its writer listed, and the marks it inherits from the versions it descends
 * from. A mark is cleared by evidence, never by default (the third review's
 * must-fix 1). An inherited mark is dropped when:
 *  - the file no longer asks to be recalculated on opening: the engine's
 *    writers set fullCalcOnLoad, and an application that recalculated and
 *    saved the file does not write it back, so its absence says something
 *    recalculated the file after the app wrote it;
 *  - the cell is gone, or its formula or stored value differs from the
 *    parent's: someone, or something, put another value there.
 * Cells are found by address. A copy saved by software other than Excel is
 * trusted for the values it stores.
 */
import {
  cellKey,
  type CellModel,
  type FileKind,
  parseA1,
  type WorkbookModel,
} from '../../../engine';
import { blobOf, readModelRef } from '../model-ref';
import { asWorkbook, type WorkContext } from './context';

/** The cell a ref such as "Rent!B1" or "'My Sheet'!C4" names, if the workbook has it. */
function cellAt(model: WorkbookModel, ref: string): CellModel | undefined {
  const bang = ref.lastIndexOf('!');
  if (bang < 1) return undefined;
  const quoted = ref.slice(0, bang);
  const name = /^'.*'$/.test(quoted) ? quoted.slice(1, -1).replaceAll("''", "'") : quoted;
  const sheet = model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
  if (!sheet) return undefined;
  try {
    const at = parseA1(ref.slice(bang + 1).replaceAll('$', ''));
    return sheet.cells[cellKey(at.r, at.c)];
  } catch {
    return undefined;
  }
}

/** Whether the file asks to be recalculated when it is opened (the engine's writers set it). */
const asksToRecalculate = (model: WorkbookModel): boolean => model.recalcOnOpen === true;

/**
 * The marks of the version stored as `blob`: `written` (what its writer
 * listed) and the marks of each parent (model refs, which carry them) that
 * the evidence does not clear. In the order first seen.
 */
export async function marksOf(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string; parents: string[]; written: string[] },
): Promise<string[]> {
  if (args.kind !== 'xlsx') return [...new Set(args.written)];
  return marksOfModel(
    ctx,
    () => ctx.models.model('xlsx', args.blob).then(asWorkbook),
    args.parents,
    args.written,
  );
}

/** The marks of a workbook not stored (`child`), worked out as `marksOf` works them out. */
export async function marksOfModel(
  ctx: WorkContext,
  childOf: () => Promise<WorkbookModel>,
  parents: string[],
  written: string[],
): Promise<string[]> {
  const out = new Set(written);
  const inherited = parents.map((ref) => ({ ref, marks: readModelRef(ref).notRecalculated }));
  if (!inherited.some((p) => p.marks.length)) return [...out];
  const child = await childOf();
  if (!asksToRecalculate(child)) return [...out];
  for (const { ref, marks } of inherited) {
    if (!marks.length) continue;
    // the parent as stored, without marks: its cells hold what the file held
    const parent = asWorkbook(await ctx.models.model('xlsx', blobOf(ref)));
    for (const mark of marks) {
      const was = cellAt(parent, mark);
      const now = cellAt(child, mark);
      if (!was || !now || !now.formula) continue;
      if (now.formula !== was.formula) continue;
      if (JSON.stringify(now.value) !== JSON.stringify(was.value)) continue;
      out.add(mark);
    }
  }
  return [...out];
}
