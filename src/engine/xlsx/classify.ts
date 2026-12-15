/**
 * What kind of change one cell went through, comparing the old cell with the
 * new cell at the aligned position: a typed input, a formula (rewritten,
 * added, or typed over with a number), a recalculated value only (the effect
 * of a change elsewhere), or formatting only.
 */
import { onlyMoved, type SheetTransform } from './formula';
import { callsVolatile, FormulaReader } from './reads';
import { isEmptyCell, type CellModel, type CellValue, type WorkbookModel } from './types';
import { displayFormula } from './stored-form';
import { formatValue, sameComputed, sameConstant } from './values';
import { sameRuns } from './rich-text';

export type ChangeType = 'input' | 'formula' | 'recalc' | 'format';

/** Order of change types listed at the same cell: what someone did first, effects last. */
export const CHANGE_TYPE_ORDER: Record<ChangeType, number> = {
  input: 0,
  formula: 1,
  format: 2,
  recalc: 3,
};

export interface CellSnapshot {
  formula?: string;
  value: CellValue;
  text: string;
  numFmt?: string;
}

export interface CellChange {
  type: ChangeType;
  oldR: number;
  oldC: number;
  newR: number;
  newC: number;
  oldAddr: string;
  newAddr: string;
  before?: CellSnapshot;
  after?: CellSnapshot;
  /** A formula was replaced by a typed-in constant. */
  hardcoded?: boolean;
  /** The number format or style changed as well (the cell is classified by its content change). */
  formatToo?: boolean;
  /** Human label, e.g. "Interest rate" or "Interest rate · Year 3". */
  label?: string;
}

export interface Classification {
  type: ChangeType;
  /** a formula was replaced by a typed constant */
  hardcoded?: boolean;
}

/** Whether a formula calls a volatile function itself (with no workbook to resolve its names in). */
export const usesVolatile = (formula: string): boolean => callsVolatile(null, formula);

/**
 * Whether a formula uses a volatile function, itself or through the
 * workbook's defined names (reads.ts, the one reading of a formula).
 */
export function volatileIn(model: WorkbookModel): (formula: string) => boolean {
  const reader = new FormulaReader(model);
  const sheet = model.sheets[0]?.name ?? '';
  return (formula) => callsVolatile(reader.read(sheet, formula), formula);
}

/** Whether the number format or the visual style differs. */
export function formatDiffers(before: CellModel, after: CellModel): boolean {
  return (
    (before.numFmt ?? '') !== (after.numFmt ?? '') ||
    (before.styleKey ?? '') !== (after.styleKey ?? '')
  );
}

/** Number format and style as one comparable string (an absent cell has neither). */
export function formatSignature(cell: CellModel | undefined): string {
  return `${cell?.numFmt ?? ''}|${cell?.styleKey ?? ''}`;
}

/**
 * Classify the difference between an old and a new cell at aligned positions;
 * null when nothing a reviewer would see changed. `lookup` rewrites the old
 * formula for the structural changes so a reference that only shifted is not
 * a formula change.
 */
export function classify(
  before: CellModel | undefined,
  after: CellModel | undefined,
  oldSheet: string,
  lookup: (sheetName: string) => SheetTransform | undefined,
  /** whether a formula's value changes on every recalculation (default: it calls a volatile function itself) */
  volatile: (formula: string) => boolean = usesVolatile,
  /** whether the format changed, as cell-format.ts answers it (default: the models' number format and look) */
  formatChanged?: boolean,
): Classification | null {
  const format = (): boolean =>
    formatChanged ?? (!!before && !!after && formatDiffers(before, after));
  const beforeEmpty = isEmptyCell(before);
  const afterEmpty = isEmptyCell(after);
  if (beforeEmpty && afterEmpty) return null;
  if (before?.formula && after?.formula) {
    if (!onlyMoved(before.formula, oldSheet, lookup, after.formula)) return { type: 'formula' };
    if (!sameComputed(before.value, after.value) && !volatile(after.formula))
      return { type: 'recalc' };
    return format() ? { type: 'format' } : null;
  }
  if (before?.formula) return { type: 'formula', hardcoded: !afterEmpty };
  if (after?.formula) return { type: 'formula' };
  // two constants, or a constant where there was nothing (both empty returned above)
  if (beforeEmpty !== afterEmpty || !before || !after) return { type: 'input' };
  if (!sameConstant(before.value, after.value)) return { type: 'input' };
  // the same text with its runs reformatted (a word struck through): the cell's content changed
  if (!sameRuns(before.runs, after.runs)) return { type: 'input' };
  return format() ? { type: 'format' } : null;
}

/** What a change list shows of a cell. */
export function snapshot(cell: CellModel | undefined): CellSnapshot | undefined {
  if (!cell) return undefined;
  return {
    // as Excel shows it, without the prefix a file stores newer functions with
    formula: cell.formula === undefined ? undefined : displayFormula(cell.formula),
    value: cell.value,
    text: cell.text ?? formatValue(cell.value, cell.numFmt),
    numFmt: cell.numFmt,
  };
}
