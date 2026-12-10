/**
 * What kind of change one cell went through, comparing the old cell with the
 * new cell at the aligned position: a typed input, a formula (rewritten,
 * added, or typed over with a number), a recalculated value only (the effect
 * of a change elsewhere), or formatting only.
 */
import { canonicalFormula, transformFormula, type SheetTransform } from './formula';
import { isEmptyCell, type CellModel, type CellValue, type WorkbookModel } from './types';
import { formatValue, sameComputed, sameConstant } from './values';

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

/** Functions whose value changes on every recalculation: value drift is not a change. */
const VOLATILE_FUNCTION =
  /\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;

/** Whether a formula uses a volatile function, itself (`VOLATILE_FUNCTION`). */
export const usesVolatile = (formula: string): boolean => VOLATILE_FUNCTION.test(formula);

/** The words of a formula outside its strings, lower-cased: where its names are. */
const wordsOf = (formula: string): string[] =>
  formula
    .replace(/"(?:[^"]|"")*"/g, '')
    .toLowerCase()
    .match(/[a-z_\\][\w.\\?]*/g) ?? [];

/**
 * Whether a formula uses a volatile function, itself or through the
 * workbook's defined names (a name whose definition does, directly or
 * through other names).
 */
export function volatileIn(model: WorkbookModel): (formula: string) => boolean {
  const names = (model.names ?? []).filter((name) => !name.name.startsWith('_xlnm.'));
  if (!names.length) return usesVolatile;
  const volatile = new Set<string>();
  const reaches = (formula: string): boolean =>
    usesVolatile(formula) ||
    (volatile.size > 0 && wordsOf(formula).some((word) => volatile.has(word)));
  for (let grew = true; grew;) {
    grew = false;
    for (const name of names) {
      const key = name.name.toLowerCase();
      if (!volatile.has(key) && reaches(name.formula)) {
        volatile.add(key);
        grew = true;
      }
    }
  }
  return volatile.size ? reaches : usesVolatile;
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
): Classification | null {
  const beforeEmpty = isEmptyCell(before);
  const afterEmpty = isEmptyCell(after);
  if (beforeEmpty && afterEmpty) return null;
  if (before?.formula && after?.formula) {
    const expected = canonicalFormula(transformFormula(before.formula, oldSheet, lookup));
    if (expected !== canonicalFormula(after.formula)) return { type: 'formula' };
    if (!sameComputed(before.value, after.value) && !volatile(after.formula))
      return { type: 'recalc' };
    return formatDiffers(before, after) ? { type: 'format' } : null;
  }
  if (before?.formula) return { type: 'formula', hardcoded: !afterEmpty };
  if (after?.formula) return { type: 'formula' };
  // two constants, or a constant where there was nothing (both empty returned above)
  if (beforeEmpty !== afterEmpty || !before || !after) return { type: 'input' };
  if (!sameConstant(before.value, after.value)) return { type: 'input' };
  return formatDiffers(before, after) ? { type: 'format' } : null;
}

/** What a change list shows of a cell. */
export function snapshot(cell: CellModel | undefined): CellSnapshot | undefined {
  if (!cell) return undefined;
  return {
    formula: cell.formula,
    value: cell.value,
    text: cell.text ?? formatValue(cell.value, cell.numFmt),
    numFmt: cell.numFmt,
  };
}
