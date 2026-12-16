/**
 * One answer to "is this cell's format the same", for the comparison, the
 * merge, the writers and the self-check (round 11).
 *
 * A cell's format is all its style says, as the package has it: font, size,
 * fill, borders, number format, alignment, protection and named style (the
 * residue's `cellStyles`, residue.ts). The cell model's own number format and
 * four-property look (bold, italic, font colour, fill colour) are what a
 * change list shows; they decide nothing here unless a sheet was not read
 * from a package (a model the engine or a test made), and then for both
 * sides alike.
 *
 * A cell with no format of its own has the workbook's format 0, the
 * default. A format that says what the default says is still its own: a
 * change to the default's font need not change it (formats share fonts).
 * The default itself is merged once for the workbook (`FormatDecisions`).
 */
import { toA1 } from './a1';
import { mergedIndex, type PlanSheet, type Side } from './plan';
import { cellKey, getCell, splitCellKey, type CellModel, type SheetModel } from './types';

/** What a sheet read from a package knows of its cells' formats. */
interface SheetFormats {
  /** by `r:c`: the cell's residue (residue.ts `cellExtras`), whose `f=` names its format */
  cells: Record<string, string>;
  /** each cell format of the workbook, all it says, by number (`cellStyles`) */
  styles: string[];
  /** the cells' formats resolved, when first compared (`resolvedOf`) */
  resolved?: ResolvedFormats;
}

const FORMATS = 'formats';

/** Gives a sheet read from a package its cells' formats (parse.ts, with the residue). */
export function attachFormats(
  sheet: SheetModel,
  cells: Record<string, string>,
  styles: string[],
): void {
  Object.defineProperty(sheet, FORMATS, {
    value: { cells, styles } satisfies SheetFormats,
    enumerable: false,
    writable: true,
    configurable: true,
  });
}

/** Gives a sheet its cells' formats when something first asks for them (with the residue they come from). */
export function attachFormatsWhenAsked(
  sheet: SheetModel,
  read: () => { cells: Record<string, string>; styles: string[] } | undefined,
): void {
  Object.defineProperty(sheet, FORMATS, {
    get: () => {
      const formats = read();
      if (formats) attachFormats(sheet, formats.cells, formats.styles);
      else Object.defineProperty(sheet, FORMATS, { value: undefined, configurable: true });
      return formats;
    },
    enumerable: false,
    configurable: true,
  });
}

function formatsOf(sheet: SheetModel | undefined): SheetFormats | undefined {
  return (sheet as (SheetModel & { [FORMATS]?: SheetFormats }) | undefined)?.[FORMATS];
}

/** A format number's whole format (a number the file does not have, as the number). */
function wholeFormat(formats: SheetFormats, index: number): string {
  return formats.styles[index] ?? `#${index}`;
}

/** A sheet's formats resolved once: each place's whole format, and a place's with none of its own. */
interface ResolvedFormats {
  byPlace: Map<number, string>;
  none: string;
}

/** A place as one number (a sheet is at most 16,384 columns wide). */
const placeOf = (r: number, c: number): number => r * 16_385 + c;

function resolvedOf(formats: SheetFormats): ResolvedFormats {
  if (formats.resolved) return formats.resolved;
  const byPlace = new Map<number, string>();
  for (const key in formats.cells) {
    const index = /(?:^| )f=(\d+)/.exec(formats.cells[key])?.[1];
    if (index === undefined) continue;
    const { r, c } = splitCellKey(key);
    byPlace.set(placeOf(r, c), wholeFormat(formats, Number(index)));
  }
  formats.resolved = { byPlace, none: wholeFormat(formats, 0) };
  return formats.resolved;
}

/** The cell's format as its package has it, from the sheet's resolved formats. */
function resolvedFormat(sheet: SheetModel | undefined, r: number, c: number): string | undefined {
  const formats = formatsOf(sheet);
  if (!formats) return undefined;
  const { byPlace, none } = resolvedOf(formats);
  return byPlace.get(placeOf(r, c)) ?? none;
}

/** The cell's format as its package has it; undefined when the sheet was not read from one. */
export function packageFormat(
  sheet: SheetModel | undefined,
  r: number,
  c: number,
): string | undefined {
  return resolvedFormat(sheet, r, c);
}

/** Number format and four-property look as one string: a model's format when no package says more. */
export function modelFormat(cell: CellModel | undefined): string {
  return `${cell?.numFmt ?? ''}|${cell?.styleKey ?? ''}`;
}

/** A place on a sheet, `r` and `c` 1-based (a sheet may be missing: its format is the default). */
export interface FormatPlace {
  sheet: SheetModel | undefined;
  r: number;
  c: number;
}

/**
 * The one answer: whether two places' formats differ. All the format says
 * when both sheets were read from packages; their models' number format and
 * look otherwise.
 */
export function formatsDiffer(a: FormatPlace, b: FormatPlace): boolean {
  const [x, y] = [resolvedFormat(a.sheet, a.r, a.c), resolvedFormat(b.sheet, b.r, b.c)];
  if (x !== undefined && y !== undefined) return x !== y;
  const cellA = a.sheet ? getCell(a.sheet, a.r, a.c) : undefined;
  const cellB = b.sheet ? getCell(b.sheet, b.r, b.c) : undefined;
  return modelFormat(cellA) !== modelFormat(cellB);
}

const SIDES = ['base', 'main', 'branch'] as const;

/** The places of a sheet whose cells have a format of their own or content, as `r:c`. */
function formattedKeys(sheet: SheetModel | undefined): Iterable<string> {
  if (!sheet) return [];
  const formats = formatsOf(sheet);
  if (!formats) return Object.keys(sheet.cells);
  return new Set([...Object.keys(sheet.cells), ...Object.keys(formats.cells)]);
}

/**
 * The last row or column a sheet has a cell or a format on: a format on an
 * empty cell past the last value still has a place in the merged file.
 */
export function formattedExtent(sheet: SheetModel): { row: number; col: number } {
  let row = sheet.rowCount;
  let col = sheet.colCount;
  // both axes in one pass, and no set of the places: a place in both lists counts once either way
  // (three passes at the merge budget instead of six, bar case merge-budget-rebuild)
  const reach = (keys: Iterable<string>): void => {
    for (const key of keys) {
      const { r, c } = splitCellKey(key);
      if (r > row) row = r;
      if (c > col) col = c;
    }
  };
  reach(Object.keys(sheet.cells));
  const formats = formatsOf(sheet);
  if (formats) reach(Object.keys(formats.cells));
  return { row, col };
}

export interface FormatSides<T> {
  base: T;
  main: T;
  branch: T;
}

/** What the format merge decided beyond each cell's: the workbook's default format. */
export interface FormatDecisions {
  /** the side whose default format the merged file has, when it is not Main's */
  default?: 'branch';
  /** places both sides formatted differently, Main's kept: by merged sheet name, A1 places */
  bothFormatted: Map<string, string[]>;
}

/** A workbook's default format (all its format 0 says); undefined when it was not read from a package. */
function defaultOf(sheets: SheetModel[]): string | undefined {
  for (const sheet of sheets) {
    const formats = formatsOf(sheet);
    if (formats) return formats.styles[0] ?? '';
  }
  return undefined;
}

const byName = (list: SheetModel[], name: string | undefined): SheetModel | undefined =>
  name === undefined ? undefined : list.find((sheet) => sheet.name === name);

/**
 * The three-way merge of formats, after the cells' (merge-cells.ts): at every
 * place all three sides have, the format is the side's that changed it, and
 * Main's when both did differently (named, not a conflict). Sets the plan's
 * `styleFrom` and the merged cells' number format and look to match.
 */
export function mergeFormats(
  planSheets: PlanSheet[],
  sides: FormatSides<{ sheets: SheetModel[] }>,
  merged: SheetModel[],
): FormatDecisions {
  const decisions: FormatDecisions = { bothFormatted: new Map() };
  const defaults = {
    base: defaultOf(sides.base.sheets),
    main: defaultOf(sides.main.sheets),
    branch: defaultOf(sides.branch.sheets),
  };
  if (
    defaults.base !== undefined &&
    defaults.main === defaults.base &&
    defaults.branch !== undefined &&
    defaults.branch !== defaults.base
  )
    decisions.default = 'branch';
  planSheets.forEach((planSheet, i) => {
    if (planSheet.kind !== 'three-way') return;
    const sheet = {
      base: byName(sides.base.sheets, planSheet.baseName),
      main: byName(sides.main.sheets, planSheet.mainName),
      branch: byName(sides.branch.sheets, planSheet.branchName),
    };
    if (!sheet.base || !sheet.main || !sheet.branch) return;
    const result = merged[i];
    const rows = {
      main: mergedIndex(planSheet.rows, 'main'),
      branch: mergedIndex(planSheet.rows, 'branch'),
      base: mergedIndex(planSheet.rows, 'base'),
    };
    const cols = {
      main: mergedIndex(planSheet.cols, 'main'),
      branch: mergedIndex(planSheet.cols, 'branch'),
      base: mergedIndex(planSheet.cols, 'base'),
    };
    // the merged places any side has a cell or a format at
    const places = new Set<string>();
    for (const side of ['base', 'main', 'branch'] as const)
      for (const key of formattedKeys(sheet[side])) {
        const { r, c } = splitCellKey(key);
        const [R, C] = [rows[side][r] ?? 0, cols[side][c] ?? 0];
        if (R && C) places.add(cellKey(R, C));
      }
    const both: string[] = [];
    for (const key of places) {
      const { r: R, c: C } = splitCellKey(key);
      const row = planSheet.rows[R - 1];
      const col = planSheet.cols[C - 1];
      // a line only one side has takes that side's formats: merge-cells said so
      if (
        row.base === undefined ||
        row.main === undefined ||
        row.branch === undefined ||
        col.base === undefined ||
        col.main === undefined ||
        col.branch === undefined
      )
        continue;
      const at = {
        base: { sheet: sheet.base, r: row.base, c: col.base },
        main: { sheet: sheet.main, r: row.main, c: col.main },
        branch: { sheet: sheet.branch, r: row.branch, c: col.branch },
      };
      const mainChanged = formatsDiffer(at.base, at.main);
      const branchChanged = formatsDiffer(at.base, at.branch);
      let side: Side = 'main';
      if (branchChanged && !mainChanged) side = 'branch';
      else if (branchChanged && mainChanged && formatsDiffer(at.main, at.branch))
        both.push(toA1(R, C));
      planSheet.styleFrom[key] = { side, r: at[side].r, c: at[side].c };
      const cell = result?.cells[key];
      if (!cell) continue;
      // an empty cell with a format of its own on the format's side: the look a side's cell
      // with that same format has, as the file writes it (a typed cell takes its column's)
      const from =
        getCell(at[side].sheet, at[side].r, at[side].c) ??
        SIDES.map((other) => getCell(at[other].sheet, at[other].r, at[other].c)).find(
          (found, k) => found && !formatsDiffer(at[SIDES[k]], at[side]),
        );
      // as merge-cells sets them: the content's number format where the format's side has none
      const numFmt = from?.numFmt ?? cell.numFmt;
      if (numFmt !== undefined) cell.numFmt = numFmt;
      if (from?.styleKey !== undefined) cell.styleKey = from.styleKey;
      else delete cell.styleKey;
    }
    if (both.length) decisions.bothFormatted.set(planSheet.name, both);
  });
  return decisions;
}

/** The sentence naming the places both sides formatted differently, one per sheet. */
export function bothFormattedNotices(decisions: FormatDecisions): string[] {
  const out: string[] = [];
  for (const [sheet, places] of decisions.bothFormatted) {
    const listed =
      places.length <= 3
        ? places.join(', ')
        : `${places.slice(0, 3).join(', ')} and ${places.length - 3} more`;
    out.push(
      `Main and the draft both changed the format of ${listed} on “${sheet}” differently: Main’s is kept.`,
    );
  }
  return out;
}
