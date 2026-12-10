/**
 * Recompute cached values of formula cells with HyperFormula.
 *
 * Recalculating costs in proportion to the cells the formulas reference and
 * the arrays they make, which the limits on a file do not bound. So before
 * building anything the work HyperFormula would do is counted (`recalcWork`)
 * with its own parser, which reads references the way it will evaluate them
 * (a reversed range, A1 : B9, OFFSET with fixed arguments), and beyond the
 * formula budget (formula.ts) the model is returned as it was, with a notice.
 * Text costs apart from references: HyperFormula reads every text a cell
 * holds, and a formula can double the text of the cell it reads. The text the
 * cells hold is counted with the work, and the text formulas make is counted
 * while HyperFormula makes it: past what a cell holds it is #VALUE!, as in
 * Excel, and past TEXT_BUDGET with the text held the recalculation stops,
 * again leaving the model as it was with a notice.
 *
 * LICENSE NOTE: HyperFormula is dual-licensed GPLv3 / commercial. This project
 * uses the GPLv3 key. A commercial product must buy a licence or swap this
 * module for another engine (the rest of the engine does not depend on it).
 */
import { collectGarbage } from '../common/collect-garbage';
import {
  CellError,
  DenseSparseChooseBasedOnThreshold,
  DetailedCellError,
  ErrorType,
  FunctionPlugin,
  HyperFormula,
  type ConfigParams,
  type RawCellContent,
  type Sheets,
  type SimpleCellAddress,
  type SimpleCellRange,
} from 'hyperformula';
import { EXCEL_ERRORS } from '../common/excel-errors';
import { must } from '../common/must';
import { MAX_COL, MAX_ROW, parseA1, parseRange, quoteSheetName, toA1 } from './a1';
import {
  FORMULA_WORK_BUDGET,
  REFERENCES_PER_UNIT,
  scanRefs,
  WorkTally,
  type FormulaWork,
} from './formula';
import {
  cellKey,
  positionKey,
  type CellModel,
  type CellValue,
  type DefinedNameModel,
  type Pos,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { dateToSerial, formatValue, isError } from './values';
import { asExcelText, excelDigits, installExcelRounding } from './excel-rounding';

/**
 * Below this share of filled cells a sheet is held sparsely. HyperFormula's
 * default holds every sheet densely, an array as wide as the sheet for every
 * row, so one value in the last cell of a sheet would cost billions of slots;
 * at a quarter full, the dense form costs at most four slots per cell.
 */
const DENSE_FILL = 0.25;

/** The longest text a cell holds in Excel; a formula making longer text shows #VALUE! there. */
const MAX_TEXT = 32_767;

/** How many formulas are counted between clearing the parser's cache, which keeps every formula it has read. */
const PARSE_CACHE_FORMULAS = 20_000;

/** Said by every result whose formula values were not recalculated because of the budget. */
export const RECALC_SKIPPED =
  'The workbook’s formulas reference more cells than the engine recalculates, so their results were not recalculated.';

/**
 * The most characters of text one recalculation reads and makes: the text
 * every cell holds (a text held by many cells counts for each, as each is
 * read), and the text the functions and `&` of the formulas make (or pass
 * on, as a lookup does: an upper bound). That is about 130 characters a cell
 * for a sheet at the cell limit. Measured: 96 million characters held cost
 * 58 MB and 0.4 s; 99 million made cost 117 MB and 0.2 s.
 */
const TEXT_BUDGET = 100_000_000;

/** Said by every result whose formula values were not recalculated because of TEXT_BUDGET. */
export const RECALC_TOO_MUCH_TEXT =
  'The workbook and its formulas hold more text than the engine recalculates, so the formulas’ results were not recalculated.';

/** Said when the calculation engine stopped with an error, so nothing was recalculated. */
export const RECALC_FAILED =
  'The engine could not recalculate the workbook’s formulas, so their results were not recalculated.';

export interface RecalcResult {
  model: WorkbookModel;
  /** Number of formula cells whose value changed. */
  changed: number;
  /** formula cells a change may feed that the engine cannot compute: they keep Excel's value and are marked `stale` */
  stale?: Pos[];
  /** RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or RECALC_FAILED when nothing was recalculated: `model` is then the model given */
  notice?: string;
}

const config = (date1904 = false): Partial<ConfigParams> => {
  installExcelRounding();
  return {
    licenseKey: 'gpl-v3',
    // serial numbers count from the workbook's own day 0, so date functions agree with its dates
    // and the 1900 system's day 60 is 29 February 1900, as in Excel (DATE(1900,1,1) is 1)
    ...(date1904
      ? { nullDate: { year: 1904, month: 1, day: 1 } }
      : { nullDate: { year: 1899, month: 12, day: 31 }, leapYear1900: true }),
    useColumnIndex: false,
    // comparisons and sums as Excel makes them (10.1+20.2=30.3 is TRUE, 0.1+0.2-0.3 is 0), and
    // values to the 15 significant digits Excel keeps (14 places past the first digit)
    smartRounding: true,
    precisionRounding: 14,
    // two numbers are equal when they agree to 15 significant digits, as in Excel
    // (1.11111111111111=1.1111111111111 is FALSE): HyperFormula's default is 1e-13
    precisionEpsilon: 1e-15,
    // a formula that refers to an empty cell is 0, as in Excel (=D7 counts in AVERAGE and COUNT)
    evaluateNullToZero: true,
    // HyperFormula's own defaults stop at 40,000 rows; a sheet may be as large as Excel allows
    maxRows: MAX_ROW,
    maxColumns: MAX_COL,
    chooseAddressMappingPolicy: new DenseSparseChooseBasedOnThreshold(DENSE_FILL),
  };
};

/** A model value as HyperFormula reads it: dates as serial numbers. */
function calcValue(value: CellValue, date1904: boolean): number | string | boolean | null {
  if (value === null) return null;
  if (typeof value === 'object') {
    if ('date' in value) return dateToSerial(new Date(value.date), date1904);
    // an error typed into a cell is that error to what reads it, not a blank
    return isError(value) ? value.error : null;
  }
  return value;
}

function toHyperFormula(
  cell: { formula?: string; value: CellValue },
  quoted: Map<string, string>,
  date1904: boolean,
): RawCellContent {
  if (cell.formula) return '=' + cell.formula;
  const raw = calcValue(cell.value, date1904);
  // an error constant goes in as its text, which HyperFormula reads as that error
  if (typeof raw !== 'string' || isError(cell.value)) return raw;
  // a leading apostrophe keeps text that looks like a number or a formula as
  // text; made once per text, since HyperFormula keeps a copy of each it gets
  let text = quoted.get(raw);
  if (text === undefined) {
    text = "'" + raw;
    quoted.set(raw, text);
  }
  return text;
}

/** For each row of a sheet holding cells, its last column; and the last row. */
function rowEnds(sheet: SheetModel): { ends: Map<number, number>; height: number; width: number } {
  const ends = new Map<number, number>();
  let height = 0;
  let width = 0;
  for (const cell of Object.values(sheet.cells)) {
    if (cell.c > (ends.get(cell.r) ?? 0)) ends.set(cell.r, cell.c);
    if (cell.r > height) height = cell.r;
    if (cell.c > width) width = cell.c;
  }
  return { ends, height, width };
}

/**
 * A sheet as HyperFormula reads it: one array per row down to the last row
 * holding a cell, each only as long as its last cell, and one shared empty
 * array for all the rows without cells. HyperFormula reads every position of
 * every row, so `recalcWork` counts them.
 */
export function sheetGrid(
  sheet: SheetModel,
  quoted = new Map<string, string>(),
  date1904 = false,
): RawCellContent[][] {
  const { ends, height } = rowEnds(sheet);
  const empty: RawCellContent[] = [];
  const grid = Array.from({ length: height }, (): RawCellContent[] => empty);
  for (const [r, end] of ends)
    grid[r - 1] = Array.from({ length: end }, (): RawCellContent => null);
  for (const cell of Object.values(sheet.cells))
    grid[cell.r - 1][cell.c - 1] = toHyperFormula(cell, quoted, date1904);
  return grid;
}

// ---------------------------------------------------------------------------
// Counting the work, with HyperFormula's own parser
// ---------------------------------------------------------------------------

/** HyperFormula's address of a cell: sheet id, 0-based row and column. */
interface Address {
  sheet: number;
  row: number;
  col: number;
}

interface AstNode {
  type: string;
  procedureName?: string;
  args?: AstNode[] | AstNode[][];
  left?: AstNode;
  right?: AstNode;
  value?: unknown;
  expression?: AstNode;
}

interface ArraySize {
  width: number;
  height: number;
  isRef: boolean;
}

interface Dependency {
  absolutize(base: Address): unknown;
}

interface Metadata {
  parameters?: Array<{ argumentType: string }>;
  repeatLastArgs?: number;
  expandRanges?: boolean;
  vectorizationForbidden?: boolean;
  enableArrayArithmeticForArguments?: boolean;
}

/** The parts of a HyperFormula instance the count uses: its parser, array sizes and function list. */
interface Internals {
  parser: {
    parse(
      text: string,
      address: Address,
    ): { ast: AstNode; errors: unknown[]; dependencies: Dependency[] };
    cache: { cache: Map<unknown, unknown> };
  };
  predictor: {
    checkArraySize(ast: AstNode, address: Address): ArraySize;
    checkArraySizeForAst(
      ast: AstNode,
      state: { formulaAddress: Address; arraysFlag: boolean },
    ): ArraySize;
  };
  registry: { getMetadata(name: string): Metadata | undefined };
}

/**
 * HyperFormula's parser, array size predictor and function registry, which
 * it keeps in private fields (version 3.5): the count reads formulas exactly
 * as evaluation will.
 */
function internalsOf(hf: HyperFormula): Internals {
  const fields = hf as unknown as Record<string, Record<string, Record<string, unknown>>>;
  return {
    parser: fields['_parser'] as unknown as Internals['parser'],
    predictor: fields['_crudOperations']['operations'][
      'arraySizePredictor'
    ] as unknown as Internals['predictor'],
    registry: fields['_functionRegistry'] as unknown as Internals['registry'],
  };
}

/** A cell or a range, as a dependency comes out of HyperFormula's parser. */
interface CellAt {
  sheet: number;
  row: number;
  col: number;
}

const isCell = (x: unknown): x is CellAt =>
  typeof x === 'object' && x !== null && 'sheet' in x && 'row' in x && 'col' in x;

const isRange = (x: unknown): x is { start: CellAt; end: CellAt } =>
  typeof x === 'object' &&
  x !== null &&
  'start' in x &&
  'end' in x &&
  isCell(x.start) &&
  isCell(x.end);

const BINARY = new Set([
  'CONCATENATE_OP',
  'EQUALS_OP',
  'NOT_EQUAL_OP',
  'GREATER_THAN_OP',
  'LESS_THAN_OP',
  'GREATER_THAN_OR_EQUAL_OP',
  'LESS_THAN_OR_EQUAL_OP',
  'PLUS_OP',
  'MINUS_OP',
  'TIMES_OP',
  'DIV_OP',
  'POWER_OP',
]);
const UNARY = new Set(['MINUS_UNARY_OP', 'PLUS_UNARY_OP', 'PERCENT_OP']);

/**
 * Counts what evaluating formulas costs beyond reading their references:
 * every array a formula makes on the way (an operator or a function over
 * ranges inside SUMPRODUCT, ARRAYFORMULA, FILTER...), a function repeated
 * over an array, and the functions whose work grows faster than their input
 * (MMULT, UNIQUE, SORT, MAXPOOL, MEDIANPOOL). Sizes are HyperFormula's own
 * predictions; an endless one (from a whole column or row) is cut at
 * `maxHeight` or `maxWidth`, the largest sheet the formula references.
 */
class ArrayCost {
  maxHeight = 1;
  maxWidth = 1;
  address: Address = { sheet: 0, row: 0, col: 0 };

  constructor(private readonly hf: Internals) {}

  size(node: AstNode, arrays: boolean): { width: number; height: number } {
    const size = this.hf.predictor.checkArraySizeForAst(node, {
      formulaAddress: this.address,
      arraysFlag: arrays,
    });
    // a whole column or row is predicted endless; the calculation engine cuts it at its sheet
    return {
      width: Number.isFinite(size.width) ? size.width : this.maxWidth,
      height: Number.isFinite(size.height) ? size.height : this.maxHeight,
    };
  }

  private area(node: AstNode, arrays: boolean): number {
    const { width, height } = this.size(node, arrays);
    return width * height;
  }

  cost(node: AstNode, arrays: boolean): number {
    if (node.type === 'FUNCTION_CALL') return this.functionCost(node, arrays);
    if (BINARY.has(node.type) && node.left && node.right) {
      const parts = this.cost(node.left, arrays) + this.cost(node.right, arrays);
      return arrays ? parts + this.made(node, arrays) : parts;
    }
    if (UNARY.has(node.type) && node.value && typeof node.value === 'object') {
      const part = this.cost(node.value as AstNode, arrays);
      return arrays ? part + this.made(node, arrays) : part;
    }
    if (node.type === 'PARENTHESES' && node.expression) return this.cost(node.expression, arrays);
    if (node.type === 'ARRAY' && Array.isArray(node.args)) {
      let total = this.made(node, arrays);
      for (const row of node.args as AstNode[][])
        for (const item of row) total += this.cost(item, arrays);
      return total;
    }
    return 0;
  }

  /** The cells of the array a node makes, when it makes one. */
  private made(node: AstNode, arrays: boolean): number {
    const area = this.area(node, arrays);
    return area > 1 ? area : 0;
  }

  private functionCost(node: AstNode, arrays: boolean): number {
    const name = node.procedureName ?? '';
    const args = (node.args ?? []) as AstNode[];
    const metadata = this.hf.registry.getMetadata(name);
    const argArrays = arrays || !!metadata?.enableArrayArithmeticForArguments;
    let total = 0;
    for (const arg of args) total += this.cost(arg, argArrays);
    const made = this.made(node, arrays);
    total += made;
    if (made > 1 && arrays && metadata?.parameters && !metadata.expandRanges)
      total += made * this.rangeArgumentCells(args, metadata, argArrays);
    switch (name) {
      case 'MMULT': {
        if (args.length < 2) break;
        const a = this.size(args[0], true);
        const b = this.size(args[1], true);
        total += a.height * a.width * b.width;
        break;
      }
      case 'UNIQUE': {
        if (!args.length) break;
        const { width, height } = this.size(args[0], true);
        // each row (or column) is compared with every distinct one before it
        total += Math.max(height * height * width, width * width * height) / 2;
        break;
      }
      case 'SORT': {
        if (!args.length) break;
        const n = this.area(args[0], true);
        total += n * Math.ceil(Math.log2(n + 1));
        break;
      }
      case 'MAXPOOL':
      case 'MEDIANPOOL': {
        if (!args.length) break;
        const { width, height } = this.size(args[0], true);
        const window =
          args[1]?.type === 'NUMBER' && typeof args[1].value === 'number'
            ? args[1].value
            : Math.min(width, height);
        total += Math.max(made, 1) * window * window;
        break;
      }
    }
    return total;
  }

  /** The cells of the arguments a function reads whole each time it is repeated over an array. */
  private rangeArgumentCells(args: AstNode[], metadata: Metadata, arrays: boolean): number {
    const parameters = metadata.parameters ?? [];
    const repeat = metadata.repeatLastArgs ?? 0;
    let total = 0;
    args.forEach((arg, i) => {
      const definition =
        i < parameters.length || repeat <= 0
          ? parameters[i]
          : parameters[parameters.length - repeat + ((i - parameters.length) % repeat)];
      if (definition?.argumentType === 'RANGE' || definition?.argumentType === 'ANY')
        total += this.area(arg, arrays);
    });
    return total;
  }
}

const recalcWorks = new WeakMap<WorkbookModel, FormulaWork | null>();

/** Work beyond any budget, for a count stopped early. */
const BEYOND: FormulaWork = { references: Infinity, emptyCells: Infinity, work: Infinity };

/**
 * The work recalculating a model makes, as HyperFormula would do it: the
 * positions it reads, the cells each formula references (whole columns and
 * rows at the used size of their sheet), the arrays formulas make and fill,
 * and the empty cells referenced. Counted once per model; null when
 * HyperFormula cannot even hold the model's sheets.
 */
export function recalcWork(model: WorkbookModel): FormulaWork | null {
  if (recalcWorks.has(model)) return recalcWorks.get(model) ?? null;
  const work = countRecalcWork(model);
  recalcWorks.set(model, work);
  return work;
}

function countRecalcWork(model: WorkbookModel): FormulaWork | null {
  const limit = FORMULA_WORK_BUDGET * REFERENCES_PER_UNIT;
  const tally = new WorkTally();
  const extents = model.sheets.map((sheet) => rowEnds(sheet));
  // HyperFormula reads every row of a sheet and every position of each row
  for (const { ends, height } of extents) {
    let reads = height;
    for (const end of ends.values()) reads += end;
    tally.addReads(reads);
  }
  if (tally.references > limit) return BEYOND;
  let hf: HyperFormula;
  try {
    hf = HyperFormula.buildFromSheets(
      Object.fromEntries(model.sheets.map((sheet) => [sheet.name, []])),
      config(),
    );
  } catch {
    return null;
  }
  try {
    return countFormulas(model, hf, extents, tally, limit);
  } catch {
    // a formula the parser cannot take: the calculation engine could not either
    return null;
  } finally {
    hf.destroy();
  }
}

/** Counts the formulas of a model into the tally, stopping as soon as it is beyond the budget. */
function countFormulas(
  model: WorkbookModel,
  hf: HyperFormula,
  extents: Array<{ height: number; width: number }>,
  tally: WorkTally,
  limit: number,
): FormulaWork {
  const internals = internalsOf(hf);
  const { parser, predictor } = internals;
  const arrays = new ArrayCost(internals);
  // HyperFormula's sheet ids for the model's sheets, and back
  const byId = new Map<number, { sheet: SheetModel; height: number; width: number }>();
  const ids = model.sheets.map((sheet, i) => {
    const id = must(hf.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`);
    byId.set(id, { sheet, height: extents[i].height, width: extents[i].width });
    return id;
  });
  let parsed = 0;
  for (const [i, sheet] of model.sheets.entries()) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue;
      if (++parsed % PARSE_CACHE_FORMULAS === 0) parser.cache.cache.clear();
      const address: Address = { sheet: ids[i], row: cell.r - 1, col: cell.c - 1 };
      const { ast, errors, dependencies } = parser.parse('=' + cell.formula, address);
      if (errors.length) continue;
      arrays.maxHeight = 1;
      arrays.maxWidth = 1;
      for (const dependency of dependencies)
        addDependency(tally, byId, dependency.absolutize(address), arrays);
      arrays.address = address;
      tally.addReads(arrays.cost(ast, false));
      // an array formula fills its whole output; one HyperFormula cannot place costs nothing
      const output = predictor.checkArraySize(ast, address);
      const area = output.width * output.height;
      if (!output.isRef && Number.isFinite(area) && area > 1) tally.addEmpty(area - 1);
      if (tally.references > limit) return BEYOND;
    }
  }
  return tally.finish((sheetKey) => byId.get(Number(sheetKey))?.sheet);
}

/** Adds a dependency's cells to the tally, a whole column or row cut at the used size of its sheet. */
function addDependency(
  tally: WorkTally,
  byId: Map<number, { sheet: SheetModel; height: number; width: number }>,
  dependency: unknown,
  arrays: ArrayCost,
): void {
  let start: CellAt;
  let end: CellAt;
  if (isRange(dependency)) ({ start, end } = dependency);
  else if (isCell(dependency)) start = end = dependency;
  else return; // a name: the calculation engine is not given any
  const sheet = byId.get(start.sheet);
  if (!sheet || start.sheet !== end.sheet) return;
  arrays.maxHeight = Math.max(arrays.maxHeight, sheet.height);
  arrays.maxWidth = Math.max(arrays.maxWidth, sheet.width);
  const r1 = Math.min(start.row, end.row) + 1;
  const c1 = Math.min(start.col, end.col) + 1;
  const r2 = Math.min(
    Math.max(start.row, end.row) + 1,
    Number.isFinite(end.row) ? MAX_ROW : sheet.height,
  );
  const c2 = Math.min(
    Math.max(start.col, end.col) + 1,
    Number.isFinite(end.col) ? MAX_COL : sheet.width,
  );
  if (r2 < r1 || c2 < c1) return;
  tally.add(String(start.sheet), { r1, c1, r2, c2 });
}

/** The sentence to show instead of recalculated values, or null when the model is recalculated. */
export function recalcNotice(model: WorkbookModel): string | null {
  const work = recalcWork(model);
  if (!work) return RECALC_FAILED;
  if (!(work.work <= FORMULA_WORK_BUDGET)) return RECALC_SKIPPED;
  return textHeld(model) <= TEXT_BUDGET ? null : RECALC_TOO_MUCH_TEXT;
}

const heldTexts = new WeakMap<WorkbookModel, number>();

/** The characters of text the cells of a model hold, formulas aside, each cell counted. */
function textHeld(model: WorkbookModel): number {
  let chars = heldTexts.get(model);
  if (chars === undefined) {
    chars = 0;
    for (const sheet of model.sheets)
      for (const cell of Object.values(sheet.cells))
        if (!cell.formula && typeof cell.value === 'string') chars += cell.value.length;
    heldTexts.set(model, chars);
  }
  return chars;
}

/** Thrown out of HyperFormula when the formulas made more text than TEXT_BUDGET. */
class TooMuchText extends Error {}

/** The message of the #VALUE! the engine gives text longer than a cell holds, as Excel does: computed, not a divergence. */
const TOO_LONG = 'Text longer than a cell holds';

/** What the recalculation running now may still make, or null when none is running. */
let textLeft: { chars: number } | null = null;

/** A value a function or `&` made, counted while a recalculation runs: past MAX_TEXT, #VALUE!. */
function counted(value: unknown): unknown {
  if (textLeft === null || typeof value !== 'string') return value;
  textLeft.chars -= value.length;
  if (textLeft.chars < 0) throw new TooMuchText();
  return value.length > MAX_TEXT ? new CellError(ErrorType.VALUE, TOO_LONG) : value;
}

type Method = (this: unknown, ...args: unknown[]) => unknown;

/** Whether an error is JavaScript refusing to make a string that long. */
const isTooLongForJs = (error: unknown): boolean =>
  error instanceof RangeError && error.message === 'Invalid string length';

let textCounted = false;

/**
 * Has HyperFormula pass the values its functions and its `&` make through
 * `counted`, element by element over arrays: every text a formula makes
 * comes from one of the two. It hooks a method of two of its classes
 * (version 3.5), once; outside a recalculation they do what they did.
 */
function countText(): void {
  if (textCounted) return;
  const plugin = FunctionPlugin.prototype as unknown as Record<string, Method>;
  const single = plugin['calculateSingleCellOfResultArray'];
  const hf = HyperFormula.buildEmpty(config());
  const fields = hf as unknown as Record<string, Record<string, object>>;
  const interpreter = Object.getPrototypeOf(fields['_evaluator']['interpreter']) as Record<
    string,
    Method
  >;
  hf.destroy();
  const binary = interpreter['binaryRangeWrapper'];
  if (typeof single !== 'function' || typeof binary !== 'function')
    throw new Error('HyperFormula no longer has the methods the text count hooks');
  plugin['calculateSingleCellOfResultArray'] = function (this: unknown, ...args: unknown[]) {
    try {
      return counted(single.apply(this, args));
    } catch (error) {
      // text longer than JavaScript holds (REPT of a large count): longer than a cell holds too
      if (textLeft !== null && isTooLongForJs(error))
        return new CellError(ErrorType.VALUE, TOO_LONG);
      throw error;
    }
  };
  interpreter['binaryRangeWrapper'] = function (this: unknown, op: unknown, ...args: unknown[]) {
    const concat = (this as { concatOp?: unknown }).concatOp;
    if (op !== concat || typeof op !== 'function') return binary.call(this, op, ...args);
    // a number joined to text is written as Excel writes it (excel-rounding.ts)
    const made = (left: unknown, right: unknown): unknown =>
      counted(op(asExcelText(left), asExcelText(right)));
    return binary.call(this, made, ...args);
  };
  textCounted = true;
}

/**
 * Formulas whose references are computed or span sheets: INDIRECT, OFFSET, a
 * data table (TABLE), a 3D reference (Sheet1:Sheet3!A1). Any change may feed them.
 */
const COMPUTED_REFERENCE =
  /\b(?:INDIRECT|OFFSET|TABLE)\s*\(|'[^']*:[^']*'!|[^\s'!:(),=+\-*/&^<>{};[\]]+:[^\s'!:(),=+\-*/&^<>{};[\]]+!/i;

/**
 * Formulas the engine's dependency graph does not see through, though what
 * they read is written in them: a table's columns (Table1[Amount]) and
 * functions saved with Excel's _xlfn. or _xlws. prefix. A change feeds them
 * when it reaches a cell they name, or a cell of a table they name.
 */
const WRITTEN_REFERENCE = /_xl(?:fn|ws)\.|\[/i;

/** Formulas whose inputs the engine's dependency graph cannot see: both kinds above. */
const UNTRACEABLE = new RegExp(`${COMPUTED_REFERENCE.source}|${WRITTEN_REFERENCE.source}`, 'i');

/** Text in double quotes, left out when looking for names in a formula. */
const QUOTED = /"(?:[^"]|"")*"/g;
const IDENTIFIER = /[A-Za-z_\\][\w.\\?]*/g;

/** The workbook's defined names, lower-cased, Excel's own (_xlnm.) aside. */
function definedNames(model: WorkbookModel): Set<string> {
  return new Set(
    (model.names ?? [])
      .filter((name) => !name.name.startsWith('_xlnm.'))
      .map((name) => name.name.toLowerCase()),
  );
}

/** Whether a formula is one whose inputs the dependency graph cannot see (UNTRACEABLE), or one that uses a defined name. */
export function untraceable(formula: string, names: ReadonlySet<string>): boolean {
  return UNTRACEABLE.test(formula) || usesName(formula, names);
}

/** Whether a formula uses one of the workbook's defined names. */
function usesName(formula: string, names: ReadonlySet<string>): boolean {
  if (!names.size) return false;
  for (const match of formula.replace(QUOTED, '').matchAll(IDENTIFIER))
    if (names.has(match[0].toLowerCase())) return true;
  return false;
}

/** Cells a formula reads, on one sheet. */
interface Area {
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** The workbook's defined names by lower-cased name (a name may be defined for several sheets). */
type NameIndex = Map<string, DefinedNameModel[]>;

function nameIndex(model: WorkbookModel): NameIndex {
  const index: NameIndex = new Map();
  for (const name of model.names ?? []) {
    if (name.name.startsWith('_xlnm.')) continue;
    const key = name.name.toLowerCase();
    index.set(key, [...(index.get(key) ?? []), name]);
  }
  return index;
}

/**
 * What a formula reads, for one the graph does not see through: the cells it
 * names; every cell of each table it names, or stands in when `at` is
 * given; and what each defined name it uses reads, in turn. Null when that
 * cannot be told: a computed reference, a name that uses itself, a table's
 * columns in a workbook whose tables are not known, an external workbook's
 * cell.
 */
function formulaReads(
  model: WorkbookModel,
  sheet: string,
  formula: string,
  at: { r: number; c: number } | undefined,
  names: NameIndex,
  using: ReadonlySet<string> = new Set(),
): Area[] | null {
  // INDIRECT of a constant address reads that address
  const resolved = formula.replace(
    /\bINDIRECT\s*\(\s*"((?:[^"]|"")*)"\s*\)/gi,
    (whole, inner: string) => {
      const refs = scanRefs(inner);
      return refs.length === 1 && refs[0].start === 0 && refs[0].end === inner.length
        ? inner
        : whole;
    },
  );
  // what is in a string is not a reference: ADDRESS(2,3,3,TRUE,"[Book1]Sheet1") reads nothing
  const bare = resolved.replace(QUOTED, '""');
  if (COMPUTED_REFERENCE.test(bare)) return null;
  const areas: Area[] = scanRefs(resolved).map((ref) => ({
    sheet: (ref.sheet ?? sheet).toLowerCase(),
    r1: ref.r1,
    c1: ref.c1,
    r2: ref.r2,
    c2: ref.c2,
  }));
  const text = formula.replace(QUOTED, '').toLowerCase();
  if (bare.includes('[')) {
    if (!model.tables) return null;
    let named = false;
    for (const table of model.tables) {
      const inside =
        !!at &&
        table.sheet.toLowerCase() === sheet.toLowerCase() &&
        at.r >= table.r1 &&
        at.r <= table.r2 &&
        at.c >= table.c1 &&
        at.c <= table.c2;
      if (!inside && !text.includes(`${table.name.toLowerCase()}[`)) continue;
      named = true;
      areas.push({ ...table, sheet: table.sheet.toLowerCase() });
    }
    if (!named) return null;
  }
  if (!names.size) return areas;
  for (const match of text.matchAll(IDENTIFIER)) {
    const definitions = names.get(match[0]);
    if (!definitions) continue;
    if (using.has(match[0])) return null;
    const inner = new Set([...using, match[0]]);
    for (const definition of definitions) {
      const scope = definition.scope ?? model.sheets[0]?.name ?? sheet;
      const reads = formulaReads(model, scope, definition.formula, undefined, names, inner);
      if (!reads) return null;
      areas.push(...reads);
    }
  }
  return areas;
}

/** The fed cells by sheet (lower-cased), as row and column. */
function bySheet(fed: ReadonlySet<string>): Map<string, Array<[number, number]>> {
  const out = new Map<string, Array<[number, number]>>();
  for (const key of fed) {
    const last = key.lastIndexOf('|');
    const middle = key.lastIndexOf('|', last - 1);
    const sheet = key.slice(0, middle);
    let cells = out.get(sheet);
    if (!cells) out.set(sheet, (cells = []));
    cells.push([Number(key.slice(middle + 1, last)), Number(key.slice(last + 1))]);
  }
  return out;
}

const reaches = (area: Area, fed: Map<string, Array<[number, number]>>): boolean =>
  (fed.get(area.sheet) ?? []).some(
    ([r, c]) => r >= area.r1 && r <= area.r2 && c >= area.c1 && c <= area.c2,
  );

/**
 * What the changed cells feed: through the engine's dependency graph; every
 * formula with a computed reference (any change may feed it); and each formula
 * the graph does not see through (a table's columns, an _xlfn. function, a
 * defined name, an array) once a cell it reads is changed or fed, with what
 * it feeds in turn, until nothing more is reached.
 */
function fedReaching(hf: HyperFormula, model: WorkbookModel, changed: Pos[]): Set<string> {
  const names = nameIndex(model);
  const nameSet = new Set(names.keys());
  const always: Pos[] = [];
  let waiting: Array<{ pos: Pos; reads: Area[] }> = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells)) {
      const formula = cell.formula;
      if (!formula) continue;
      const blind =
        cell.array ||
        COMPUTED_REFERENCE.test(formula) ||
        WRITTEN_REFERENCE.test(formula) ||
        usesName(formula, nameSet);
      if (!blind) continue;
      const pos = { sheet: sheet.name, r: cell.r, c: cell.c };
      const reads = formulaReads(model, sheet.name, formula, cell, names);
      if (reads) waiting.push({ pos, reads });
      else always.push(pos);
    }
  const fed = fedBy(hf, [...changed, ...always]);
  for (let grew = true; grew && waiting.length;) {
    grew = false;
    const fedCells = bySheet(fed);
    const still: typeof waiting = [];
    for (const item of waiting) {
      if (fed.has(positionKey(item.pos.sheet, item.pos.r, item.pos.c))) continue;
      if (!item.reads.some((area) => reaches(area, fedCells))) {
        still.push(item);
        continue;
      }
      for (const key of fedBy(hf, [item.pos])) fed.add(key);
      grew = true;
    }
    waiting = still;
  }
  return fed;
}

/** The formula cells `untraceable` finds, and the array formulas. */
export function untraceablePositions(model: WorkbookModel): Pos[] {
  const names = definedNames(model);
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells))
      if (cell.formula && (cell.array || untraceable(cell.formula, names)))
        out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  return out;
}

/**
 * Gives HyperFormula the workbook's defined names, each it accepts, scoped to
 * its sheet when it is a sheet's own; a name it refuses leaves the formulas
 * using it uncomputed (#NAME?), and so not recalculated.
 */
function addNames(hf: HyperFormula, model: WorkbookModel): void {
  const names = (model.names ?? []).filter(
    (name) => !name.name.startsWith('_xlnm.') && !name.formula.includes('#REF!'),
  );
  if (!names.length) return;
  hf.batch(() => {
    for (const name of names) {
      const scope = name.scope === undefined ? undefined : hf.getSheetId(name.scope);
      if (name.scope !== undefined && scope === undefined) continue;
      const expression = '=' + name.formula;
      try {
        if (hf.isItPossibleToAddNamedExpression(name.name, expression, scope))
          hf.addNamedExpression(name.name, expression, scope);
      } catch {
        // refused: formulas using it stay #NAME?, kept and marked as not recalculated
      }
    }
  });
}

/**
 * Whether the engine could not compute a formula: an array formula (it would
 * evaluate it as one value), a function whose results are known to differ
 * from Excel's, or an error Excel did not store for it. `calibrated`: the
 * engine reproduced Excel's stored value for this formula on the unchanged
 * inputs (`calibrate`), so only what calibration cannot see is left: the
 * differences that show on some inputs only (INPUT_DEPENDENT), and #VALUE! or
 * #NUM! on the new inputs. Otherwise, today's whole list: those, the
 * differences that show on any input (SEEN_BY_CALIBRATION), and #NAME? (a
 * function the engine does not implement) and #ERROR! (a formula it cannot
 * read). The oracle against Excel's stored values (recalc-excel.test.ts) holds
 * the classes.
 */
function cannotCompute(computed: unknown, cell: CellModel, calibrated = false): boolean {
  if (cell.array) return true;
  if (cell.formula && INPUT_DEPENDENT.test(cell.formula)) return true;
  if (!calibrated && cell.formula && SEEN_BY_CALIBRATION.test(cell.formula)) return true;
  if (!(computed instanceof DetailedCellError)) return false;
  if (computed.message === TOO_LONG) return false;
  // an error Excel does not have (#CYCLE!: a circular reference, which Excel may iterate)
  if (!EXCEL_ERRORS.has(computed.value)) return true;
  if (!(calibrated ? INPUT_ERRORS : DIVERGENT_ERRORS).has(computed.value)) return false;
  return !(isError(cell.value) && cell.value.error === computed.value);
}

/**
 * The errors the engine gives where Excel has a value or another error. A
 * #DIV/0!, #N/A, #REF! or #NULL! it computes is Excel's too.
 */
const DIVERGENT_ERRORS = new Set(['#NAME?', '#ERROR!', '#VALUE!', '#NUM!']);

/**
 * Of those, the ones that hang on the inputs, so a formula calibration found
 * computed as Excel computes it can still give one where Excel has a value: a
 * text where a number is taken, a range where Excel takes one cell.
 */
const INPUT_ERRORS = new Set(['#VALUE!', '#NUM!']);

/**
 * Functions the engine computes otherwise than Excel on some inputs only, so
 * calibration on the unchanged inputs cannot clear them, found by comparing
 * with the values Excel stored in real workbooks: the sums of squares
 * SUMX2MY2, SUMX2PY2 and SUMXMY2, DEVSQ and AVEDEV (Excel's error when their
 * ranges hold no number, the engine's 0), and T or CONCATENATE given a range
 * (Excel takes the cell in the formula's row or column, the engine the first
 * or all). A formula using one keeps Excel's value, marked as not recalculated
 * when a change feeds it.
 */
const INPUT_DEPENDENT =
  /(?<![\w.])(?:SUMX2MY2|SUMX2PY2|SUMXMY2|DEVSQ|AVEDEV)\(|(?<![\w.])(?:T|CONCATENATE)\([^)]*:/i;

/**
 * Functions the engine computes otherwise than Excel on any input, which
 * calibration sees (Excel's stored value is not reproduced): ISREF (always
 * FALSE in the engine) and ISLOGICAL of a constant. They count only where a
 * formula cannot be calibrated.
 */
const SEEN_BY_CALIBRATION = /(?<![\w.])(?:ISREF|ISLOGICAL)\(/i;

/** Functions whose value Excel stored at another moment: a formula using one, or fed by one, cannot be calibrated. */
const VOLATILE = /(?<![\w.])(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\(/i;

const STALE_SHOWN = 10;

/** Said wherever cells are marked not recalculated, naming them. */
export function notRecalculatedNotice(
  stale: Array<{ sheet: string; r: number; c: number }>,
): string {
  const names = stale
    .slice(0, STALE_SHOWN)
    .map((pos) => `${quoteSheetName(pos.sheet)}!${toA1(pos.r, pos.c)}`);
  const more = stale.length > STALE_SHOWN ? `, and ${stale.length - STALE_SHOWN} more` : '';
  const count = stale.length === 1 ? '1 formula' : `${stale.length} formulas`;
  return `${count} may be out of date: the engine cannot recalculate ${stale.length === 1 ? 'it' : 'them'} (${names.join(', ')}${more}). Excel recalculates ${stale.length === 1 ? 'it' : 'them'} when the file is opened.`;
}

/** The cells of a model marked not recalculated. */
export function staleCells(model: WorkbookModel): Pos[] {
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells))
      if (cell.stale) out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  return out;
}

/**
 * A stored version's model with the cells its write marked not recalculated
 * marked again: a file read back cannot tell which values Excel must still
 * compute, so the refs come from the write (`WriteOutcome.notRecalculated`,
 * as 'Sheet 1'!B4). The model is then treated as one straight from
 * `recalcModel` is, by the diff, the checks that read values, the merge and
 * the evidence. A ref whose cell no longer holds a formula, or is not in the
 * range a formula's array fills, is passed over; so is one naming a sheet the
 * model lacks. The model given is not changed.
 */
export function markNotRecalculated(model: WorkbookModel, refs: string[]): WorkbookModel {
  const wanted = new Map<string, Set<string>>();
  for (const ref of refs) {
    const bang = ref.lastIndexOf('!');
    if (bang < 1) continue;
    const quoted = ref.slice(0, bang);
    const sheet =
      quoted.startsWith("'") && quoted.endsWith("'") && quoted.length > 1
        ? quoted.slice(1, -1).replace(/''/g, "'")
        : quoted;
    let at: { r: number; c: number };
    try {
      at = parseA1(ref.slice(bang + 1).replace(/\$/g, ''));
    } catch {
      continue;
    }
    const key = sheet.toLowerCase();
    const cells = wanted.get(key) ?? new Set<string>();
    cells.add(cellKey(at.r, at.c));
    wanted.set(key, cells);
  }
  if (!wanted.size) return model;
  return {
    ...model,
    sheets: model.sheets.map((sheet) => {
      const keys = wanted.get(sheet.name.toLowerCase());
      if (!keys) return sheet;
      // the cells the sheet's array formulas fill, which hold Excel's values but no formula
      const filled = new Set<string>();
      for (const cell of Object.values(sheet.cells)) {
        if (!cell.formula || !cell.spill) continue;
        const range = parseRange(cell.spill);
        for (let r = range.r1; r <= range.r2; r++)
          for (let c = range.c1; c <= range.c2; c++) filled.add(cellKey(r, c));
      }
      let cells: SheetModel['cells'] | undefined;
      for (const key of keys) {
        const cell = sheet.cells[key];
        if (!cell || cell.stale || (!cell.formula && !filled.has(key))) continue;
        cells ??= { ...sheet.cells };
        cells[key] = { ...cell, stale: true };
      }
      return cells ? { ...sheet, cells } : sheet;
    }),
  };
}

/** A computed value as the model holds it. */
function modelValue(computed: unknown, cell: CellModel): CellValue {
  let value: CellValue;
  if (computed instanceof DetailedCellError) value = { error: computed.value };
  // Excel shows 0 for a formula pointing at an empty cell
  else if (computed === null || computed === undefined) value = 0;
  else value = computed as CellValue;
  // text longer than a cell holds: Excel shows #VALUE!
  if (typeof value === 'string' && value.length > MAX_TEXT) value = { error: '#VALUE!' };
  // a function HyperFormula does not implement (#NAME?), or a formula it cannot
  // read (#ERROR!, an error Excel does not have: references into tables,
  // functions saved with Excel's _xlfn. prefix): keep the value Excel cached
  if (
    isError(value) &&
    (value.error === '#NAME?' || value.error === '#ERROR!') &&
    !isError(cell.value)
  )
    value = cell.value;
  return value;
}

/**
 * Whether a computed value is the one Excel stored: numbers at the 15
 * significant digits Excel keeps, so a value it stored to the last bit
 * (0.30000000000000004) is kept rather than replaced by its rounding.
 */
function sameValue(a: CellValue, b: CellValue): boolean {
  if (a === b) return true;
  if (typeof a === 'number' && typeof b === 'number') return excelDigits(a) === excelDigits(b);
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false;
  return JSON.stringify(a) === JSON.stringify(b);
}

export interface RecalcOptions {
  /**
   * The cells that differ from the file whose stored values the model holds
   * (`changedFromMain`). Given, a formula none of them feeds keeps the value
   * Excel stored for it, even where the engine computes another: Excel
   * computed it from the same cells, and the engine does not implement all of
   * Excel (TEXT with day and month names, references into tables, XLOOKUP,
   * the last digits of some functions). Absent, every formula takes the
   * engine's value.
   */
  changed?: Pos[];
  /**
   * The version whose stored values the unchanged cells hold, to calibrate
   * against (`calibrate`). Given with `changed`, a formula a change feeds
   * is recalculated only when the engine, on that version's own inputs,
   * reproduces the value Excel stored for it there.
   */
  calibration?: Calibration;
}

/** The version a recalculated model was made from, and where its cells were in it. */
export interface Calibration {
  /** Main, or the file before an edit: its formulas' stored values are Excel's own */
  model: WorkbookModel;
  /**
   * Where the cell at (sheet, r, c) of the model recalculated is in `model`;
   * with `formula`, only when `model` holds that same formula there (its
   * references moved as the rows and columns moved). Undefined for a cell
   * `model` does not have.
   */
  origin(sheet: string, r: number, c: number, formula?: string): Pos | undefined;
}

/** What calibration found, by `positionKey` in the calibrating model. */
interface Verdicts {
  /** formulas whose stored value the engine reproduces from the same inputs */
  reproduced: Set<string>;
  /** formulas whose stored value it does not: it does not compute them as Excel does */
  failed: Set<string>;
}

/** A computed value as Excel would have stored it: an empty result is 0, an error its kind. */
function asStored(computed: unknown): CellValue {
  if (computed instanceof DetailedCellError) return { error: computed.value };
  if (computed === null || computed === undefined) return 0;
  return computed as CellValue;
}

/**
 * Calibration against Excel itself: the unchanged version is computed in
 * full, and each formula the changes feed there (and each the dependency
 * graph cannot see through) is held to the value Excel stored for it, to 15
 * significant digits. One with no stored value, an array formula, or one a
 * volatile function feeds (its stored value is of another moment) gets no
 * verdict, and today's rules. The instance is destroyed before the changed
 * model is built, so the two are never held at once.
 */
/** Whether a formula calls a volatile function, itself or through the defined names it uses. */
function volatileThroughNames(model: WorkbookModel): (formula: string) => boolean {
  const names = nameIndex(model);
  const volatileNames = new Set<string>();
  if (names.size) {
    // a name is volatile when its definition is, directly or through other names: to a fixed point
    let grew = true;
    while (grew) {
      grew = false;
      for (const [key, definitions] of names) {
        if (volatileNames.has(key)) continue;
        if (definitions.some((definition) => callsVolatile(definition.formula))) {
          volatileNames.add(key);
          grew = true;
        }
      }
    }
  }
  function callsVolatile(formula: string): boolean {
    if (VOLATILE.test(formula)) return true;
    if (!volatileNames.size) return false;
    const text = formula.replace(QUOTED, '').toLowerCase();
    for (const match of text.matchAll(IDENTIFIER)) if (volatileNames.has(match[0])) return true;
    return false;
  }
  return callsVolatile;
}

function calibrate(calibration: Calibration, changed: Pos[]): Verdicts | undefined {
  const original = calibration.model;
  if (!original.sheets.some((sheet) => Object.values(sheet.cells).some((cell) => cell.formula)))
    return undefined;
  const starts: Pos[] = [];
  for (const pos of changed) {
    const at = calibration.origin(pos.sheet, pos.r, pos.c);
    if (at) starts.push(at);
  }
  if (!starts.length) return undefined;
  const hf = buildEngine(original);
  try {
    const cone = fedReaching(hf, original, starts);
    const volatile: Pos[] = [];
    const isVolatile = volatileThroughNames(original);
    for (const sheet of original.sheets)
      for (const cell of Object.values(sheet.cells))
        if (cell.formula && isVolatile(cell.formula))
          volatile.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    const tainted = volatile.length ? fedBy(hf, volatile) : new Set<string>();
    const verdicts: Verdicts = { reproduced: new Set(), failed: new Set() };
    for (const sheet of original.sheets) {
      const id = must(hf.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`);
      for (const cell of Object.values(sheet.cells)) {
        if (!cell.formula || cell.array || cell.value === null || cell.value === undefined)
          continue;
        const key = positionKey(sheet.name, cell.r, cell.c);
        if (!cone.has(key) || tainted.has(key)) continue;
        const computed = asStored(hf.getCellValue({ sheet: id, row: cell.r - 1, col: cell.c - 1 }));
        const stored =
          typeof cell.value === 'object' && 'date' in cell.value
            ? calcValue(cell.value, !!original.date1904)
            : cell.value;
        const same =
          sameValue(computed, stored as CellValue) ||
          // an empty text and an empty result read alike
          ((computed === '' || computed === 0) && stored === '');
        (same ? verdicts.reproduced : verdicts.failed).add(key);
      }
    }
    return verdicts;
  } finally {
    hf.destroy();
  }
}

/** HyperFormula holding the model, its names given; the text budget set for it. */
function buildEngine(model: WorkbookModel): HyperFormula {
  countText();
  textLeft = { chars: TEXT_BUDGET - textHeld(model) };
  const sheets: Sheets = {};
  const quoted = new Map<string, string>();
  for (const sheet of model.sheets) sheets[sheet.name] = sheetGrid(sheet, quoted, !!model.date1904);
  const hf = HyperFormula.buildFromSheets(sheets, config(!!model.date1904));
  addNames(hf, model);
  return hf;
}

/** The cells of `changed` and the formula cells they feed, directly or not, by `positionKey`. */
function fedBy(hf: HyperFormula, changed: Pos[]): Set<string> {
  const fed = new Set(changed.map((pos) => positionKey(pos.sheet, pos.r, pos.c)));
  const ranges = new Set<string>();
  const pending: Array<SimpleCellAddress | SimpleCellRange> = [];
  for (const pos of changed) {
    const sheet = hf.getSheetId(pos.sheet);
    if (sheet !== undefined) pending.push({ sheet, row: pos.r - 1, col: pos.c - 1 });
  }
  for (let next = pending.pop(); next; next = pending.pop()) {
    for (const dependent of hf.getCellDependents(next)) {
      if ('start' in dependent) {
        const { start, end } = dependent;
        const key = `${start.sheet}:${start.row}:${start.col}:${end.row}:${end.col}`;
        if (ranges.has(key)) continue;
        ranges.add(key);
      } else {
        // a defined name's own vertex: what uses the name is fed through what the name reads (fedReaching)
        if (dependent.sheet < 0) continue;
        const key = positionKey(
          hf.getSheetName(dependent.sheet) ?? '',
          dependent.row + 1,
          dependent.col + 1,
        );
        if (fed.has(key)) continue;
        fed.add(key);
      }
      pending.push(dependent);
    }
  }
  return fed;
}

/**
 * Returns a new model with formula values recomputed. If the engine cannot
 * evaluate a function (#NAME?) the previous cached value is kept, and with
 * `options.changed` so is the value of every formula no change feeds; files we write
 * are also flagged so Excel recalculates fully on open. Beyond the formula
 * budget, or when the calculation engine fails, the model is returned as it
 * was with a notice saying so.
 */
export function recalcModel(model: WorkbookModel, options: RecalcOptions = {}): RecalcResult {
  const notice = recalcNotice(model);
  if (notice) return { model, changed: 0, notice };
  let hf: HyperFormula | undefined;
  try {
    const given = options.changed;
    const calibration = options.calibration;
    // first, and alone: the unchanged version, calibrated
    const verdicts = calibration && given?.length ? calibrate(calibration, given) : undefined;
    // what reading the file and calibrating left behind goes before the instance is built: the
    // build is the peak, and how much garbage it found held made it vary by 140 MB from run to run
    collectGarbage();
    hf = buildEngine(model);
    let changed = 0;
    const stale: Pos[] = [];
    /** What calibration said of a formula: undefined when it gave no verdict. */
    const verdictOf = (sheet: string, cell: CellModel): keyof Verdicts | undefined => {
      if (!verdicts || !calibration || !cell.formula) return undefined;
      const at = calibration.origin(sheet, cell.r, cell.c, cell.formula);
      if (!at) return undefined;
      const key = positionKey(at.sheet, at.r, at.c);
      if (verdicts.failed.has(key)) return 'failed';
      return verdicts.reproduced.has(key) ? 'reproduced' : undefined;
    };
    // worked out only when needed: what the changes feed, and every formula the dependency graph cannot see through
    let fed: Set<string> | undefined;
    const isFed = (sheet: string, cell: CellModel): boolean => {
      if (!given) return true;
      if (!given.length) return false;
      fed ??= fedReaching(must(hf, 'the calculation engine'), model, given);
      return fed.has(positionKey(sheet, cell.r, cell.c));
    };
    const engine = must(hf, 'the calculation engine');
    const valueOf = (sheet: SheetModel, cell: CellModel): unknown =>
      engine.getCellValue({
        sheet: must(engine.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`),
        row: cell.r - 1,
        col: cell.c - 1,
      });
    // the formulas a change may feed that the engine cannot compute, and the cells an array of them fills
    const blockedFrom: Pos[] = [];
    for (const sheet of model.sheets)
      for (const cell of Object.values(sheet.cells)) {
        if (!cell.formula || !isFed(sheet.name, cell)) continue;
        const verdict = verdictOf(sheet.name, cell);
        // the engine did not reproduce Excel's value from the unchanged inputs: it keeps Excel's
        // with precision as displayed Excel rounds what each cell shows first: the engine does not
        if (
          verdict !== 'failed' &&
          !model.precisionAsDisplayed &&
          !cannotCompute(valueOf(sheet, cell), cell, verdict === 'reproduced')
        )
          continue;
        blockedFrom.push({ sheet: sheet.name, r: cell.r, c: cell.c });
        if (!cell.spill) continue;
        const range = parseRange(cell.spill);
        for (let r = range.r1; r <= range.r2; r++)
          for (let c = range.c1; c <= range.c2; c++)
            if (r !== cell.r || c !== cell.c) blockedFrom.push({ sheet: sheet.name, r, c });
      }
    // what those feed is computed from values that may be out of date: it keeps Excel's, marked, too
    const blocked = blockedFrom.length ? fedBy(engine, blockedFrom) : new Set<string>();
    const out: WorkbookModel = { ...model, sheets: [] };
    for (const sheet of model.sheets) {
      const cells = { ...sheet.cells };
      for (const [key, cell] of Object.entries(sheet.cells)) {
        if (blocked.has(positionKey(sheet.name, cell.r, cell.c))) {
          // Excel's value is kept; marked, so it never looks current (a cell an array fills among them)
          cells[key] = { ...cell, stale: true };
          stale.push({ sheet: sheet.name, r: cell.r, c: cell.c });
          continue;
        }
        // a formula no change feeds keeps the value Excel stored
        if (!cell.formula || !isFed(sheet.name, cell)) continue;
        const computed = valueOf(sheet, cell);
        if (cannotCompute(computed, cell, verdictOf(sheet.name, cell) === 'reproduced')) continue;
        const value = modelValue(computed, cell);
        // a date is the serial number the engine computes
        const stored =
          cell.value !== null && typeof cell.value === 'object' && 'date' in cell.value
            ? calcValue(cell.value, !!model.date1904)
            : cell.value;
        if (sameValue(value, stored as CellValue)) continue;
        changed++;
        cells[key] = { ...cell, value, text: formatValue(value, cell.numFmt) };
      }
      out.sheets.push({ ...sheet, cells });
    }
    return stale.length ? { model: out, changed, stale } : { model: out, changed };
  } catch (error) {
    const failed = error instanceof TooMuchText ? RECALC_TOO_MUCH_TEXT : RECALC_FAILED;
    return { model, changed: 0, notice: failed };
  } finally {
    textLeft = null;
    hf?.destroy();
  }
}
