/**
 * SUBTOTAL and AGGREGATE skip the cells of their ranges that hold a subtotal
 * of their own, so a grand total over group subtotals counts each number
 * once (the tenth review, must 2). HyperFormula does not: it summed B1:B4
 * with B4 =SUBTOTAL(9,B1:B3) to 12, where Excel gives 6. What such a
 * function reads hangs on what formula each cell in its range holds, so it
 * is never given to HyperFormula as it stands: each range it reads written
 * out is split into the pieces around the cells Excel skips, which
 * SUBTOTAL(9,B1:B3,B5:B8) and AGGREGATE(9,0,…) take as one list; and where
 * that cannot be done exactly the formula is `unclear`, marked rather than
 * computed.
 *
 * - SUBTOTAL, any function number, skips each cell whose formula calls
 *   SUBTOTAL. A cell calling AGGREGATE in its range makes it unclear.
 * - AGGREGATE with option 0 to 3 skips each cell whose formula calls
 *   SUBTOTAL or AGGREGATE; 4 to 7 skip none. An option that is not a number
 *   written out is unclear where such a cell is in its range, and so is the
 *   array form (functions 14 to 19), whose array cannot be split.
 * - A range given otherwise than written out (a name, OFFSET, INDIRECT, a 3-D
 *   reference) is unclear where such a cell may be in it.
 */
import { colToLetters, lettersToCol, MAX_COL, MAX_ROW } from './a1';
import { FormulaReader } from './reads';
import { functionCalls } from './stored-form';
import { positionKey, type SheetModel, type WorkbookModel, cellList } from './types';

/** A range written out, on another sheet too: cells, whole columns or whole rows. */
const WRITTEN = new RegExp(
  String.raw`^\s*((?:'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.\\]*)!)?` +
    String.raw`(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?|\$?([A-Z]{1,3}):\$?([A-Z]{1,3})|\$?(\d+):\$?(\d+))\s*$`,
  'iu',
);

interface Area {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Where a call's arguments are: each one's text and where it starts, and the closing bracket. */
function argumentsAt(
  formula: string,
  open: number,
): { args: Array<{ text: string; at: number }>; close: number } {
  const args: Array<{ text: string; at: number }> = [];
  let depth = 0;
  let from = open + 1;
  for (let i = open + 1; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      for (i++; i < formula.length; i++)
        if (formula[i] === ch) {
          if (formula[i + 1] !== ch) break;
          i++;
        }
    } else if (ch === '[') {
      let open2 = 0;
      for (; i < formula.length; i++) {
        if (formula[i] === "'") i++;
        else if (formula[i] === '[') open2++;
        else if (formula[i] === ']' && --open2 === 0) break;
      }
    } else if (ch === '(' || ch === '{') depth++;
    else if ((ch === ')' || ch === '}') && depth > 0) depth--;
    else if (ch === ')') {
      args.push({ text: formula.slice(from, i), at: from });
      return { args, close: i };
    } else if (ch === ',' && depth === 0) {
      args.push({ text: formula.slice(from, i), at: from });
      from = i + 1;
    }
  }
  return { args, close: formula.length };
}

/** A sheet's name as a prefix gives it: unquoted, '' inside one quoted is one quote. */
const sheetOfPrefix = (prefix: string): string =>
  prefix.startsWith("'") ? prefix.slice(1, -2).replace(/''/g, "'") : prefix.slice(0, -1);

/** A range written out: its sheet (the formula's own when none is named) and its area. */
function writtenRange(
  text: string,
  own: string,
): { sheet: string; prefix: string; area: Area } | undefined {
  const match = WRITTEN.exec(text);
  if (!match) return undefined;
  const prefix = match[1] ?? '';
  const sheet = prefix ? sheetOfPrefix(prefix) : own;
  let area: Area;
  if (match[2]) {
    const [c1, r1] = [lettersToCol(match[2].toUpperCase()), Number(match[3])];
    const [c2, r2] = match[4] ? [lettersToCol(match[4].toUpperCase()), Number(match[5])] : [c1, r1];
    area = {
      r1: Math.min(r1, r2),
      c1: Math.min(c1, c2),
      r2: Math.max(r1, r2),
      c2: Math.max(c1, c2),
    };
  } else if (match[6]) {
    const [a, b] = [lettersToCol(match[6].toUpperCase()), lettersToCol(match[7].toUpperCase())];
    area = { r1: 1, c1: Math.min(a, b), r2: MAX_ROW, c2: Math.max(a, b) };
  } else {
    const [a, b] = [Number(match[8]), Number(match[9])];
    area = { r1: Math.min(a, b), c1: 1, r2: Math.max(a, b), c2: MAX_COL };
  }
  return { sheet, prefix, area };
}

/** The rectangles of `area` left when the cells `skipped` are taken out, row band by row band. */
function piecesAround(area: Area, skipped: Array<{ r: number; c: number }>): Area[] {
  const byRow = new Map<number, number[]>();
  for (const cell of skipped) {
    const columns = byRow.get(cell.r);
    if (columns) columns.push(cell.c);
    else byRow.set(cell.r, [cell.c]);
  }
  const rows = [...byRow.keys()].toSorted((a, b) => a - b);
  const out: Area[] = [];
  let from = area.r1;
  for (const r of rows) {
    if (r > from) out.push({ r1: from, c1: area.c1, r2: r - 1, c2: area.c2 });
    let c = area.c1;
    for (const skip of (byRow.get(r) ?? []).toSorted((a, b) => a - b)) {
      if (skip > c) out.push({ r1: r, c1: c, r2: r, c2: skip - 1 });
      c = skip + 1;
    }
    if (c <= area.c2) out.push({ r1: r, c1: c, r2: r, c2: area.c2 });
    from = r + 1;
  }
  if (from <= area.r2) out.push({ r1: from, c1: area.c1, r2: area.r2, c2: area.c2 });
  return out;
}

const written = (area: Area): string => {
  const from = `${colToLetters(area.c1)}${area.r1}`;
  const to = `${colToLetters(area.c2)}${area.r2}`;
  return from === to ? from : `${from}:${to}`;
};

/** The cells of each sheet (lower-cased) whose formula calls SUBTOTAL, and AGGREGATE. */
interface Holders {
  subtotal: Map<string, Array<{ r: number; c: number }>>;
  aggregate: Map<string, Array<{ r: number; c: number }>>;
}

function holdersOf(model: WorkbookModel): Holders | undefined {
  const holders: Holders = { subtotal: new Map(), aggregate: new Map() };
  let any = false;
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      if (!cell.formula || !/SUBTOTAL|AGGREGATE/i.test(cell.formula)) continue;
      const names = new Set(functionCalls(cell.formula).map((call) => call.name));
      for (const kind of ['subtotal', 'aggregate'] as const)
        if (names.has(kind.toUpperCase())) {
          const key = sheet.name.toLowerCase();
          const list = holders[kind].get(key);
          if (list) list.push({ r: cell.r, c: cell.c });
          else holders[kind].set(key, [{ r: cell.r, c: cell.c }]);
          any = true;
        }
    }
  return any ? holders : undefined;
}

const inside = (cell: { r: number; c: number }, area: Area): boolean =>
  cell.r >= area.r1 && cell.r <= area.r2 && cell.c >= area.c1 && cell.c <= area.c2;

/**
 * The model as HyperFormula is to compute it: each SUBTOTAL and AGGREGATE
 * reading a range that holds a subtotal Excel skips, with that range split
 * around it; and the formulas whose skipping cannot be written so, by
 * `positionKey`, to be marked. The model itself when nothing needs it.
 */
export function skippingNestedSubtotals(model: WorkbookModel): {
  model: WorkbookModel;
  unclear: Set<string>;
} {
  const unclear = new Set<string>();
  const holders = holdersOf(model);
  if (!holders) return { model, unclear };
  let reader: FormulaReader | undefined;
  const sheets = model.sheets.map((sheet): SheetModel => {
    let cells: SheetModel['cells'] | undefined;
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell.formula || !/SUBTOTAL|AGGREGATE/i.test(cell.formula)) continue;
      const self = { r: cell.r, c: cell.c };
      /** what a range holds that the call would skip, or must not: the cells, and whether one makes it unclear */
      const within = (
        sheetName: string,
        area: Area,
        skips: Array<keyof Holders>,
        unclearIf: Array<keyof Holders>,
      ): { skipped: Array<{ r: number; c: number }>; unclear: boolean } => {
        const key2 = sheetName.toLowerCase();
        const pick = (kind: keyof Holders) =>
          (holders[kind].get(key2) ?? []).filter(
            (held) =>
              inside(held, area) &&
              !(key2 === sheet.name.toLowerCase() && held.r === self.r && held.c === self.c),
          );
        return {
          skipped: skips.flatMap(pick),
          unclear: unclearIf.some((kind) => pick(kind).length > 0),
        };
      };
      let formula = cell.formula;
      let marked = false;
      // last call first, so the places of those before it stand
      for (const call of functionCalls(cell.formula).toReversed()) {
        if (call.name !== 'SUBTOTAL' && call.name !== 'AGGREGATE') continue;
        const { args } = argumentsAt(formula, call.end);
        let refs = args.slice(1);
        let skips: Array<keyof Holders> = ['subtotal'];
        let unclearIf: Array<keyof Holders> = ['aggregate'];
        if (call.name === 'AGGREGATE') {
          const fn = Number(args[0]?.text.trim());
          const option = Number(args[1]?.text.trim());
          refs = args.slice(2);
          if (/^\s*[4-7]\s*$/.test(args[1]?.text ?? '')) continue;
          const known = /^\s*[0-3]\s*$/.test(args[1]?.text ?? '') && Number.isInteger(option);
          skips = known && !(fn >= 14 && fn <= 19) ? ['subtotal', 'aggregate'] : [];
          unclearIf = skips.length ? [] : ['subtotal', 'aggregate'];
          if (fn >= 14 && fn <= 19) refs = args.slice(2, 3);
        }
        // last argument first, for the same reason
        for (const arg of refs.toReversed()) {
          const range = writtenRange(arg.text, sheet.name);
          if (!range) {
            // read otherwise: unclear where a cell it would skip may be in it
            reader ??= new FormulaReader(model);
            const reading = reader.read(sheet.name, arg.text, cell);
            const kinds = [...skips, ...unclearIf];
            const reached = reading
              ? reading.areas.some((area) => within(area.sheet, area, kinds, []).skipped.length > 0)
              : kinds.some((kind) => holders[kind].size > 0);
            if (reached) marked = true;
            continue;
          }
          const found = within(range.sheet, range.area, skips, unclearIf);
          if (found.unclear) marked = true;
          if (!found.skipped.length) continue;
          const pieces = piecesAround(range.area, found.skipped);
          // a range of nothing but subtotals: what it gives (0, or #DIV/0! for an average) is not written out here
          if (!pieces.length) {
            marked = true;
            continue;
          }
          const text = pieces.map((piece) => range.prefix + written(piece)).join(',');
          formula = formula.slice(0, arg.at) + text + formula.slice(arg.at + arg.text.length);
        }
      }
      if (marked) unclear.add(positionKey(sheet.name, cell.r, cell.c));
      if (formula === cell.formula) continue;
      cells ??= { ...sheet.cells };
      cells[key] = { ...cell, formula };
    }
    return cells ? { ...sheet, cells } : sheet;
  });
  return { model: { ...model, sheets }, unclear };
}
