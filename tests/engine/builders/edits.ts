/**
 * The cells after a value is typed at (r, c), as Excel has them when that
 * cell is in the way of a dynamic array's results (its spill range, not its
 * own cell): the formula's cell shows #SPILL! and its other results are gone.
 */
function blockSpill(
  cells: Record<string, CellModel>,
  r: number,
  c: number,
): Record<string, CellModel> {
  const anchor = Object.values(cells).find((cell) => {
    if (!cell.formula || !cell.spill || (cell.r === r && cell.c === c)) return false;
    const range = parseRange(cell.spill);
    return r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2;
  });
  if (!anchor?.spill) return cells;
  const range = parseRange(anchor.spill);
  const out = { ...cells };
  for (let row = range.r1; row <= range.r2; row++)
    for (let col = range.c1; col <= range.c2; col++)
      if (row !== anchor.r || col !== anchor.c) delete out[cellKey(row, col)];
  out[cellKey(anchor.r, anchor.c)] = { ...anchor, value: { error: '#SPILL!' }, text: '#SPILL!' };
  return out;
}

/**
 * Edits a person makes in Excel, made at the model level: a value typed, a
 * row or column inserted or deleted, a sheet added or deleted, a defined name
 * pointed elsewhere. For tests that generate them (recalc-oracle,
 * writers-accept).
 */
import { parseRange, toA1 } from '../../../src/engine/xlsx/a1';
import { AxisMap, transformFormula, type SheetTransform } from '../../../src/engine/xlsx/formula';
import { axisMapFromOrigins, type Origin } from '../../../src/engine/xlsx/plan';
import {
  cellKey,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from '../../../src/engine/xlsx/types';

export type Edit =
  | { kind: 'value'; sheet: number; r: number; c: number; value: number }
  | { kind: 'insert' | 'delete'; axis: 'row' | 'col'; sheet: number; at: number }
  | { kind: 'addSheet' }
  | { kind: 'deleteSheet'; sheet: number }
  | { kind: 'name'; row: number };

/** The kinds of edit the oracle generates, for the report. */
export const EDIT_KINDS = [
  'value typed over a cell (a constant or a formula)',
  'row inserted',
  'row deleted',
  'column inserted',
  'column deleted',
  'sheet added (with formulas reading the others)',
  'sheet deleted',
  'defined name pointed at another cell',
];

const identity = (name: string): SheetTransform => ({
  newName: name,
  rows: AxisMap.identity(),
  cols: AxisMap.identity(),
});

/**
 * A sheet's column widths and merged ranges moved through `rows` and `cols`
 * (old position to new): a width goes with its column, a merge keeps the
 * lines of it that survive; one all of whose rows or columns are gone goes.
 */
function movedLayout(
  sheet: Pick<SheetModel, 'colWidths' | 'merges'>,
  rows: AxisMap,
  cols: AxisMap,
): Pick<SheetModel, 'colWidths' | 'merges'> {
  const out: Pick<SheetModel, 'colWidths' | 'merges'> = {};
  if (sheet.colWidths) {
    const widths: Record<number, number> = {};
    for (const [col, width] of Object.entries(sheet.colWidths)) {
      const there = cols.get(Number(col));
      if (there !== null) widths[there] = width;
    }
    out.colWidths = widths;
  }
  const merges: string[] = [];
  for (const merge of sheet.merges ?? []) {
    const { r1, c1, r2, c2 } = parseRange(merge);
    const top = rows.rangeStart(r1, r2);
    const bottom = rows.rangeEnd(r1, r2);
    const left = cols.rangeStart(c1, c2);
    const right = cols.rangeEnd(c1, c2);
    if (top === null || bottom === null || left === null || right === null) continue;
    if (top === bottom && left === right) continue;
    merges.push(`${toA1(top, left)}:${toA1(bottom, right)}`);
  }
  if (merges.length) out.merges = merges;
  return out;
}

/** `model` with every cell and formula moved as \`transforms\` says (absent: the sheet stays as it is). */
function moved(model: WorkbookModel, transforms: Map<string, SheetTransform>): WorkbookModel {
  const lookup = (name: string) =>
    transforms.get(name.toLowerCase()) ??
    (model.sheets.some((sheet) => sheet.name.toLowerCase() === name.toLowerCase())
      ? identity(name)
      : undefined);
  const sheets: SheetModel[] = [];
  for (const sheet of model.sheets) {
    const transform = lookup(sheet.name);
    if (!transform?.newName) continue;
    const cells: Record<string, CellModel> = {};
    let rowCount = 0;
    let colCount = 0;
    for (const cell of Object.values(sheet.cells)) {
      const r = transform.rows.get(cell.r);
      const c = transform.cols.get(cell.c);
      if (!r || !c) continue;
      const out: CellModel = { ...cell, r, c };
      if (cell.formula) out.formula = transformFormula(cell.formula, sheet.name, lookup);
      // an array formula's range moves with it, as Excel moves it
      if (cell.spill) {
        const { r1, c1, r2, c2 } = parseRange(cell.spill);
        const [top, bottom] = [transform.rows.rangeStart(r1, r2), transform.rows.rangeEnd(r1, r2)];
        const [left, right] = [transform.cols.rangeStart(c1, c2), transform.cols.rangeEnd(c1, c2)];
        if (top !== null && bottom !== null && left !== null && right !== null)
          out.spill = `${toA1(top, left)}:${toA1(bottom, right)}`;
      }
      cells[cellKey(r, c)] = out;
      rowCount = Math.max(rowCount, r);
      colCount = Math.max(colCount, c);
    }
    const layout = movedLayout(sheet, transform.rows, transform.cols);
    // merges none of which survive are none, not the old ones
    sheets.push({ ...sheet, cells, rowCount, colCount, ...layout, merges: layout.merges });
  }
  const first = model.sheets[0]?.name ?? '';
  const names = model.names?.map((name) => ({
    ...name,
    formula: transformFormula(name.formula, name.scope ?? first, lookup),
  }));
  // tables move with their cells, as Excel moves them; one whose sheet or cells are all gone goes
  const tables = model.tables?.flatMap((table) => {
    const to = lookup(table.sheet);
    if (!to?.newName) return [];
    const [r1, r2] = [to.rows.rangeStart(table.r1, table.r2), to.rows.rangeEnd(table.r1, table.r2)];
    const [c1, c2] = [to.cols.rangeStart(table.c1, table.c2), to.cols.rangeEnd(table.c1, table.c2)];
    if (r1 === null || r2 === null || c1 === null || c2 === null) return [];
    return [{ ...table, sheet: to.newName, r1, r2, c1, c2 }];
  });
  const out = names ? { ...model, sheets, names } : { ...model, sheets };
  return tables ? { ...out, tables } : out;
}

/** Lines 1..length with one inserted before \`at\`, or \`at\` deleted. */
function axisEdit(kind: 'insert' | 'delete', at: number, length: number): AxisMap {
  const origins: Origin[] = [];
  for (let line = 1; line <= Math.max(length, at); line++) {
    if (kind === 'insert' && line === at) origins.push({});
    if (kind === 'delete' && line === at) continue;
    origins.push({ main: line });
  }
  return axisMapFromOrigins(origins, 'main', Math.max(length, at));
}

/** The workbook after one edit, made at the model level as a person's edit in Excel would be. */
export function applyEdit(model: WorkbookModel, edit: Edit): WorkbookModel {
  const sheetAt = (index: number) => model.sheets[index % model.sheets.length];
  switch (edit.kind) {
    case 'value': {
      const sheet = sheetAt(edit.sheet);
      // typing over a cell keeps its format, as in Excel
      const was = sheet.cells[cellKey(edit.r, edit.c)];
      const cells = {
        ...blockSpill(sheet.cells, edit.r, edit.c),
        [cellKey(edit.r, edit.c)]: {
          r: edit.r,
          c: edit.c,
          value: edit.value,
          ...(was?.numFmt === undefined ? {} : { numFmt: was.numFmt }),
          ...(was?.styleKey === undefined ? {} : { styleKey: was.styleKey }),
        },
      };
      const changed = {
        ...sheet,
        cells,
        rowCount: Math.max(sheet.rowCount, edit.r),
        colCount: Math.max(sheet.colCount, edit.c),
      };
      return { ...model, sheets: model.sheets.map((other) => (other === sheet ? changed : other)) };
    }
    case 'insert':
    case 'delete': {
      const sheet = sheetAt(edit.sheet);
      const length = edit.axis === 'row' ? sheet.rowCount : sheet.colCount;
      const map = axisEdit(edit.kind, edit.at, length);
      const transform: SheetTransform = {
        newName: sheet.name,
        rows: edit.axis === 'row' ? map : AxisMap.identity(),
        cols: edit.axis === 'col' ? map : AxisMap.identity(),
      };
      return moved(model, new Map([[sheet.name.toLowerCase(), transform]]));
    }
    case 'addSheet': {
      const first = model.sheets[0].name.replace(/'/g, "''");
      const added: SheetModel = {
        name: `Added${model.sheets.length}`,
        rowCount: 2,
        colCount: 2,
        cells: {
          '1:1': { r: 1, c: 1, value: 7 },
          '1:2': { r: 1, c: 2, formula: `SUM('${first}'!A:A)+A1`, value: 0 },
          '2:2': { r: 2, c: 2, formula: `ROW()+B1`, value: 0 },
        },
      };
      return { ...model, sheets: [...model.sheets, added] };
    }
    case 'deleteSheet': {
      if (model.sheets.length < 2) return model;
      const gone = sheetAt(edit.sheet);
      return moved(
        model,
        new Map([[gone.name.toLowerCase(), { ...identity(gone.name), newName: null }]]),
      );
    }
    case 'name': {
      const names = model.names?.map((name) =>
        name.name === 'Rate' ? { ...name, formula: `S!$A$${edit.row}` } : name,
      );
      return names ? { ...model, names } : model;
    }
  }
}
