/**
 * Edits a person makes in Excel, made at the model level: a value typed, a
 * row or column inserted or deleted, a sheet added or deleted, a defined name
 * pointed elsewhere. For tests that generate them (recalc-oracle,
 * writers-accept).
 */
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
      cells[cellKey(r, c)] = out;
      rowCount = Math.max(rowCount, r);
      colCount = Math.max(colCount, c);
    }
    sheets.push({ ...sheet, cells, rowCount, colCount });
  }
  const first = model.sheets[0]?.name ?? '';
  const names = model.names?.map((name) => ({
    ...name,
    formula: transformFormula(name.formula, name.scope ?? first, lookup),
  }));
  return names ? { ...model, sheets, names } : { ...model, sheets };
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
        ...sheet.cells,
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
