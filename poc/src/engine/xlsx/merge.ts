/**
 * Three-way merge of workbooks: base (common starting point), main, branch (draft).
 *
 * Structure first, then cells:
 *  - sheets: added/removed/renamed on either side; delete-vs-edit and
 *    rename-vs-rename are conflicts;
 *  - rows/columns: insertions from both sides are interleaved at their position
 *    relative to base rows; a deletion on one side wins unless the other side
 *    edited that row/column, which is a conflict;
 *  - cells: compared in merged coordinates (formulas rewritten for every
 *    structural change on both sides). One side changed -> take it; both changed
 *    to the same thing -> take it; both changed differently -> conflict.
 *
 * Cached values are recalculated afterwards (see recalc.ts).
 */
import { toA1, colToLetters } from './a1';
import { buildDiffContext, diffWorkbooks, rowLabel, colLabel, type DiffContext, type WorkbookDiff } from './diff';
import { AxisMap, canonicalFormula, transformFormula, type SheetTransform } from './formula';
import { recalcModel } from './recalc';
import { cellKey, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from './types';
import { formatValue, parseUserInput, valuesEqual, valueToString } from './values';
import { sheetSimilarity } from './diff';

export type Side = 'main' | 'branch';
export type SourceSide = Side | 'base';

export interface ConflictVersion {
  exists: boolean;
  text: string;
  formula?: string;
  address?: string;
  detail?: string;
}

export interface ConflictOption {
  key: string;
  label: string;
}

export interface MergeConflict {
  id: string;
  kind: 'cell' | 'row-delete-edit' | 'col-delete-edit' | 'sheet-delete-edit' | 'sheet-rename' | 'sheet-add-add';
  sheet: string;
  location: string;
  label?: string;
  description: string;
  base?: ConflictVersion;
  main?: ConflictVersion;
  branch?: ConflictVersion;
  options: ConflictOption[];
  allowCustom: boolean;
  /** Resolution applied (if one was supplied). */
  resolution?: string;
}

/** conflict id -> 'main' | 'branch' | 'base' | 'keep' | 'delete' | 'custom:<typed input>' */
export type Resolutions = Record<string, string>;

export interface Origin { base?: number; main?: number; branch?: number }

export interface PlanSheet {
  name: string;
  kind: 'three-way' | Side;
  baseName?: string; mainName?: string; branchName?: string;
  rows: Origin[];
  cols: Origin[];
  /** merged cell key -> where to copy visual style from */
  styleFrom: Record<string, { side: SourceSide; r: number; c: number }>;
}

export interface MergePlan { sheets: PlanSheet[] }

export interface MergeResult {
  model: WorkbookModel;
  plan: MergePlan;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: { fromMain: number; fromBranch: number; both: number; rowsInserted: number; rowsDeleted: number };
  /** cells (merged coordinates) whose content each side changed, for interaction warnings */
  changedBy: { main: Array<{ sheet: string; r: number; c: number }>; branch: Array<{ sheet: string; r: number; c: number }> };
  diffMain: WorkbookDiff;
  diffBranch: WorkbookDiff;
}

type Content = { k: 'e' } | { k: 'f'; f: string } | { k: 'v'; v: CellValue };

function isEmpty(c: CellModel | undefined) {
  return !c || (!c.formula && (c.value === null || c.value === ''));
}

function contentEq(a: Content, b: Content): boolean {
  if (a.k !== b.k) return false;
  if (a.k === 'e') return true;
  if (a.k === 'f') return a.f === (b as { f: string }).f;
  return valuesEqual(a.v, (b as { v: CellValue }).v);
}

interface SideInfo {
  wb: WorkbookModel;
  lookup: (name: string) => SheetTransform | undefined;
}

export interface MergeOptions {
  recalc?: boolean;
}

export function mergeWorkbooks(
  base: WorkbookModel, main: WorkbookModel, branch: WorkbookModel,
  resolutions: Resolutions = {}, opts: MergeOptions = {},
): MergeResult {
  const ctxM = buildDiffContext(base, main);
  const ctxT = buildDiffContext(base, branch);
  const dM = diffWorkbooks(base, main, ctxM);
  const dT = diffWorkbooks(base, branch, ctxT);
  const conflicts: MergeConflict[] = [];
  const resolve = (c: MergeConflict, fallback: string): string => {
    const r = resolutions[c.id];
    if (r !== undefined) c.resolution = r;
    conflicts.push(c);
    return r ?? fallback;
  };

  const sideIdx = (ctx: DiffContext, baseIdx: number) => ctx.match.pairs.find((p) => p.a === baseIdx)?.b ?? null;
  const sheetDiffFor = (d: WorkbookDiff, baseName: string) => d.sheets.find((s) => s.oldName === baseName);
  const edited = (d: WorkbookDiff, baseName: string) => {
    const s = sheetDiffFor(d, baseName);
    if (!s) return false;
    const c = s.counts;
    return s.status === 'renamed' || c.input + c.formula + c.format + c.rowsInserted + c.rowsDeleted + c.colsInserted + c.colsDeleted > 0;
  };

  // ------------------------------------------------------------ sheets
  interface Pending {
    name: string; kind: PlanSheet['kind']; baseIdx?: number; mainIdx?: number; branchIdx?: number; order: number;
  }
  const pending: Pending[] = [];
  base.sheets.forEach((bs, i) => {
    const m = sideIdx(ctxM, i), t = sideIdx(ctxT, i);
    if (m === null && t === null) return;
    if (m === null || t === null) {
      const deletedBy: Side = m === null ? 'main' : 'branch';
      const other: Side = deletedBy === 'main' ? 'branch' : 'main';
      const otherEdited = edited(other === 'main' ? dM : dT, bs.name);
      if (!otherEdited) return; // clean deletion
      const otherSheet = other === 'main' ? main.sheets[m!] : branch.sheets[t!];
      const choice = resolve({
        id: `sheet|${bs.name}`, kind: 'sheet-delete-edit', sheet: bs.name, location: 'Whole sheet',
        description: `${deletedBy === 'main' ? 'Main' : 'This draft'} deleted the sheet “${bs.name}”, but ${other === 'main' ? 'Main' : 'this draft'} changed it.`,
        base: { exists: true, text: 'Sheet present' },
        main: { exists: m !== null, text: m !== null ? 'Sheet kept and edited' : 'Sheet deleted' },
        branch: { exists: t !== null, text: t !== null ? 'Sheet kept and edited' : 'Sheet deleted' },
        options: [
          { key: 'delete', label: 'Delete the sheet' },
          { key: 'keep', label: `Keep the sheet with ${other === 'main' ? 'Main' : 'the draft'}’s edits` },
        ],
        allowCustom: false,
      }, 'delete');
      if (choice === 'keep') {
        pending.push({ name: otherSheet.name, kind: other, mainIdx: m ?? undefined, branchIdx: t ?? undefined, order: m ?? 1000 + i });
      }
      return;
    }
    const mName = main.sheets[m].name, tName = branch.sheets[t].name;
    let name = mName !== bs.name ? mName : tName;
    if (mName !== bs.name && tName !== bs.name && mName !== tName) {
      const choice = resolve({
        id: `rename|${bs.name}`, kind: 'sheet-rename', sheet: bs.name, location: 'Sheet name',
        description: `Both sides renamed the sheet “${bs.name}” differently.`,
        base: { exists: true, text: bs.name }, main: { exists: true, text: mName }, branch: { exists: true, text: tName },
        options: [{ key: 'main', label: `Use “${mName}”` }, { key: 'branch', label: `Use “${tName}”` }],
        allowCustom: true,
      }, 'main');
      name = choice === 'branch' ? tName : choice.startsWith('custom:') ? choice.slice(7) || mName : mName;
    }
    pending.push({ name, kind: 'three-way', baseIdx: i, mainIdx: m, branchIdx: t, order: m });
  });
  // sheets added on one side
  const addedM = ctxM.match.pairs.filter((p) => p.a === null).map((p) => p.b!);
  const addedT = ctxT.match.pairs.filter((p) => p.a === null).map((p) => p.b!);
  for (const m of addedM) pending.push({ name: main.sheets[m].name, kind: 'main', mainIdx: m, order: m });
  for (const t of addedT) {
    const ts = branch.sheets[t];
    const clash = pending.find((p) => p.name.toLowerCase() === ts.name.toLowerCase());
    if (clash) {
      if (clash.kind === 'main' && sheetSimilarity(main.sheets[clash.mainIdx!], ts) === 1) continue; // same sheet added twice
      const choice = resolve({
        id: `addadd|${ts.name}`, kind: 'sheet-add-add', sheet: ts.name, location: 'Whole sheet',
        description: `Both sides added a sheet called “${ts.name}” with different contents.`,
        main: { exists: true, text: 'Main’s new sheet' }, branch: { exists: true, text: 'Draft’s new sheet' },
        options: [{ key: 'main', label: 'Keep Main’s sheet' }, { key: 'branch', label: 'Keep the draft’s sheet' }],
        allowCustom: false,
      }, 'main');
      if (choice === 'branch') { clash.kind = 'branch'; clash.mainIdx = undefined; clash.branchIdx = t; }
      continue;
    }
    // position after the preceding sheet in the branch order
    const prev = t > 0 ? branch.sheets[t - 1].name : null;
    const prevPending = prev ? pending.find((p) => p.branchIdx === t - 1 || p.name === prev) : undefined;
    pending.push({ name: ts.name, kind: 'branch', branchIdx: t, order: prevPending ? prevPending.order + 0.5 : -0.5 });
  }
  pending.sort((a, b) => a.order - b.order);

  // ------------------------------------------------------------ rows / columns
  const planSheets: PlanSheet[] = [];
  const stats = { fromMain: 0, fromBranch: 0, both: 0, rowsInserted: 0, rowsDeleted: 0 };
  const changedBy: MergeResult['changedBy'] = { main: [], branch: [] };

  for (const p of pending) {
    if (p.kind !== 'three-way') {
      const s = p.kind === 'main' ? main.sheets[p.mainIdx!] : branch.sheets[p.branchIdx!];
      planSheets.push({
        name: p.name, kind: p.kind,
        mainName: p.kind === 'main' ? s.name : undefined,
        branchName: p.kind === 'branch' ? s.name : undefined,
        rows: seq(s.rowCount).map((r) => ({ [p.kind]: r }) as Origin),
        cols: seq(s.colCount).map((c) => ({ [p.kind]: c }) as Origin),
        styleFrom: {},
      });
      continue;
    }
    const B = base.sheets[p.baseIdx!], M = main.sheets[p.mainIdx!], T = branch.sheets[p.branchIdx!];
    const alM = ctxM.alignments.get(p.baseIdx!)!, alT = ctxT.alignments.get(p.baseIdx!)!;
    const sdM = sheetDiffFor(dM, B.name)!, sdT = sheetDiffFor(dT, B.name)!;
    const editedRowsM = new Set(sdM.changes.filter((c) => c.type !== 'recalc').map((c) => c.oldR));
    const editedRowsT = new Set(sdT.changes.filter((c) => c.type !== 'recalc').map((c) => c.oldR));
    const editedColsM = new Set(sdM.changes.filter((c) => c.type !== 'recalc').map((c) => c.oldC));
    const editedColsT = new Set(sdT.changes.filter((c) => c.type !== 'recalc').map((c) => c.oldC));

    const rows = mergeAxis('row', B, M, T, alM.rows, alT.rows, B.rowCount, editedRowsM, editedRowsT, resolve, p.name, stats);
    const cols = mergeAxis('col', B, M, T, alM.cols, alT.cols, B.colCount, editedColsM, editedColsT, resolve, p.name, stats);
    planSheets.push({
      name: p.name, kind: 'three-way', baseName: B.name, mainName: M.name, branchName: T.name, rows, cols, styleFrom: {},
    });
  }

  // ------------------------------------------------------------ coordinate transforms into merged space
  const transformsFor = (side: SourceSide) => {
    const map = new Map<string, SheetTransform>();
    const wb = side === 'main' ? main : side === 'branch' ? branch : base;
    for (const ps of planSheets) {
      const srcName = side === 'main' ? ps.mainName : side === 'branch' ? ps.branchName : ps.baseName;
      if (!srcName) continue;
      const src = wb.sheets.find((s) => s.name === srcName)!;
      map.set(srcName.toLowerCase(), {
        newName: ps.name,
        rows: originMap(ps.rows, side, src.rowCount),
        cols: originMap(ps.cols, side, src.colCount),
      });
    }
    // sheets of this side that did not survive
    for (const s of wb.sheets) if (!map.has(s.name.toLowerCase())) map.set(s.name.toLowerCase(), { newName: null, rows: AxisMap.identity(), cols: AxisMap.identity() });
    return (name: string) => map.get(name.toLowerCase());
  };
  const sides: Record<SourceSide, SideInfo> = {
    main: { wb: main, lookup: transformsFor('main') },
    branch: { wb: branch, lookup: transformsFor('branch') },
    base: { wb: base, lookup: transformsFor('base') },
  };

  const sheetOf = (side: SourceSide, name?: string) => (name ? sides[side].wb.sheets.find((s) => s.name === name) : undefined);
  const contentOf = (cell: CellModel | undefined, side: SourceSide, sheetName: string): Content => {
    if (isEmpty(cell)) return { k: 'e' };
    if (cell!.formula) return { k: 'f', f: canonicalFormula(transformFormula(cell!.formula, sheetName, sides[side].lookup)) };
    return { k: 'v', v: cell!.value };
  };
  const materialise = (cell: CellModel | undefined, side: SourceSide, sheetName: string, r: number, c: number): CellModel | undefined => {
    if (isEmpty(cell)) return undefined;
    const out: CellModel = { r, c, value: cell!.value, numFmt: cell!.numFmt, styleKey: cell!.styleKey };
    if (cell!.formula) out.formula = transformFormula(cell!.formula, sheetName, sides[side].lookup);
    out.text = formatValue(out.value, out.numFmt);
    return out;
  };
  const describe = (cell: CellModel | undefined, address?: string): ConflictVersion => ({
    exists: !isEmpty(cell),
    text: isEmpty(cell) ? '(empty)' : cell!.text ?? formatValue(cell!.value, cell!.numFmt),
    formula: cell?.formula ? '=' + cell.formula : undefined,
    address,
  });

  /**
   * A formula taken from one side that points at a row/column/sheet the other
   * side deleted ends up as #REF!. Report it instead of silently breaking it.
   */
  const checkDangling = (
    mat: CellModel | undefined, src: CellModel | undefined, side: Side, srcSheet: string, ps: PlanSheet,
  ): CellModel | undefined => {
    if (!mat?.formula || !mat.formula.includes('#REF!') || (src?.formula ?? '').includes('#REF!')) return mat;
    const choice = resolve({
      id: `ref|${side}|${srcSheet}|${src!.r}|${src!.c}`, kind: 'cell', sheet: ps.name, location: toA1(mat.r, mat.c),
      label: rowLabel(sides[side].wb.sheets.find((x) => x.name === srcSheet)!, src!.r, src!.c),
      description: `${side === 'main' ? 'Main' : 'This draft'} has a formula here that refers to cells the other side deleted, so it would break (#REF!).`,
      [side]: describe(src, toA1(src!.r, src!.c)),
      options: [{ key: 'accept', label: 'Keep it as merged (#REF!)' }, { key: 'clear', label: 'Clear the cell' }],
      allowCustom: true,
    } as MergeConflict, 'accept');
    if (choice === 'clear') return undefined;
    if (choice.startsWith('custom:')) {
      const parsed = parseUserInput(choice.slice(7));
      return { ...mat, formula: parsed.formula, value: parsed.value, text: formatValue(parsed.value, mat.numFmt) };
    }
    return mat;
  };

  // ------------------------------------------------------------ cells
  const outSheets: SheetModel[] = [];
  for (const ps of planSheets) {
    const cells: Record<string, CellModel> = {};
    const Bs = sheetOf('base', ps.baseName), Ms = sheetOf('main', ps.mainName), Ts = sheetOf('branch', ps.branchName);
    for (let k = 0; k < ps.rows.length; k++) {
      const ro = ps.rows[k];
      for (let l = 0; l < ps.cols.length; l++) {
        const co = ps.cols[l];
        const R = k + 1, C = l + 1;
        const key = cellKey(R, C);
        const mHas = ro.main !== undefined && co.main !== undefined && !!Ms;
        const tHas = ro.branch !== undefined && co.branch !== undefined && !!Ts;
        const bHas = ro.base !== undefined && co.base !== undefined && !!Bs;
        const mCell = mHas ? Ms!.cells[cellKey(ro.main!, co.main!)] : undefined;
        const tCell = tHas ? Ts!.cells[cellKey(ro.branch!, co.branch!)] : undefined;
        let take: SourceSide | null = null;
        if (bHas && (mHas || tHas)) {
          const bCell = Bs!.cells[cellKey(ro.base!, co.base!)];
          if (!mHas) take = 'branch';
          else if (!tHas) take = 'main';
          else {
            const cb = contentOf(bCell, 'base', Bs!.name);
            const cm = contentOf(mCell, 'main', Ms!.name);
            const ct = contentOf(tCell, 'branch', Ts!.name);
            const eqMB = contentEq(cm, cb), eqTB = contentEq(ct, cb);
            if (eqMB && eqTB) take = 'main';
            else if (eqMB) { take = 'branch'; stats.fromBranch++; changedBy.branch.push({ sheet: ps.name, r: R, c: C }); }
            else if (eqTB) { take = 'main'; stats.fromMain++; changedBy.main.push({ sheet: ps.name, r: R, c: C }); }
            else if (contentEq(cm, ct)) { take = 'main'; stats.both++; }
            else {
              const baseAddr = toA1(ro.base!, co.base!);
              const label = rowLabel(Bs!, ro.base!, co.base!) ?? rowLabel(Ms!, ro.main!, co.main!);
              const col = colLabel(Ms!, co.main!, ro.main!);
              const choice = resolve({
                id: `cell|${Bs!.name}|${ro.base}|${co.base}`, kind: 'cell', sheet: ps.name, location: toA1(R, C),
                label: label && col && label !== col ? `${label} · ${col}` : label ?? col,
                description: 'Both Main and this draft changed this cell to different things.',
                base: describe(bCell, baseAddr),
                main: describe(mCell, toA1(ro.main!, co.main!)),
                branch: describe(tCell, toA1(ro.branch!, co.branch!)),
                options: [
                  { key: 'main', label: 'Keep Main' },
                  { key: 'branch', label: 'Use the draft' },
                  { key: 'base', label: 'Revert to the starting point' },
                ],
                allowCustom: true,
              }, 'main');
              if (choice === 'branch') take = 'branch';
              else if (choice === 'base') {
                const mat = materialise(bCell, 'base', Bs!.name, R, C);
                if (mat) cells[key] = { ...mat, numFmt: mCell?.numFmt ?? mat.numFmt };
                ps.styleFrom[key] = { side: 'main', r: ro.main!, c: co.main! };
                continue;
              } else if (choice.startsWith('custom:')) {
                const parsed = parseUserInput(choice.slice(7));
                if (parsed.formula || (parsed.value !== null && parsed.value !== '')) {
                  const numFmt = mCell?.numFmt ?? tCell?.numFmt;
                  cells[key] = { r: R, c: C, formula: parsed.formula, value: parsed.value, numFmt, text: formatValue(parsed.value, numFmt) };
                }
                ps.styleFrom[key] = { side: 'main', r: ro.main!, c: co.main! };
                continue;
              } else take = 'main';
            }
            // formatting: take the side that changed it
            const fmt = (x?: CellModel) => `${x?.numFmt ?? ''}|${x?.styleKey ?? ''}`;
            const styleSide: Side = fmt(mCell) === fmt(bCell) && fmt(tCell) !== fmt(bCell) ? 'branch' : 'main';
            const picked = take === 'main' ? mCell : tCell;
            const mat = checkDangling(materialise(picked, take, take === 'main' ? Ms!.name : Ts!.name, R, C), picked, take as Side, take === 'main' ? Ms!.name : Ts!.name, ps);
            const styleCell = styleSide === 'main' ? mCell : tCell;
            if (mat) {
              mat.numFmt = styleCell?.numFmt ?? mat.numFmt;
              mat.styleKey = styleCell?.styleKey;
              mat.text = formatValue(mat.value, mat.numFmt);
              cells[key] = mat;
            }
            ps.styleFrom[key] = styleSide === 'main'
              ? { side: 'main', r: ro.main!, c: co.main! }
              : { side: 'branch', r: ro.branch!, c: co.branch! };
            continue;
          }
        } else if (mHas) { take = 'main'; if (mCell && ro.base === undefined) changedBy.main.push({ sheet: ps.name, r: R, c: C }); }
        else if (tHas) { take = 'branch'; if (tCell && ro.base === undefined) changedBy.branch.push({ sheet: ps.name, r: R, c: C }); }
        if (!take) continue;
        const src = take === 'main' ? mCell : tCell;
        const srcSheet = take === 'main' ? Ms! : Ts!;
        const mat = checkDangling(materialise(src, take as Side, srcSheet.name, R, C), src, take as Side, srcSheet.name, ps);
        if (mat) cells[key] = mat;
        ps.styleFrom[key] = take === 'main' ? { side: 'main', r: ro.main!, c: co.main! } : { side: 'branch', r: ro.branch!, c: co.branch! };
      }
    }
    let rowCount = 0, colCount = 0;
    for (const cell of Object.values(cells)) { rowCount = Math.max(rowCount, cell.r); colCount = Math.max(colCount, cell.c); }
    const tmpl = Ms ?? Ts!;
    outSheets.push({
      name: ps.name, hidden: tmpl.hidden,
      rowCount: Math.max(rowCount, 0), colCount: Math.max(colCount, 0), cells,
    });
  }

  let model: WorkbookModel = { sheets: outSheets };
  if (opts.recalc !== false) model = recalcModel(model).model;
  return {
    model, plan: { sheets: planSheets }, conflicts,
    unresolved: conflicts.filter((c) => c.resolution === undefined),
    stats, diffMain: dM, diffBranch: dT, changedBy,
  };
}

function seq(n: number): number[] {
  const out: number[] = [];
  for (let i = 1; i <= n; i++) out.push(i);
  return out;
}

function originMap(origins: Origin[], side: SourceSide, srcLen: number): AxisMap {
  const map = new Array<number>(srcLen + 1).fill(0);
  origins.forEach((o, i) => {
    const v = o[side];
    if (v !== undefined && v <= srcLen) map[v] = i + 1;
  });
  return new AxisMap(map, origins.length - srcLen);
}

/** Text of a row/column in its own sheet, used to de-duplicate identical insertions. */
function lineText(s: SheetModel, axis: 'row' | 'col', idx: number): string {
  const parts: string[] = [];
  const n = axis === 'row' ? s.colCount : s.rowCount;
  for (let i = 1; i <= n; i++) {
    const cell = axis === 'row' ? s.cells[cellKey(idx, i)] : s.cells[cellKey(i, idx)];
    parts.push(cell ? (cell.formula ? '=' + canonicalFormula(cell.formula) : valueToString(cell.value)) : '');
  }
  return parts.join('\u0001');
}

function mergeAxis(
  axis: 'row' | 'col', B: SheetModel, M: SheetModel, T: SheetModel,
  pairsM: { a: number | null; b: number | null }[], pairsT: { a: number | null; b: number | null }[],
  baseLen: number, editedM: Set<number>, editedT: Set<number>,
  resolve: (c: MergeConflict, fallback: string) => string, sheetName: string,
  stats: MergeResult['stats'],
): Origin[] {
  const analyse = (pairs: { a: number | null; b: number | null }[]) => {
    const toSide = new Array<number>(baseLen + 2).fill(0);
    const inserted = new Map<number, number[]>(); // gap (base index 1..baseLen+1) -> side indices
    let nextBase = baseLen + 1;
    for (let i = pairs.length - 1; i >= 0; i--) {
      const p = pairs[i];
      if (p.a !== null) {
        nextBase = p.a + 1;
        if (p.b !== null) toSide[p.a + 1] = p.b + 1;
      } else if (p.b !== null) {
        const list = inserted.get(nextBase) ?? [];
        list.unshift(p.b + 1);
        inserted.set(nextBase, list);
      }
    }
    return { toSide, inserted };
  };
  const am = analyse(pairsM), at = analyse(pairsT);
  const out: Origin[] = [];
  const word = axis === 'row' ? 'row' : 'column';
  const Word = axis === 'row' ? 'Row' : 'Column';
  const nameOf = (s: SheetModel, i: number) => (axis === 'row' ? rowLabel(s, i) : colLabel(s, i, s.rowCount + 1));
  for (let g = 1; g <= baseLen + 1; g++) {
    const insM = am.inserted.get(g) ?? [], insT = at.inserted.get(g) ?? [];
    const usedT = new Set<number>();
    for (const mi of insM) {
      const mt = lineText(M, axis, mi);
      const twin = insT.find((ti) => !usedT.has(ti) && lineText(T, axis, ti) === mt);
      if (twin !== undefined) { usedT.add(twin); out.push({ main: mi, branch: twin }); }
      else out.push({ main: mi });
      if (axis === 'row') stats.rowsInserted++;
    }
    for (const ti of insT) if (!usedT.has(ti)) { out.push({ branch: ti }); if (axis === 'row') stats.rowsInserted++; }
    if (g > baseLen) break;
    const m = am.toSide[g], t = at.toSide[g];
    if (!m && !t) { if (axis === 'row') stats.rowsDeleted++; continue; }
    if (!m || !t) {
      const deletedBy: Side = !m ? 'main' : 'branch';
      const otherEdited = deletedBy === 'main' ? editedT.has(g) : editedM.has(g);
      if (!otherEdited) { if (axis === 'row') stats.rowsDeleted++; continue; }
      const label = nameOf(B, g);
      const where = axis === 'row' ? `${Word} ${g}` : `${Word} ${colToLetters(g)}`;
      const choice = resolve({
        id: `${axis}|${B.name}|${g}`, kind: axis === 'row' ? 'row-delete-edit' : 'col-delete-edit',
        sheet: sheetName, location: `${where} (at the starting point)`, label,
        description: `${deletedBy === 'main' ? 'Main' : 'This draft'} deleted this ${word}${label ? ` (“${label}”)` : ''}, but ${deletedBy === 'main' ? 'this draft' : 'Main'} edited it.`,
        base: { exists: true, text: lineSummary(B, axis, g) },
        main: { exists: !!m, text: m ? lineSummary(M, axis, m) : `${Word} deleted` },
        branch: { exists: !!t, text: t ? lineSummary(T, axis, t) : `${Word} deleted` },
        options: [
          { key: 'delete', label: `Delete the ${word}` },
          { key: 'keep', label: `Keep the ${word} with ${deletedBy === 'main' ? 'the draft' : 'Main'}’s edits` },
        ],
        allowCustom: false,
      }, 'delete');
      if (choice !== 'keep') { if (axis === 'row') stats.rowsDeleted++; continue; }
    }
    out.push({ base: g, main: m || undefined, branch: t || undefined });
  }
  return out;
}

function lineSummary(s: SheetModel, axis: 'row' | 'col', idx: number): string {
  const parts: string[] = [];
  const n = axis === 'row' ? s.colCount : s.rowCount;
  for (let i = 1; i <= n && parts.length < 6; i++) {
    const cell = axis === 'row' ? s.cells[cellKey(idx, i)] : s.cells[cellKey(i, idx)];
    if (cell && !isEmpty(cell)) parts.push(cell.text ?? formatValue(cell.value, cell.numFmt));
  }
  return parts.join(' · ') || '(empty)';
}
