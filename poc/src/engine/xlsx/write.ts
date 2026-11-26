/**
 * Writing models back to real .xlsx files.
 *
 * The output is always built on top of a real source workbook (Main's file for
 * merges) so workbook-level parts (theme, styles, defined names, calc settings)
 * survive. Sheets whose row/column layout did not change relative to the
 * template are updated in place (keeps conditional formatting, validation,
 * etc.); sheets with inserted/deleted rows or columns are rebuilt cell by cell,
 * copying styles, widths and heights from wherever each row/column came from.
 */
import ExcelJS from 'exceljs';
import { loadExcel, modelFromWorkbook } from './parse';
import { recalcModel } from './recalc';
import { cellKey, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from './types';
import { parseUserInput, formatValue, serialToDate } from './values';
import { parseA1, parseRange, toA1 } from './a1';
import type { MergePlan, Origin, PlanSheet, SourceSide } from './merge';
import { AxisMap, transformFormula } from './formula';
import { patchXlsx } from './patch';
import type { WorkbookModel as WM } from './types';

export interface WriteOutcome {
  buffer: Buffer;
  /** patch = Main's package edited in place; rebuild = regenerated with ExcelJS (lossy) */
  writer: 'patch' | 'rebuild';
  notices: string[];
  reason?: string;
  restructured?: string[];
  touched?: string[];
}

export const REBUILD_WARNING = 'Charts, pivot tables, images, macros, comments and some formatting in Main’s file may not survive. Check the merged file in Excel.';

/**
 * Tiered writer: patch Main's original package when possible (lossless for
 * everything not edited), otherwise rebuild with ExcelJS and say so.
 */
export async function writeXlsxTiered(model: WM, plan: MergePlan, sources: WriteSources, mainModel?: WM): Promise<WriteOutcome> {
  const mm = mainModel ?? modelFromWorkbook(await loadExcel(sources.main));
  const p = await patchXlsx({ main: sources.main, branch: sources.branch, mainModel: mm, model, plan });
  if (p.ok) return { buffer: p.buffer, writer: 'patch', notices: p.notices, restructured: p.restructured, touched: p.touched };
  const buffer = await writeMergedXlsx(model, plan, sources);
  return { buffer, writer: 'rebuild', reason: p.reason, notices: [`The file was rebuilt because ${p.reason}. ${REBUILD_WARNING}`] };
}

function excelValue(v: CellValue, numFmt?: string): ExcelJS.CellValue {
  if (v === null) return null;
  if (typeof v === 'object') {
    if ('error' in v) return { error: v.error } as ExcelJS.CellErrorValue;
    return new Date(v.date);
  }
  void numFmt;
  return v;
}

function toExcelCellValue(cell: CellModel): ExcelJS.CellValue {
  if (cell.formula) {
    let result: unknown = cell.value;
    if (result && typeof result === 'object') result = 'error' in result ? { error: result.error } : new Date((result as { date: string }).date);
    return { formula: cell.formula, result } as ExcelJS.CellFormulaValue;
  }
  return excelValue(cell.value, cell.numFmt);
}

function cloneStyle(style: Partial<ExcelJS.Style> | undefined): Partial<ExcelJS.Style> {
  return style ? JSON.parse(JSON.stringify(style)) : {};
}

/** Rewrite one worksheet in place so its values/formulas match `sheet`. */
function updateSheetInPlace(ws: ExcelJS.Worksheet, sheet: SheetModel, styleFrom?: (key: string) => ExcelJS.Cell | undefined) {
  // clear cells that no longer have content (keep their styling)
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (cell.type === ExcelJS.ValueType.Merge) return;
      if (!sheet.cells[cellKey(r, c)]) cell.value = null;
    });
  });
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const target = ws.getCell(cell.r, cell.c);
    const src = styleFrom?.(key);
    if (src) target.style = cloneStyle(src.style);
    target.value = toExcelCellValue(cell);
    if (cell.numFmt && target.numFmt !== cell.numFmt) target.numFmt = cell.numFmt;
  }
}

export interface WriteSources {
  main: Buffer;
  branch?: Buffer;
  base?: Buffer;
}

/** Write a merged model to .xlsx using Main's file as the template. */
export async function writeMergedXlsx(model: WorkbookModel, plan: MergePlan, sources: WriteSources): Promise<Buffer> {
  const out = await loadExcel(sources.main);
  const src: Partial<Record<SourceSide, ExcelJS.Workbook>> = {
    main: await loadExcel(sources.main),
    branch: sources.branch ? await loadExcel(sources.branch) : undefined,
    base: sources.base ? await loadExcel(sources.base) : undefined,
  };
  const srcWs = (side: SourceSide, name?: string) => (name ? src[side]?.getWorksheet(name) : undefined);
  const finalOrder: ExcelJS.Worksheet[] = [];
  const keepIds = new Set<number>();
  let tmp = 0;

  for (let i = 0; i < plan.sheets.length; i++) {
    const ps = plan.sheets[i];
    const sheet = model.sheets[i];
    const styleLookup = (key: string) => {
      const sf = ps.styleFrom[key];
      if (!sf) return undefined;
      const name = sf.side === 'main' ? ps.mainName : sf.side === 'branch' ? ps.branchName : ps.baseName;
      return srcWs(sf.side, name)?.findCell(sf.r, sf.c);
    };
    const inPlace = ps.mainName !== undefined && isIdentity(ps.rows, 'main') && isIdentity(ps.cols, 'main');
    if (inPlace) {
      const ws = out.getWorksheet(ps.mainName)!;
      // style only needs copying where it came from the branch
      updateSheetInPlace(ws, sheet, (key) => (ps.styleFrom[key]?.side === 'branch' ? styleLookup(key) : undefined));
      keepIds.add(ws.id);
      finalOrder.push(ws);
      continue;
    }
    // rebuild
    const tmplSide: SourceSide = ps.mainName ? 'main' : 'branch';
    const tmpl = srcWs(tmplSide, tmplSide === 'main' ? ps.mainName : ps.branchName)!;
    const ws = out.addWorksheet(`__countersign_tmp_${tmp++}`, {
      properties: cloneStyle(tmpl.properties as never) as never,
      pageSetup: cloneStyle(tmpl.pageSetup as never) as never,
      views: cloneStyle(tmpl.views as never) as never,
      headerFooter: cloneStyle(tmpl.headerFooter as never) as never,
      state: tmpl.state,
    });
    const pickAxis = (o: Origin): { side: SourceSide; idx: number } | null =>
      o.main !== undefined && ps.mainName ? { side: 'main', idx: o.main }
        : o.branch !== undefined && ps.branchName ? { side: 'branch', idx: o.branch }
          : o.base !== undefined && ps.baseName ? { side: 'base', idx: o.base } : null;
    const nameFor = (side: SourceSide) => (side === 'main' ? ps.mainName : side === 'branch' ? ps.branchName : ps.baseName);
    ps.cols.forEach((o, l) => {
      const pick = pickAxis(o);
      if (!pick) return;
      const sc = srcWs(pick.side, nameFor(pick.side))?.getColumn(pick.idx);
      if (sc?.width) ws.getColumn(l + 1).width = sc.width;
      if (sc?.hidden) ws.getColumn(l + 1).hidden = true;
    });
    ps.rows.forEach((o, k) => {
      const pick = pickAxis(o);
      if (!pick) return;
      const sr = srcWs(pick.side, nameFor(pick.side))?.findRow(pick.idx);
      if (sr?.height) ws.getRow(k + 1).height = sr.height;
      if (sr?.hidden) ws.getRow(k + 1).hidden = true;
    });
    // styles for every position (including empty styled cells)
    for (let k = 0; k < ps.rows.length; k++) {
      for (let l = 0; l < ps.cols.length; l++) {
        const key = cellKey(k + 1, l + 1);
        let s = styleLookup(key);
        if (!s) {
          const ro = ps.rows[k], co = ps.cols[l];
          const side: SourceSide | null = ro.main !== undefined && co.main !== undefined && ps.mainName ? 'main'
            : ro.branch !== undefined && co.branch !== undefined && ps.branchName ? 'branch' : null;
          if (side) s = srcWs(side, nameFor(side))?.findCell(side === 'main' ? ro.main! : ro.branch!, side === 'main' ? co.main! : co.branch!);
        }
        if (s && s.style && Object.keys(s.style).length) ws.getCell(k + 1, l + 1).style = cloneStyle(s.style);
      }
    }
    for (const cell of Object.values(sheet.cells)) {
      const target = ws.getCell(cell.r, cell.c);
      target.value = toExcelCellValue(cell);
      if (cell.numFmt) target.numFmt = cell.numFmt;
    }
    // merged ranges from the template, remapped
    const tmplMerges: string[] = (tmpl.model as { merges?: string[] }).merges ?? [];
    const rowMap = mapFor(ps.rows, tmplSide), colMap = mapFor(ps.cols, tmplSide);
    for (const m of tmplMerges) {
      const r = parseRange(m);
      const r1 = rowMap.get(r.r1), r2 = rowMap.get(r.r2), c1 = colMap.get(r.c1), c2 = colMap.get(r.c2);
      if (r1 && r2 && c1 && c2 && (r1 !== r2 || c1 !== c2)) {
        try { ws.mergeCells(r1, c1, r2, c2); } catch { /* overlapping merge: skip */ }
      }
    }
    finalOrder.push(ws);
    (ws as unknown as { __finalName: string }).__finalName = ps.name;
  }
  // remove template sheets that were rebuilt or dropped
  for (const ws of [...out.worksheets]) {
    if (!finalOrder.includes(ws)) out.removeWorksheet(ws.id);
  }
  finalOrder.forEach((ws, i) => {
    const finalName = (ws as unknown as { __finalName?: string }).__finalName ?? plan.sheets[i].name;
    if (ws.name !== finalName) ws.name = finalName;
    (ws as unknown as { orderNo: number }).orderNo = i + 1;
  });
  void keepIds;
  out.calcProperties = { ...(out.calcProperties ?? {}), fullCalcOnLoad: true };
  const buf = await out.xlsx.writeBuffer();
  return Buffer.from(buf as ArrayBuffer);
}

function isIdentity(origins: Origin[], side: 'main' | 'branch'): boolean {
  for (let i = 0; i < origins.length; i++) if (origins[i][side] !== i + 1) return false;
  return true;
}

function mapFor(origins: Origin[], side: SourceSide): Map<number, number> {
  const m = new Map<number, number>();
  origins.forEach((o, i) => { const v = o[side]; if (v !== undefined) m.set(v, i + 1); });
  return m;
}

// ------------------------------------------------------------------ edits

export type CellEdit =
  | { kind: 'set'; sheet: string; addr: string; input: string }
  | { kind: 'insertRow'; sheet: string; row: number }
  | { kind: 'deleteRow'; sheet: string; row: number };

/**
 * Apply in-browser edits to a workbook file and recalculate. Cell edits are
 * applied in place; row insertions/deletions rewrite every formula in the
 * workbook the way Excel does and rebuild the affected sheet.
 */
export async function applyEdits(buf: Buffer, edits: CellEdit[]): Promise<Buffer> {
  return (await applyEditsDetailed(buf, edits)).buffer;
}

export async function applyEditsDetailed(buf: Buffer, edits: CellEdit[]): Promise<WriteOutcome> {
  let current = buf;
  const notices: string[] = [];
  let writer: WriteOutcome['writer'] = 'patch';
  // structural edits first, one at a time (each rewrites formulas)
  for (const e of edits) {
    if (e.kind === 'insertRow' || e.kind === 'deleteRow') {
      const o = await applyStructural(current, e);
      current = o.buffer;
      if (o.writer === 'rebuild') { writer = 'rebuild'; notices.push(...o.notices); }
    }
  }
  const wb = await loadExcel(current);
  const before = modelFromWorkbook(wb);
  let model = modelFromWorkbook(wb);
  for (const e of edits) {
    if (e.kind !== 'set') continue;
    const s = model.sheets.find((x) => x.name === e.sheet);
    if (!s) throw new Error(`No sheet named ${e.sheet}`);
    const { r, c } = parseA1(e.addr);
    const parsed = parseUserInput(e.input);
    const key = cellKey(r, c);
    const prev = s.cells[key];
    if (!parsed.formula && (parsed.value === null || parsed.value === '')) {
      delete s.cells[key];
    } else {
      s.cells[key] = { r, c, formula: parsed.formula, value: parsed.value, numFmt: prev?.numFmt, styleKey: prev?.styleKey };
      s.rowCount = Math.max(s.rowCount, r);
      s.colCount = Math.max(s.colCount, c);
    }
  }
  model = recalcModel(model).model;
  if (!edits.some((e) => e.kind === 'set')) return { buffer: current, writer, notices };
  const plan: MergePlan = { sheets: model.sheets.map((s) => ({
    name: s.name, kind: 'main' as const, mainName: s.name,
    rows: seqOrigins(Math.max(s.rowCount, before.sheets.find((b) => b.name === s.name)?.rowCount ?? 0)),
    cols: seqOrigins(Math.max(s.colCount, before.sheets.find((b) => b.name === s.name)?.colCount ?? 0)),
    styleFrom: {},
  })) };
  const out = await writeXlsxTiered(model, plan, { main: current }, before);
  return { ...out, writer: writer === 'rebuild' ? 'rebuild' : out.writer, notices: [...notices, ...out.notices] };
}

async function applyStructural(buf: Buffer, e: { kind: 'insertRow' | 'deleteRow'; sheet: string; row: number }): Promise<WriteOutcome> {
  const wb = await loadExcel(buf);
  const model = modelFromWorkbook(wb);
  const target = model.sheets.find((s) => s.name === e.sheet);
  if (!target) throw new Error(`No sheet named ${e.sheet}`);
  const n = Math.max(target.rowCount, e.row);
  const rows: Origin[] = [];
  for (let r = 1; r <= n; r++) {
    if (e.kind === 'insertRow' && r === e.row) rows.push({});
    if (e.kind === 'deleteRow' && r === e.row) continue;
    rows.push({ main: r });
  }
  const map = new Array<number>(n + 1).fill(0);
  rows.forEach((o, i) => { if (o.main) map[o.main] = i + 1; });
  const rowAxis = new AxisMap(map, rows.length - n);
  const lookup = (name: string) => {
    const s = model.sheets.find((x) => x.name.toLowerCase() === name.toLowerCase());
    if (!s) return undefined;
    return { newName: s.name, rows: s === target ? rowAxis : AxisMap.identity(), cols: AxisMap.identity() };
  };
  const plan: MergePlan = { sheets: [] };
  const out: WorkbookModel = { sheets: [] };
  for (const s of model.sheets) {
    const cells: Record<string, CellModel> = {};
    for (const cell of Object.values(s.cells)) {
      const nr = s === target ? rowAxis.get(cell.r) : cell.r;
      if (!nr) continue;
      const nc: CellModel = { ...cell, r: nr };
      if (cell.formula) nc.formula = transformFormula(cell.formula, s.name, lookup);
      cells[cellKey(nr, cell.c)] = nc;
    }
    const sheetRows: Origin[] = s === target ? rows : seqOrigins(s.rowCount);
    const ps: PlanSheet = {
      name: s.name, kind: 'main', mainName: s.name, rows: sheetRows, cols: seqOrigins(s.colCount), styleFrom: {},
    };
    if (s === target && e.kind === 'insertRow') {
      // new row takes the style of the row above it (like Excel)
      const above = e.row > 1 ? e.row - 1 : e.row;
      for (let c = 1; c <= s.colCount; c++) ps.styleFrom[cellKey(e.row, c)] = { side: 'main', r: above, c };
    }
    plan.sheets.push(ps);
    out.sheets.push({ ...s, rowCount: sheetRows.length, cells });
  }
  const recalced = recalcModel(out).model;
  return writeXlsxTiered(recalced, plan, { main: buf }, model);
}

function seqOrigins(n: number): Origin[] {
  const out: Origin[] = [];
  for (let i = 1; i <= n; i++) out.push({ main: i });
  return out;
}

/** Recalculate all formulas in a file and store the cached values (used by the seed script). */
export async function recalcXlsx(buf: Buffer): Promise<Buffer> {
  const wb = await loadExcel(buf);
  const model = recalcModel(modelFromWorkbook(wb)).model;
  for (const s of model.sheets) {
    const ws = wb.getWorksheet(s.name)!;
    for (const cell of Object.values(s.cells)) {
      if (!cell.formula) continue;
      ws.getCell(cell.r, cell.c).value = toExcelCellValue(cell);
    }
  }
  wb.calcProperties = { ...(wb.calcProperties ?? {}), fullCalcOnLoad: true };
  return Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

export { toA1, formatValue, serialToDate };
