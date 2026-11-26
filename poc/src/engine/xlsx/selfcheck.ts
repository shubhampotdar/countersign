/**
 * A merge that proves itself.
 *
 * After the merged file M has been written (and parsed back from its bytes),
 * re-diff it independently against each side:
 *   - every change the draft made (base -> draft) must be present in M,
 *     and every difference between Main and M must be one of those changes;
 *   - symmetrically, every change Main made must be present in M, and every
 *     difference between the draft and M must be one of Main's changes;
 *   - except where a conflict was decided by a person (recorded decisions).
 * Anything left over ("residue") means the merge or the writer lost or
 * invented something, and the merge is refused.
 */
import type { MergeConflict } from './merge';
import { buildDiffContext, diffWorkbooks, rowHasContent, rowLabel, type DiffContext, type WorkbookDiff } from './diff';
import { canonicalFormula, transformFormula, type SheetTransform } from './formula';
import { toA1 } from './a1';
import { cellKey, type CellModel, type SheetModel, type WorkbookModel } from './types';
import { formatValue, valuesEqual } from './values';

export interface SelfCheckResult {
  ok: boolean;
  confirmed: { fromMain: number; fromDraft: number; decisions: number };
  residue: string[];
}

const empty = (c?: CellModel) => !c || (!c.formula && (c.value === null || c.value === ''));
const show = (c?: CellModel) => (empty(c) ? '(empty)' : c!.formula ? `=${c!.formula}` : c!.text ?? formatValue(c!.value, c!.numFmt));

function contentEq(s: CellModel | undefined, sSheet: string, lookup: (n: string) => SheetTransform | undefined, m: CellModel | undefined): boolean {
  if (empty(s) || empty(m)) return empty(s) && empty(m);
  if (s!.formula || m!.formula) {
    if (!s!.formula || !m!.formula) return false;
    return canonicalFormula(transformFormula(s!.formula, sSheet, lookup)) === canonicalFormula(m!.formula);
  }
  return valuesEqual(s!.value, m!.value);
}

interface Decisions {
  cells: Set<string>; // mergedSheet|r|c (lower-case sheet)
  rowsDeleted: Set<string>; // baseSheet|row
  rowsKept: Set<string>; // baseSheet|row
  colsDeleted: Set<string>;
  colsKept: Set<string>;
  sheetsDeleted: Set<string>;
  sheetsKept: Set<string>;
  count: number;
}

function decisionsOf(conflicts: MergeConflict[]): Decisions {
  const d: Decisions = { cells: new Set(), rowsDeleted: new Set(), rowsKept: new Set(), colsDeleted: new Set(), colsKept: new Set(), sheetsDeleted: new Set(), sheetsKept: new Set(), count: 0 };
  for (const c of conflicts) {
    if (c.resolution === undefined) continue;
    d.count++;
    const parts = c.id.split('|');
    if (c.kind === 'cell') {
      const m = /^([A-Z]+)(\d+)$/.exec(c.location);
      if (m) d.cells.add(`${c.sheet.toLowerCase()}|${m[2]}|${m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0)}`);
    } else if (c.kind === 'row-delete-edit') (c.resolution === 'keep' ? d.rowsKept : d.rowsDeleted).add(`${parts[1].toLowerCase()}|${parts[2]}`);
    else if (c.kind === 'col-delete-edit') (c.resolution === 'keep' ? d.colsKept : d.colsDeleted).add(`${parts[1].toLowerCase()}|${parts[2]}`);
    else if (c.kind === 'sheet-delete-edit') (c.resolution === 'keep' ? d.sheetsKept : d.sheetsDeleted).add(parts[1].toLowerCase());
  }
  return d;
}

const lookupOf = (ctx: DiffContext) => (n: string) => ctx.transforms.get(n.toLowerCase());

/**
 * Check one direction: every change `side` made relative to base is in M, and
 * every difference between `other` and M is explained by those changes.
 */
function checkSide(
  B: WorkbookModel, S: WorkbookModel, O2: WorkbookModel, M: WorkbookModel,
  who: string, otherWho: string, dec: Decisions, residue: string[],
): number {
  const dBS = diffWorkbooks(B, S);
  const ctxSM = buildDiffContext(S, M);
  const lookupSM = lookupOf(ctxSM);
  const ctxBM = buildDiffContext(B, M);
  const ctxOM = buildDiffContext(O2, M);
  const dOM = diffWorkbooks(O2, M, ctxOM);
  const dBO = diffWorkbooks(B, O2);
  const expected = new Set<string>();
  const formatExpected = new Set<string>();
  const keptRows = new Set<string>(); // merged sheet|row kept by a decision
  for (const k of dec.rowsKept) {
    const [sheet, row] = k.split('|');
    const tr = ctxBM.transforms.get(sheet);
    const r = tr?.rows.get(+row);
    if (tr?.newName && r) keptRows.add(`${tr.newName.toLowerCase()}|${r}`);
  }
  let confirmed = 0;
  const sheetOf = (wb: WorkbookModel, name?: string) => wb.sheets.find((s) => s.name === name);

  for (const sd of dBS.sheets) {
    if (sd.status === 'removed') {
      if (dec.sheetsKept.has(sd.oldName!.toLowerCase())) continue;
      const tr = ctxBM.transforms.get(sd.oldName!.toLowerCase());
      if (tr?.newName) residue.push(`${who} deleted the sheet “${sd.oldName}”, but it is still in the merged file.`);
      continue;
    }
    const Ss = sheetOf(S, sd.newName)!;
    const tr = ctxSM.transforms.get(Ss.name.toLowerCase());
    if (!tr?.newName) {
      if (sd.oldName && dec.sheetsDeleted.has(sd.oldName.toLowerCase())) continue;
      if (sd.status === 'unchanged') continue;
      residue.push(`${who}’s sheet “${Ss.name}” is missing from the merged file.`);
      continue;
    }
    const Ms = sheetOf(M, tr.newName)!;
    // formatting changes: the merged cell must carry this side's number format and style,
    // unless the other side restyled the same cell too (Main's formatting wins then)
    const otherSd = sd.oldName ? dBO.sheets.find((x) => x.oldName === sd.oldName) : undefined;
    const otherFormatted = new Set((otherSd?.changes ?? []).filter((c) => c.type === 'format' || c.formatToo).map((c) => `${c.oldR}|${c.oldC}`));
    for (const ch of sd.changes) {
      if (ch.type !== 'format' && !ch.formatToo) continue;
      const mr = tr.rows.get(ch.newR), mc = tr.cols.get(ch.newC);
      if (!mr || !mc) continue;
      const key = `${Ms.name.toLowerCase()}|${mr}|${mc}`;
      formatExpected.add(key);
      if (otherFormatted.has(`${ch.oldR}|${ch.oldC}`) || dec.cells.has(key)) continue;
      const sCell = Ss.cells[cellKey(ch.newR, ch.newC)], mCell = Ms.cells[cellKey(mr, mc)];
      const fmt = (c?: CellModel) => `${c?.numFmt ?? ''}|${c?.styleKey ?? ''}`;
      if (fmt(sCell) !== fmt(mCell)) {
        residue.push(`${who}’s formatting of ${Ss.name}!${toA1(ch.newR, ch.newC)}${ch.label ? ` (${ch.label})` : ''} did not arrive in the merged file.`);
        continue;
      }
      if (ch.type === 'format') confirmed++;
    }
    const positions: Array<{ r: number; c: number; baseRow?: number; baseCol?: number }> = [];
    if (sd.status === 'added') for (const c of Object.values(Ss.cells)) positions.push({ r: c.r, c: c.c });
    for (const ch of sd.changes) if (ch.type === 'input' || ch.type === 'formula') positions.push({ r: ch.newR, c: ch.newC, baseRow: ch.oldR, baseCol: ch.oldC });
    for (const st of sd.structural) {
      if (st.kind === 'row-inserted') for (const c of Object.values(Ss.cells)) { if (c.r === st.index) positions.push({ r: c.r, c: c.c }); }
      if (st.kind === 'col-inserted') for (const c of Object.values(Ss.cells)) { if (c.c === st.index) positions.push({ r: c.r, c: c.c }); }
    }
    for (const p of positions) {
      const mr = tr.rows.get(p.r), mc = tr.cols.get(p.c);
      const sCell = Ss.cells[cellKey(p.r, p.c)];
      if (!mr || !mc) {
        if (p.baseRow !== undefined && dec.rowsDeleted.has(`${sd.oldName!.toLowerCase()}|${p.baseRow}`)) continue;
        if (p.baseCol !== undefined && dec.colsDeleted.has(`${sd.oldName!.toLowerCase()}|${p.baseCol}`)) continue;
        residue.push(`${who}’s change to ${Ss.name}!${toA1(p.r, p.c)} (${show(sCell)}) is missing from the merged file.`);
        continue;
      }
      const key = `${Ms.name.toLowerCase()}|${mr}|${mc}`;
      expected.add(key);
      if (dec.cells.has(key)) continue;
      const mCell = Ms.cells[cellKey(mr, mc)];
      if (!contentEq(sCell, Ss.name, lookupSM, mCell)) {
        residue.push(`${who}’s change to ${Ss.name}!${toA1(p.r, p.c)}${rowLabel(Ss, p.r, p.c) ? ` (${rowLabel(Ss, p.r, p.c)})` : ''} did not arrive: expected ${show(sCell)}, merged file has ${show(mCell)} at ${Ms.name}!${toA1(mr, mc)}.`);
        continue;
      }
      confirmed++;
    }
  }

  // everything that differs between the other side and M must be one of `side`'s changes
  const explain = (sheet: string, r: number, c: number, what: string) => {
    const key = `${sheet.toLowerCase()}|${r}|${c}`;
    if (expected.has(key) || dec.cells.has(key) || keptRows.has(`${sheet.toLowerCase()}|${r}`)) return;
    residue.push(`Unexplained difference from ${otherWho} at ${sheet}!${toA1(r, c)}: ${what}.`);
  };
  for (const od of dOM.sheets) {
    const Ms = sheetOf(M, od.newName);
    if (od.status === 'removed') {
      const bsd = dBO.sheets.find((x) => x.newName === od.oldName);
      const baseName = bsd?.oldName;
      const sDeleted = baseName ? dBS.sheets.some((x) => x.oldName === baseName && x.status === 'removed') : false;
      if (!sDeleted && !(baseName && dec.sheetsDeleted.has(baseName.toLowerCase()))) residue.push(`${otherWho}’s sheet “${od.oldName}” disappeared from the merged file.`);
      continue;
    }
    if (!Ms) continue;
    if (od.status === 'added') { for (const c of Object.values(Ms.cells)) explain(Ms.name, c.r, c.c, `new sheet content ${show(c)}`); continue; }
    for (const ch of od.changes) if (ch.type === 'input' || ch.type === 'formula') explain(Ms.name, ch.newR, ch.newC, `${show(ch.after ? { ...ch.after, r: 0, c: 0 } as CellModel : undefined)} instead of ${show(ch.before ? { ...ch.before, r: 0, c: 0 } as CellModel : undefined)}`);
    for (const ch of od.changes) {
      if (ch.type !== 'format') continue;
      const key = `${Ms.name.toLowerCase()}|${ch.newR}|${ch.newC}`;
      if (!formatExpected.has(key) && !expected.has(key) && !dec.cells.has(key)) residue.push(`Unexplained formatting difference from ${otherWho} at ${Ms.name}!${toA1(ch.newR, ch.newC)}.`);
    }
    for (const e of od.rows) {
      if (e.status === 'inserted' && e.new && rowHasContent(Ms, e.new)) {
        for (const c of Object.values(Ms.cells)) if (c.r === e.new) explain(Ms.name, c.r, c.c, `a row that ${otherWho} does not have (${show(c)})`);
      }
      if (e.status === 'deleted' && e.old) {
        const O2s = sheetOf(O2, od.oldName)!;
        if (!rowHasContent(O2s, e.old)) continue;
        const bsd = dBO.sheets.find((x) => x.newName === od.oldName);
        const baseRow = bsd?.rows.find((x) => x.new === e.old)?.old;
        if (!baseRow) { residue.push(`${otherWho}’s new row ${e.old} on “${od.oldName}” (${rowLabel(O2s, e.old) ?? ''}) is missing from the merged file.`); continue; }
        const sd = dBS.sheets.find((x) => x.oldName === bsd!.oldName);
        const sDeleted = !!sd?.rows.find((x) => x.old === baseRow && x.new === null);
        if (!sDeleted && !dec.rowsDeleted.has(`${bsd!.oldName!.toLowerCase()}|${baseRow}`)) {
          residue.push(`Row ${e.old} on “${od.oldName}” (${rowLabel(O2s, e.old) ?? 'no label'}) disappeared although ${who} did not delete it.`);
        }
      }
    }
  }
  return confirmed;
}

export function selfCheckXlsx(B: WorkbookModel, O: WorkbookModel, T: WorkbookModel, M: WorkbookModel, conflicts: MergeConflict[]): SelfCheckResult {
  const residue: string[] = [];
  const dec = decisionsOf(conflicts);
  const fromDraft = checkSide(B, T, O, M, 'The draft', 'Main', dec, residue);
  const fromMain = checkSide(B, O, T, M, 'Main', 'the draft', dec, residue);
  return { ok: residue.length === 0, confirmed: { fromMain, fromDraft, decisions: dec.count }, residue: [...new Set(residue)] };
}

export type { WorkbookDiff, SheetModel };
