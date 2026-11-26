/**
 * Key outputs: the handful of cells a reviewer actually cares about (IRR,
 * equity multiple, NOI, coverage). Reviewers first ask "what did this do to
 * the outputs?", so every draft, change request and merge reports it.
 */
import { buildDiffContext, type DiffContext } from './diff';

/** Supplies the alignment between two models; callers with immutable cached models can memoise it. */
export type ContextFor = (from: WorkbookModel, to: WorkbookModel) => DiffContext;
import { toA1 } from './a1';
import { cellKey, type CellValue, type WorkbookModel } from './types';
import { formatValue, isError, numericValue } from './values';

export interface OutputAnchor { id: number; label: string; sheet: string; r: number; c: number }

export interface OutputReading {
  sheet: string; r: number; c: number; addr: string;
  value: CellValue; text: string; numFmt?: string;
}

export type OutputKind = 'percent' | 'multiple' | 'currency' | 'number' | 'other';

export interface OutputImpact {
  id: number;
  label: string;
  kind: OutputKind;
  before: OutputReading | null;
  after: OutputReading | null;
  /** after - before, in the cell's own units */
  delta: number | null;
  /** for percentages: change in basis points (1 bp = 0.01 percentage point) */
  bps: number | null;
  deltaText: string;
  changed: boolean;
}

/** Map anchors from the model they were recorded on to another model (follows row/column moves). */
export function mapOutputAnchors(from: WorkbookModel, to: WorkbookModel, anchors: OutputAnchor[], ctxFor: ContextFor = buildDiffContext): (OutputAnchor | null)[] {
  if (from === to) return anchors;
  const ctx = ctxFor(from, to);
  return anchors.map((a) => {
    const tr = ctx.transforms.get(a.sheet.toLowerCase());
    if (!tr || !tr.newName) return null;
    const r = tr.rows.get(a.r), c = tr.cols.get(a.c);
    return r && c ? { ...a, sheet: tr.newName, r, c } : null;
  });
}

export function readOutput(model: WorkbookModel, a: OutputAnchor | null): OutputReading | null {
  if (!a) return null;
  const s = model.sheets.find((x) => x.name === a.sheet);
  if (!s) return null;
  const cell = s.cells[cellKey(a.r, a.c)];
  return {
    sheet: a.sheet, r: a.r, c: a.c, addr: toA1(a.r, a.c),
    value: cell?.value ?? null, numFmt: cell?.numFmt,
    text: cell ? cell.text ?? formatValue(cell.value, cell.numFmt) : '(empty)',
  };
}

export function outputKind(numFmt?: string): OutputKind {
  const f = (numFmt ?? '').replace(/"[^"]*%[^"]*"/g, '');
  if (f.includes('%')) return 'percent';
  if (/"\s*x\s*"|x$/i.test(numFmt ?? '')) return 'multiple';
  if (/\$|€|£|¥|\[\$/.test(numFmt ?? '')) return 'currency';
  if (numFmt) return 'number';
  return 'number';
}

function signed(n: number, body: string) {
  return n > 0 ? `+${body}` : n < 0 ? `−${body}` : body;
}

export function compareOutput(a: OutputAnchor, before: OutputReading | null, after: OutputReading | null): OutputImpact {
  const kind = outputKind(after?.numFmt ?? before?.numFmt);
  const nb = before ? numericValue(before.value) : null;
  const na = after ? numericValue(after.value) : null;
  let delta: number | null = null, bps: number | null = null, deltaText = '—';
  let changed = false;
  if (nb !== null && na !== null) {
    delta = na - nb;
    changed = Math.abs(delta) > 1e-9 * Math.max(1, Math.abs(nb));
    if (!changed) { delta = 0; deltaText = 'no change'; }
    else if (kind === 'percent') {
      const raw = delta * 10000;
      bps = Math.abs(raw) >= 10 ? Math.round(raw) : Math.round(raw * 10) / 10;
      deltaText = `${signed(bps, `${Math.abs(bps).toLocaleString('en-US', { maximumFractionDigits: 1 })} bps`)}`;
    } else if (kind === 'multiple') {
      deltaText = signed(delta, `${Math.abs(delta).toFixed(2)}x`);
    } else {
      const fmt = after?.numFmt ?? before?.numFmt;
      const abs = formatValue(Math.abs(delta), fmt).replace(/^\((.*)\)$/, '$1');
      // a relative change only means something when the value keeps its sign
      const rel = nb !== 0 && Math.sign(nb) === Math.sign(na) ? ` (${signed(delta / Math.abs(nb), `${Math.abs((delta / Math.abs(nb)) * 100).toFixed(1)}%`)})` : '';
      deltaText = signed(delta, abs) + rel;
    }
  } else if (!before && after) { deltaText = 'new'; changed = true; }
  else if (before && !after) { deltaText = 'no longer found'; changed = true; }
  else if (before && after) {
    changed = JSON.stringify(before.value) !== JSON.stringify(after.value);
    deltaText = changed ? (isError(after.value) ? `now ${after.value.error}` : 'changed') : 'no change';
  }
  return { id: a.id, label: a.label, kind, before, after, delta, bps, deltaText, changed };
}

/**
 * Impact of going from `before` to `after` on each key output. Anchors are given
 * in `anchorModel` coordinates (usually current Main) and followed into both.
 */
export function outputImpact(anchorModel: WorkbookModel, anchors: OutputAnchor[], before: WorkbookModel, after: WorkbookModel, ctxFor: ContextFor = buildDiffContext): OutputImpact[] {
  const inBefore = mapOutputAnchors(anchorModel, before, anchors, ctxFor);
  const inAfter = mapOutputAnchors(anchorModel, after, anchors, ctxFor);
  return anchors.map((a, i) => compareOutput(a, readOutput(before, inBefore[i]), readOutput(after, inAfter[i])));
}
